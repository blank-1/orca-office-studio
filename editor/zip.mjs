/**
 * Dependency-free ZIP reader/writer for OOXML and XMind containers.
 * Uses the platform Compression Streams API (`deflate-raw`) instead of a bundled zip library.
 * Supports stored and deflate entries, async entry reads and lossless-opaque preservation of
 * untouched compressed bytes. ZIP64 and encrypted archives are rejected.
 */

const LOCAL_SIG = 0x04034b50;
const CENTRAL_SIG = 0x02014b50;
const EOCD_SIG = 0x06054b50;
const METHOD_STORE = 0;
const METHOD_DEFLATE = 8;
const FLAG_ENCRYPTED = 0x0001;
const FLAG_UTF8 = 0x0800;

let crcTable = null;
function crcTable32() {
  if (crcTable) return crcTable;
  crcTable = new Uint32Array(256);
  for (let n = 0; n < 256; n++) {
    let c = n;
    for (let k = 0; k < 8; k++) c = c & 1 ? 0xedb88320 ^ (c >>> 1) : c >>> 1;
    crcTable[n] = c >>> 0;
  }
  return crcTable;
}

export function crc32(bytes) {
  const table = crcTable32();
  let c = 0xffffffff;
  for (let i = 0; i < bytes.length; i++) c = table[(c ^ bytes[i]) & 0xff] ^ (c >>> 8);
  return (c ^ 0xffffffff) >>> 0;
}

function toU8(value) {
  if (value instanceof Uint8Array) return value;
  if (value instanceof ArrayBuffer) return new Uint8Array(value);
  if (ArrayBuffer.isView(value)) return new Uint8Array(value.buffer, value.byteOffset, value.byteLength);
  if (typeof value === "string") return new TextEncoder().encode(value);
  if (value && typeof value.length === "number") return Uint8Array.from(value);
  throw new TypeError("Expected bytes");
}

async function pipeThrough(bytes, transform) {
  if (typeof transform !== "function") {
    throw new Error("CompressionStream is unavailable in this environment");
  }
  const stream = new Blob([bytes]).stream().pipeThrough(new transform("deflate-raw"));
  return new Uint8Array(await new Response(stream).arrayBuffer());
}

async function deflateRaw(bytes) {
  return await pipeThrough(bytes, globalThis.CompressionStream);
}

async function inflateRaw(bytes) {
  return await pipeThrough(bytes, globalThis.DecompressionStream);
}

function bytesToBase64(bytes) {
  let binary = "";
  const chunk = 0x8000;
  for (let i = 0; i < bytes.length; i += chunk) {
    binary += String.fromCharCode.apply(null, bytes.subarray(i, i + chunk));
  }
  return btoa(binary);
}

function normalizePath(name) {
  return String(name ?? "").replace(/^\/+/, "");
}

function decodeName(bytes, flags) {
  // OOXML/XMind entries use ASCII or UTF-8; treat legacy CP437 names as Latin-1 fallback.
  try {
    return new TextDecoder(flags & FLAG_UTF8 ? "utf-8" : "utf-8").decode(bytes);
  } catch {
    return new TextDecoder("latin1").decode(bytes);
  }
}

function writeU16(view, offset, value) {
  view.setUint16(offset, value & 0xffff, true);
}

function writeU32(view, offset, value) {
  view.setUint32(offset, value >>> 0, true);
}

function concatParts(parts, totalLength) {
  const out = new Uint8Array(totalLength);
  let offset = 0;
  for (const part of parts) {
    out.set(part, offset);
    offset += part.length;
  }
  return out;
}

class ZipEntry {
  constructor(archive, data) {
    Object.assign(this, data);
    this._archive = archive;
    this._data = data.data || null;
    this._dirty = Boolean(data.dirty);
  }

  get dir() {
    return Boolean(this.rawName && this.rawName.endsWith("/"));
  }

  async getUint8Array() {
    if (this._data) return this._data;
    if (this.method === METHOD_STORE) {
      this._data = this.raw.slice();
      return this._data;
    }
    if (this.method === METHOD_DEFLATE) {
      this._data = await inflateRaw(this.raw);
      return this._data;
    }
    throw new Error(`Unsupported ZIP compression method ${this.method} for ${this.rawName}`);
  }

  async async(type = "string") {
    const bytes = await this.getUint8Array();
    switch (String(type).toLowerCase()) {
      case "string":
        return new TextDecoder("utf-8").decode(bytes);
      case "uint8array":
        return bytes.slice();
      case "arraybuffer":
        return bytes.buffer.slice(bytes.byteOffset, bytes.byteOffset + bytes.byteLength);
      case "base64":
        return bytesToBase64(bytes);
      default:
        throw new Error(`Unsupported entry async type: ${String(type)}`);
    }
  }

  _setData(bytes, compression = "DEFLATE") {
    this._data = bytes;
    this._raw = null;
    this.raw = null;
    this._dirty = true;
    this.compression = String(compression || "DEFLATE").toUpperCase() === "STORE" ? "STORE" : "DEFLATE";
  }
}

export class ZipArchive {
  constructor() {
    this.entries = new Map();
  }

  static async loadAsync(input) {
    const bytes = toU8(input);
    const archive = new ZipArchive();
    archive._parse(bytes);
    return archive;
  }

  _parse(bytes) {
    if (bytes.length < 22) throw new Error("Invalid ZIP archive: too small");
    const view = new DataView(bytes.buffer, bytes.byteOffset, bytes.byteLength);
    const min = Math.max(0, bytes.length - 22 - 0xffff);
    let eocd = -1;
    for (let i = bytes.length - 22; i >= min; i--) {
      if (view.getUint32(i, true) === EOCD_SIG) {
        const commentLength = view.getUint16(i + 20, true);
        if (i + 22 + commentLength === bytes.length) {
          eocd = i;
          break;
        }
      }
    }
    if (eocd < 0) throw new Error("Invalid ZIP archive: missing end of central directory");
    const total = view.getUint16(eocd + 10, true);
    const cdSize = view.getUint32(eocd + 12, true);
    const cdOffset = view.getUint32(eocd + 16, true);
    if (total === 0xffff || cdSize === 0xffffffff || cdOffset === 0xffffffff) {
      throw new Error("ZIP64 archives are not supported");
    }
    if (cdOffset + cdSize > bytes.length) throw new Error("Invalid ZIP archive: central directory out of range");

    let pos = cdOffset;
    for (let index = 0; index < total; index++) {
      if (pos + 46 > bytes.length) throw new Error("Invalid ZIP archive: truncated central directory");
      if (view.getUint32(pos, true) !== CENTRAL_SIG) {
        throw new Error("Invalid ZIP archive: bad central directory entry");
      }
      const flags = view.getUint16(pos + 8, true);
      if (flags & FLAG_ENCRYPTED) throw new Error("Encrypted ZIP entries are not supported");
      const method = view.getUint16(pos + 10, true);
      if (method !== METHOD_STORE && method !== METHOD_DEFLATE) {
        throw new Error(`Unsupported ZIP compression method ${method}`);
      }
      const modTime = view.getUint16(pos + 12, true);
      const modDate = view.getUint16(pos + 14, true);
      const crc = view.getUint32(pos + 16, true);
      const compSize = view.getUint32(pos + 20, true);
      const uncompSize = view.getUint32(pos + 24, true);
      const nameLen = view.getUint16(pos + 28, true);
      const extraLen = view.getUint16(pos + 30, true);
      const commentLen = view.getUint16(pos + 32, true);
      const externalAttr = view.getUint32(pos + 38, true);
      const localOffset = view.getUint32(pos + 42, true);
      const nameEnd = pos + 46 + nameLen;
      if (nameEnd + extraLen + commentLen > bytes.length) {
        throw new Error("Invalid ZIP archive: truncated entry metadata");
      }
      const rawName = decodeName(bytes.subarray(pos + 46, nameEnd), flags);
      if (compSize === 0xffffffff || uncompSize === 0xffffffff || localOffset === 0xffffffff) {
        throw new Error("ZIP64 entries are not supported");
      }
      if (localOffset + 30 > bytes.length || view.getUint32(localOffset, true) !== LOCAL_SIG) {
        throw new Error("Invalid ZIP archive: bad local file header");
      }
      const localNameLen = view.getUint16(localOffset + 26, true);
      const localExtraLen = view.getUint16(localOffset + 28, true);
      const dataStart = localOffset + 30 + localNameLen + localExtraLen;
      const dataEnd = dataStart + compSize;
      if (dataEnd > bytes.length) throw new Error("Invalid ZIP archive: entry data out of range");
      const name = normalizePath(rawName);
      if (!name || this.entries.has(name)) {
        pos = nameEnd + extraLen + commentLen;
        continue;
      }
      this.entries.set(
        name,
        new ZipEntry(this, {
          rawName,
          method,
          flags,
          modTime,
          modDate,
          crc32: crc,
          uncompressedSize: uncompSize,
          raw: bytes.subarray(dataStart, dataEnd),
          externalAttr,
          dirty: false,
          compression: method === METHOD_STORE ? "STORE" : "DEFLATE",
        }),
      );
      pos = nameEnd + extraLen + commentLen;
    }
  }

  file(name, data, options) {
    const key = normalizePath(name);
    if (arguments.length === 1) return this.entries.get(key);
    if (data === null || data === undefined) {
      this.entries.delete(key);
      return this;
    }
    const bytes =
      typeof data === "string"
        ? new TextEncoder().encode(data)
        : data instanceof Uint8Array
          ? data
          : toU8(data);
    const compression = options?.compression || "DEFLATE";
    const existing = this.entries.get(key);
    if (existing) {
      existing._setData(bytes, compression);
    } else {
      const entry = new ZipEntry(this, {
        rawName: key,
        method: METHOD_DEFLATE,
        flags: FLAG_UTF8,
        modTime: 0,
        modDate: 0x21,
        crc32: 0,
        uncompressedSize: 0,
        raw: null,
        externalAttr: 0,
        dirty: true,
        compression,
        data: bytes,
      });
      entry._setData(bytes, compression);
      this.entries.set(key, entry);
    }
    return this;
  }

  remove(name) {
    this.entries.delete(normalizePath(name));
    return this;
  }

  forEach(callback) {
    for (const [name, entry] of this.entries) callback(name, entry);
  }

  async generateAsync(options = {}) {
    const localParts = [];
    const centralParts = [];
    let offset = 0;
    let count = 0;

    for (const [name, entry] of this.entries) {
      const nameBytes = new TextEncoder().encode(entry.rawName || name);
      let method;
      let compressed;
      let crc;
      let uncompressedSize;
      let flags = FLAG_UTF8;
      let modTime = entry.modTime || 0;
      let modDate = entry.modDate || 0x21;

      if (entry._dirty) {
        const raw = entry._data || new Uint8Array(0);
        uncompressedSize = raw.length;
        crc = crc32(raw);
        if (entry.compression === "STORE" || raw.length === 0) {
          method = METHOD_STORE;
          compressed = raw;
        } else {
          method = METHOD_DEFLATE;
          compressed = await deflateRaw(raw);
        }
      } else {
        method = entry.method;
        compressed = entry.raw || new Uint8Array(0);
        crc = entry.crc32;
        uncompressedSize = entry.uncompressedSize;
      }

      const localHeader = new Uint8Array(30);
      const localView = new DataView(localHeader.buffer);
      writeU32(localView, 0, LOCAL_SIG);
      writeU16(localView, 4, 20);
      writeU16(localView, 6, flags);
      writeU16(localView, 8, method);
      writeU16(localView, 10, modTime);
      writeU16(localView, 12, modDate);
      writeU32(localView, 14, crc);
      writeU32(localView, 18, compressed.length);
      writeU32(localView, 22, uncompressedSize);
      writeU16(localView, 26, nameBytes.length);
      writeU16(localView, 28, 0);
      localParts.push(localHeader, nameBytes, compressed);

      const centralHeader = new Uint8Array(46);
      const centralView = new DataView(centralHeader.buffer);
      writeU32(centralView, 0, CENTRAL_SIG);
      writeU16(centralView, 4, 20);
      writeU16(centralView, 6, 20);
      writeU16(centralView, 8, flags);
      writeU16(centralView, 10, method);
      writeU16(centralView, 12, modTime);
      writeU16(centralView, 14, modDate);
      writeU32(centralView, 16, crc);
      writeU32(centralView, 20, compressed.length);
      writeU32(centralView, 24, uncompressedSize);
      writeU16(centralView, 28, nameBytes.length);
      writeU16(centralView, 30, 0);
      writeU16(centralView, 32, 0);
      writeU16(centralView, 34, 0);
      writeU16(centralView, 36, 0);
      writeU32(centralView, 38, entry.externalAttr || 0);
      writeU32(centralView, 42, offset);
      centralParts.push(centralHeader, nameBytes);

      offset += localHeader.length + nameBytes.length + compressed.length;
      count++;
    }

    if (count > 0xffff) throw new Error("ZIP archive has too many entries");
    const cdOffset = offset;
    let cdSize = 0;
    for (const part of centralParts) cdSize += part.length;

    const eocd = new Uint8Array(22);
    const eocdView = new DataView(eocd.buffer);
    writeU32(eocdView, 0, EOCD_SIG);
    writeU16(eocdView, 4, 0);
    writeU16(eocdView, 6, 0);
    writeU16(eocdView, 8, count);
    writeU16(eocdView, 10, count);
    writeU32(eocdView, 12, cdSize);
    writeU32(eocdView, 16, cdOffset);
    writeU16(eocdView, 20, 0);

    const parts = [...localParts, ...centralParts, eocd];
    const totalLength = offset + cdSize + eocd.length;
    const bytes = concatParts(parts, totalLength);
    const type = String(options?.type || "uint8array").toLowerCase();
    if (type === "uint8array") return bytes;
    if (type === "arraybuffer") return bytes.buffer.slice(bytes.byteOffset, bytes.byteOffset + bytes.byteLength);
    if (type === "blob") return new Blob([bytes], { type: "application/zip" });
    if (type === "base64") return bytesToBase64(bytes);
    throw new Error(`Unsupported ZIP output type: ${String(options?.type)}`);
  }
}
