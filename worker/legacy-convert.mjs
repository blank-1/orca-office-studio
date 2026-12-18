/**
 * Legacy Office (.doc/.dot/.xls/.xlt/.ppt/.pps/.pot) conversion service for the
 * trusted worker. Converts legacy binaries to macro-enabled OOXML for editing,
 * converts edited OOXML back to the original legacy format, and can export a
 * macro-free modern OOXML copy (.docx/.xlsx/.pptx).
 */

import { execFile } from "node:child_process";
import { existsSync } from "node:fs";
import { mkdtemp, mkdir, readFile, rm, writeFile } from "node:fs/promises";
import os from "node:os";
import path from "node:path";
import { fileURLToPath, pathToFileURL } from "node:url";
import { promisify } from "node:util";

const execFileAsync = promisify(execFile);
const SCRIPT_DIR = path.dirname(fileURLToPath(import.meta.url));
const POWERSHELL_SCRIPT = path.join(SCRIPT_DIR, "convert.ps1");
const MAX_INPUT_BYTES = 128 * 1024 * 1024;

/** Raw bytes per chunk for request/response messages kept below host bridge limits. */
export const CONVERSION_CHUNK_BYTES = 16 * 1024;

/**
 * @typedef {'toOoxml'|'fromOoxml'|'toModern'} ConversionDirection
 * @typedef {{kind:'word'|'excel'|'ppt', ooxmlType:string, saveFormat:number}} LegacySpec
 */

/** @type {Record<string, LegacySpec>} */
const LEGACY_SPECS = Object.freeze({
  doc: { kind: "word", ooxmlType: "docm", saveFormat: 0 },
  dot: { kind: "word", ooxmlType: "docm", saveFormat: 1 },
  xls: { kind: "excel", ooxmlType: "xlsm", saveFormat: 56 },
  xlt: { kind: "excel", ooxmlType: "xlsm", saveFormat: 17 },
  ppt: { kind: "ppt", ooxmlType: "pptm", saveFormat: 1 },
  pps: { kind: "ppt", ooxmlType: "pptm", saveFormat: 7 },
  pot: { kind: "ppt", ooxmlType: "pptm", saveFormat: 5 },
});

const OOXML_SAVE_FORMATS = Object.freeze({ word: 13, excel: 52, ppt: 25 });
const MODERN_OOXML_BY_EXT = Object.freeze({
  doc: { outputType: "docx", saveFormat: 12 },
  dot: { outputType: "dotx", saveFormat: 14 },
  xls: { outputType: "xlsx", saveFormat: 51 },
  xlt: { outputType: "xltx", saveFormat: 54 },
  ppt: { outputType: "pptx", saveFormat: 24 },
  pps: { outputType: "ppsx", saveFormat: 28 },
  pot: { outputType: "potx", saveFormat: 26 },
});

export const LEGACY_EXTENSIONS = Object.freeze(Object.keys(LEGACY_SPECS));

export function normalizeLegacyFileType(fileType) {
  return String(fileType || "")
    .trim()
    .replace(/^\.+/, "")
    .toLowerCase();
}

/** Return the conversion plan for a legacy extension, or null when unsupported. */
export function legacyConversionPlan(fileType, direction) {
  const ext = normalizeLegacyFileType(fileType);
  const spec = LEGACY_SPECS[ext];
  if (!spec || !["toOoxml", "fromOoxml", "toModern"].includes(direction)) return null;
  if (direction === "toModern") {
    const modern = MODERN_OOXML_BY_EXT[ext];
    return {
      ...spec,
      ext,
      saveFormat: modern.saveFormat,
      inputType: spec.ooxmlType,
      outputType: modern.outputType,
    };
  }
  const saveFormat = direction === "toOoxml" ? OOXML_SAVE_FORMATS[spec.kind] : spec.saveFormat;
  const inputType = direction === "toOoxml" ? ext : spec.ooxmlType;
  const outputType = direction === "toOoxml" ? spec.ooxmlType : ext;
  return { ...spec, ext, saveFormat, inputType, outputType };
}

export function encodeBase64Bytes(bytes) {
  const buf = Buffer.isBuffer(bytes) ? bytes : Buffer.from(bytes);
  return buf.toString("base64");
}

export function decodeBase64Bytes(value) {
  if (typeof value !== "string" || !value) throw new Error("Missing bytesBase64 in conversion request");
  const buf = Buffer.from(value, "base64");
  if (buf.length > MAX_INPUT_BYTES) {
    throw new Error(`File is too large for legacy conversion (${buf.length} bytes, limit ${MAX_INPUT_BYTES})`);
  }
  return buf;
}

function executableName(base) {
  return process.platform === "win32" ? `${base}.exe` : base;
}

/** Locate a native LibreOffice executable on PATH or in standard install locations. */
export function findSoffice() {
  const override = String(process.env.OFFICE_STUDIO_SOFFICE || "").trim();
  const candidates = [];
  if (override) candidates.push(override);
  if (process.platform === "win32") {
    candidates.push(
      "C:\\Program Files\\LibreOffice\\program\\soffice.exe",
      "C:\\Program Files (x86)\\LibreOffice\\program\\soffice.exe",
    );
  } else if (process.platform === "darwin") {
    candidates.push("/Applications/LibreOffice.app/Contents/MacOS/soffice");
  }
  for (const dir of String(process.env.PATH || "").split(path.delimiter)) {
    if (!dir) continue;
    candidates.push(path.join(dir, executableName("soffice")));
    candidates.push(path.join(dir, executableName("libreoffice")));
  }
  for (const candidate of candidates) {
    try {
      if (candidate && existsSync(candidate)) return candidate;
    } catch {
      // ignore unreadable PATH entries
    }
  }
  return "";
}

async function runExecutable(file, args, options = {}) {
  try {
    const result = await execFileAsync(file, args, {
      timeout: Number(options.timeout) || 120_000,
      maxBuffer: 4 * 1024 * 1024,
      windowsHide: true,
      ...(options.cwd ? { cwd: options.cwd } : {}),
    });
    return {
      stdout: String(result.stdout || ""),
      stderr: String(result.stderr || ""),
    };
  } catch (err) {
    const stderr = String(err?.stderr || "").trim();
    const stdout = String(err?.stdout || "").trim();
    const detail = stderr || stdout || (err instanceof Error ? err.message : String(err));
    throw new Error(`converter process failed: ${detail}`);
  }
}

async function convertWithLibreOffice(plan, inputPath, outDir, profileDir, direction) {
  const soffice = plan.soffice;
  await mkdir(profileDir, { recursive: true });
  await mkdir(outDir, { recursive: true });
  const base = path.basename(inputPath).replace(/\.[^.]+$/, "");
  const expected = path.join(outDir, `${base}.${plan.outputType}`);
  await runExecutable(
    soffice,
    [
      "--headless",
      "--norestore",
      `-env:UserInstallation=${pathToFileURL(path.join(profileDir, "profile")).href}`,
      "--convert-to",
      plan.outputType,
      "--outdir",
      outDir,
      inputPath,
    ],
    { timeout: 120_000 },
  );
  if (!existsSync(expected)) {
    throw new Error(`LibreOffice did not produce ${path.basename(expected)}`);
  }
  return { outputPath: expected, converter: "libreoffice" };
}

async function convertWithOfficeCom(plan, inputPath, outputPath) {
  if (process.platform !== "win32") {
    throw new Error("Office/WPS COM conversion is only available on Windows");
  }
  const powershell = path.join(
    process.env.SystemRoot || "C:\\Windows",
    "System32",
    "WindowsPowerShell",
    "v1.0",
    "powershell.exe",
  );
  if (!existsSync(powershell)) {
    throw new Error("Windows PowerShell is not available for Office/WPS conversion");
  }
  if (!existsSync(POWERSHELL_SCRIPT)) {
    throw new Error("Missing worker/convert.ps1 script");
  }
  const { stdout } = await runExecutable(
    powershell,
    [
      "-NoProfile",
      "-NonInteractive",
      "-ExecutionPolicy",
      "Bypass",
      "-File",
      POWERSHELL_SCRIPT,
      "-Kind",
      plan.kind,
      "-InputPath",
      inputPath,
      "-OutputPath",
      outputPath,
      "-SaveFormat",
      String(plan.saveFormat),
    ],
    { timeout: 180_000 },
  );
  if (!existsSync(outputPath)) {
    const detail = stdout.trim();
    throw new Error(`Office/WPS conversion did not produce output${detail ? `: ${detail}` : ""}`);
  }
  const marker = /CONVERTER=([a-z]+)/i.exec(stdout);
  return { outputPath, converter: marker ? marker[1].toLowerCase() : "office" };
}

function pickConverterOrder(plan) {
  const forced = String(process.env.OFFICE_STUDIO_CONVERTER || "")
    .trim()
    .toLowerCase();
  if (forced === "libreoffice" || forced === "soffice") return ["libreoffice"];
  if (forced === "office" || forced === "wps") return ["office"];
  const order = [];
  if (plan.soffice) order.push("libreoffice");
  if (process.platform === "win32") order.push("office");
  if (!order.length && plan.soffice) order.push("libreoffice");
  return order;
}

/** Convert a legacy file buffer in a supported direction. Exported for worker/tests. */
export async function convertLegacyBuffer({ direction, fileType, bytes, options = {} }) {
  if (!["toOoxml", "fromOoxml", "toModern"].includes(direction)) {
    throw new Error(`Unsupported conversion direction: ${String(direction)}`);
  }
  const plan = legacyConversionPlan(fileType, direction);
  if (!plan) throw new Error(`Unsupported legacy Office format: ${String(fileType)}`);
  const input = Buffer.isBuffer(bytes) ? bytes : Buffer.from(bytes || []);
  if (!input.length) throw new Error("Conversion input is empty");
  if (input.length > MAX_INPUT_BYTES) {
    throw new Error(`File is too large for legacy conversion (${input.length} bytes, limit ${MAX_INPUT_BYTES})`);
  }
  const soffice = options.soffice ?? findSoffice();
  const conversionPlan = { ...plan, soffice };
  const tempRoot = await mkdtemp(path.join(os.tmpdir(), "orca-office-studio-legacy-"));
  const inputDir = path.join(tempRoot, "in");
  const outDir = path.join(tempRoot, "out");
  const profileDir = path.join(tempRoot, "profile");
  await mkdir(inputDir, { recursive: true });
  await mkdir(outDir, { recursive: true });
  const inputPath = path.join(inputDir, `input.${plan.inputType}`);
  await writeFile(inputPath, input);

  try {
    const order = pickConverterOrder(conversionPlan);
    if (!order.length) {
      throw new Error(
        "No legacy Office converter found. Install LibreOffice (soffice), or on Windows install Microsoft Office or WPS Office.",
      );
    }
    const failures = [];
    for (const converter of order) {
      try {
        let result;
        if (converter === "libreoffice") {
          result = await convertWithLibreOffice(
            conversionPlan,
            inputPath,
            outDir,
            profileDir,
            direction,
          );
        } else {
          const outputPath = path.join(outDir, `output.${plan.outputType}`);
          result = await convertWithOfficeCom(conversionPlan, inputPath, outputPath);
        }
        const outputBytes = await readFile(result.outputPath);
        if (!outputBytes.length) throw new Error("converter produced an empty file");
        return {
          fileType: plan.outputType,
          bytes: outputBytes,
          converter: result.converter,
        };
      } catch (err) {
        failures.push(`${converter}: ${err instanceof Error ? err.message : String(err)}`);
      }
    }
    throw new Error(failures.join("; "));
  } finally {
    await rm(tempRoot, { recursive: true, force: true }).catch(() => {});
  }
}

export function createLegacyService(logger = () => {}, options = {}) {
  const convert = typeof options.convert === "function" ? options.convert : convertLegacyBuffer;
  const pending = new Map();
  let queue = Promise.resolve();
  function serialize(task) {
    const next = queue.then(task, task);
    queue = next.then(
      () => {},
      () => {},
    );
    return next;
  }
  function newTransferId() {
    try {
      return globalThis.crypto?.randomUUID?.();
    } catch {
      // ignore
    }
    return `legacy-${Date.now().toString(36)}-${Math.random().toString(36).slice(2, 10)}`;
  }
  function requireState(id) {
    const state = typeof id === "string" ? pending.get(id) : null;
    if (!state) throw new Error("Unknown or expired legacy conversion transfer");
    return state;
  }
  return {
    convertRequest(input) {
      if (!input || typeof input !== "object") {
        throw new Error("Invalid legacy conversion request");
      }
      const { direction, fileType, bytesBase64 } = input;
      const bytes = decodeBase64Bytes(bytesBase64);
      return serialize(async () => {
        const result = await convert({ direction, fileType, bytes });
        logger(`legacy convert ${fileType} ${direction} via ${result.converter} (${result.bytes.length} bytes)`);
        return {
          fileType: result.fileType,
          bytesBase64: encodeBase64Bytes(result.bytes),
          converter: result.converter,
        };
      });
    },
    beginRequest(input) {
      if (!input || typeof input !== "object") {
        throw new Error("Invalid legacy conversion begin request");
      }
      const { direction, fileType, totalBytes } = input;
      const plan = legacyConversionPlan(fileType, direction);
      if (!plan) throw new Error(`Unsupported legacy Office format: ${String(fileType)}`);
      const total = Number(totalBytes);
      if (!Number.isInteger(total) || total <= 0) {
        throw new Error("Invalid legacy conversion byte length");
      }
      if (total > MAX_INPUT_BYTES) {
        throw new Error(`File is too large for legacy conversion (${total} bytes, limit ${MAX_INPUT_BYTES})`);
      }
      // Bound snapshots/transfers so abandoned uploads do not accumulate forever.
      const now = Date.now();
      for (const [id, state] of pending) {
        if (now - state.createdAt > 10 * 60_000) pending.delete(id);
      }
      const id = newTransferId();
      const state = {
        id,
        plan,
        direction,
        fileType,
        totalBytes: total,
        receivedBytes: 0,
        chunks: [],
        output: null,
        outputType: "",
        converter: "",
        createdAt: now,
      };
      pending.set(id, state);
      return { id, chunkSize: CONVERSION_CHUNK_BYTES };
    },
    chunkRequest(input) {
      if (!input || typeof input !== "object") {
        throw new Error("Invalid legacy conversion chunk request");
      }
      const state = requireState(input.id);
      const index = Number(input.index);
      if (!Number.isInteger(index) || index !== state.chunks.length) {
        throw new Error(`Legacy conversion chunk out of order: expected ${state.chunks.length}`);
      }
      const chunk = decodeBase64Bytes(input.dataBase64);
      if (chunk.length > CONVERSION_CHUNK_BYTES) {
        throw new Error(`Legacy conversion chunk too large: ${chunk.length} bytes`);
      }
      if (state.receivedBytes + chunk.length > state.totalBytes) {
        throw new Error("Legacy conversion chunks exceed declared byte length");
      }
      state.chunks.push(chunk);
      state.receivedBytes += chunk.length;
      return { receivedBytes: state.receivedBytes, nextIndex: state.chunks.length };
    },
    finishRequest(input) {
      if (!input || typeof input !== "object") {
        throw new Error("Invalid legacy conversion finish request");
      }
      const state = requireState(input.id);
      if (state.receivedBytes !== state.totalBytes) {
        pending.delete(state.id);
        throw new Error(
          `Legacy conversion received ${state.receivedBytes} of ${state.totalBytes} bytes`,
        );
      }
      const bytes = Buffer.concat(state.chunks, state.totalBytes);
      state.chunks = [];
      return serialize(async () => {
        try {
          const result = await convert({
            direction: state.direction,
            fileType: state.fileType,
            bytes,
          });
          state.output = result.bytes;
          state.outputType = result.fileType;
          state.converter = result.converter;
          state.receivedBytes = 0;
          state.totalBytes = result.bytes.length;
          logger(`legacy convert ${state.fileType} ${state.direction} via ${result.converter} (${result.bytes.length} bytes)`);
          return {
            fileType: result.fileType,
            totalBytes: result.bytes.length,
            converter: result.converter,
          };
        } catch (err) {
          pending.delete(state.id);
          throw err;
        }
      });
    },
    readRequest(input) {
      if (!input || typeof input !== "object") {
        throw new Error("Invalid legacy conversion read request");
      }
      const state = requireState(input.id);
      if (!state.output) throw new Error("Legacy conversion has not finished");
      const offset = Number(input.offset);
      if (!Number.isInteger(offset) || offset < 0 || offset > state.output.length) {
        throw new Error("Invalid legacy conversion read offset");
      }
      const requested = Number(input.length);
      const length = Number.isFinite(requested) && requested > 0
        ? Math.min(CONVERSION_CHUNK_BYTES, Math.floor(requested))
        : CONVERSION_CHUNK_BYTES;
      const end = Math.min(state.output.length, offset + length);
      const slice = state.output.subarray(offset, end);
      const done = end >= state.output.length;
      if (done) pending.delete(state.id);
      return {
        dataBase64: slice.toString("base64"),
        offset,
        nextOffset: end,
        totalBytes: state.output.length,
        done,
      };
    },
    abortRequest(input) {
      if (input && typeof input === "object" && typeof input.id === "string") {
        pending.delete(input.id);
      }
      return { ok: true };
    },
  };
}
