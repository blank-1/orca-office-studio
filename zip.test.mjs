import assert from "node:assert/strict";
import test from "node:test";
import { ZipArchive, crc32 } from "./editor/zip.mjs";

// Independent ZIP fixture produced with Python's stdlib zipfile (deflate + store + directory + data descriptors).
const FIXTURE_BASE64 =
  "UEsDBBQAAAAIACoGk10AAAAAAgAAAAAAAAAEAAAAZGlyLwMAUEsDBBQAAAAIACoGk13XsHX6GAAAADYAAAANAAAAZGlyL2hlbGxvLnR4dPNIzcnJ11GI8gxQeLJj2vOpPVweRIgAAFBLAwQUAAAACAAqBpNdAAAAAAIAAAAAAAAADQAAAGRpci9lbXB0eS5iaW4DAFBLAwQUAAAAAAAqBpNdjM4OEEAAAABAAAAABwAAAHJhdy5iaW4AAQIDBAUGBwgJCgsMDQ4PEBESExQVFhcYGRobHB0eHyAhIiMkJSYnKCkqKywtLi8wMTIzNDU2Nzg5Ojs8PT4/UEsBAhQAFAAAAAgAKgaTXQAAAAACAAAAAAAAAAQAAAAAAAAAAAAQAP1BAAAAAGRpci9QSwECFAAUAAAACAAqBpNd17B1+hgAAAA2AAAADQAAAAAAAAAAAAAAgAEkAAAAZGlyL2hlbGxvLnR4dFBLAQIUABQAAAAIACoGk10AAAAAAgAAAAAAAAANAAAAAAAAAAAAAACAAWcAAABkaXIvZW1wdHkuYmluUEsBAhQAFAAAAAAAKgaTXYzODhBAAAAAQAAAAAcAAAAAAAAAAAAAAIABlAAAAHJhdy5iaW5QSwUGAAAAAAQABADdAAAA+QAAAAAA";

function bytesFromBase64(value) {
  const binary = atob(value);
  const bytes = new Uint8Array(binary.length);
  for (let i = 0; i < binary.length; i++) bytes[i] = binary.charCodeAt(i);
  return bytes;
}

test("ZipArchive reads independently produced deflate/store/directory entries", async () => {
  const zip = await ZipArchive.loadAsync(bytesFromBase64(FIXTURE_BASE64));
  const names = [];
  zip.forEach((name) => names.push(name));
  assert.deepEqual(names, ["dir/", "dir/hello.txt", "dir/empty.bin", "raw.bin"]);
  assert.equal(zip.file("dir/").dir, true);
  const hello = await zip.file("dir/hello.txt").async("string");
  assert.equal(hello, "Hello, ZIP 世界\n".repeat(3));
  assert.equal((await zip.file("dir/empty.bin").async("uint8array")).length, 0);
  const raw = await zip.file("raw.bin").async("uint8array");
  assert.deepEqual([...raw], Array.from({ length: 64 }, (_, i) => i));
  const base64 = await zip.file("raw.bin").async("base64");
  assert.deepEqual([...bytesFromBase64(base64)], [...raw]);
  const ab = await zip.file("raw.bin").async("arraybuffer");
  assert.equal(ab.byteLength, 64);
});

test("ZipArchive edits, removes, adds UTF-8 entries and round-trips", async () => {
  const zip = await ZipArchive.loadAsync(bytesFromBase64(FIXTURE_BASE64));
  zip.file("dir/hello.txt", "edited 内容", { compression: "DEFLATE" });
  zip.remove("raw.bin");
  zip.file("new/说明.txt", "新文件", { compression: "DEFLATE" });
  zip.file("new/blob.bin", Uint8Array.from([1, 2, 3]), { compression: "STORE" });
  zip.file("dir/empty.bin", null);

  const out = await zip.generateAsync({ type: "uint8array" });
  assert.equal(out[0], 0x50);
  assert.equal(out[1], 0x4b);
  assert.equal(out[2], 0x03);
  assert.equal(out[3], 0x04);

  const reloaded = await ZipArchive.loadAsync(out);
  assert.equal(await reloaded.file("dir/hello.txt").async("string"), "edited 内容");
  assert.equal(await reloaded.file("new/说明.txt").async("string"), "新文件");
  assert.equal(await reloaded.file("new/blob.bin").async("base64"), "AQID");
  assert.equal(reloaded.file("raw.bin"), undefined);
  assert.equal(reloaded.file("dir/empty.bin"), undefined);

  const arrayBuffer = await reloaded.generateAsync({ type: "arraybuffer" });
  assert.equal(arrayBuffer.byteLength, out.byteLength);
  assert.equal((await ZipArchive.loadAsync(arrayBuffer)).entries.size, reloaded.entries.size);
});

test("ZipArchive rejects invalid input and unsupported async types", async () => {
  await assert.rejects(() => ZipArchive.loadAsync(new Uint8Array(10)), /too small|missing/);
  await assert.rejects(
    () => ZipArchive.loadAsync(new TextEncoder().encode("not a zip archive at all........")),
    /missing end of central directory|Invalid ZIP/,
  );
  const zip = await ZipArchive.loadAsync(bytesFromBase64(FIXTURE_BASE64));
  await assert.rejects(() => zip.file("raw.bin").async("nope"), /Unsupported entry async type/);
  assert.equal(crc32(Uint8Array.from([0x31, 0x32, 0x33])), 0x884863d2);
});
