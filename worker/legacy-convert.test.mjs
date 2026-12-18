import assert from "node:assert/strict";
import test from "node:test";
import {
  CONVERSION_CHUNK_BYTES,
  createLegacyService,
  decodeBase64Bytes,
  encodeBase64Bytes,
  legacyConversionPlan,
  normalizeLegacyFileType,
} from "./legacy-convert.mjs";
import activate from "./main.mjs";

test("legacyConversionPlan maps legacy extensions to OOXML outputs and back", () => {
  assert.equal(normalizeLegacyFileType(".DOC"), "doc");
  assert.equal(normalizeLegacyFileType("xls"), "xls");

  assert.deepEqual(legacyConversionPlan("doc", "toOoxml"), {
    kind: "word",
    ooxmlType: "docm",
    saveFormat: 13,
    ext: "doc",
    inputType: "doc",
    outputType: "docm",
  });
  assert.equal(legacyConversionPlan("dot", "toOoxml").outputType, "docm");
  assert.equal(legacyConversionPlan("xls", "toOoxml").outputType, "xlsm");
  assert.equal(legacyConversionPlan("xlt", "toOoxml").saveFormat, 52);
  assert.equal(legacyConversionPlan("ppt", "toOoxml").outputType, "pptm");
  assert.equal(legacyConversionPlan("pps", "toOoxml").kind, "ppt");
  assert.equal(legacyConversionPlan("pot", "toOoxml").saveFormat, 25);

  assert.deepEqual(legacyConversionPlan("doc", "toModern"), {
    kind: "word",
    ooxmlType: "docm",
    saveFormat: 12,
    ext: "doc",
    inputType: "docm",
    outputType: "docx",
  });
  assert.equal(legacyConversionPlan("xls", "toModern").outputType, "xlsx");
  assert.equal(legacyConversionPlan("xls", "toModern").inputType, "xlsm");
  assert.equal(legacyConversionPlan("xls", "toModern").saveFormat, 51);
  assert.equal(legacyConversionPlan("dot", "toModern").outputType, "dotx");
  assert.equal(legacyConversionPlan("dot", "toModern").saveFormat, 14);
  assert.equal(legacyConversionPlan("xlt", "toModern").outputType, "xltx");
  assert.equal(legacyConversionPlan("xlt", "toModern").saveFormat, 54);
  assert.equal(legacyConversionPlan("ppt", "toModern").outputType, "pptx");
  assert.equal(legacyConversionPlan("pps", "toModern").outputType, "ppsx");
  assert.equal(legacyConversionPlan("pps", "toModern").saveFormat, 28);
  assert.equal(legacyConversionPlan("pot", "toModern").outputType, "potx");
  assert.equal(legacyConversionPlan("pot", "toModern").saveFormat, 26);

  assert.equal(legacyConversionPlan("doc", "fromOoxml").outputType, "doc");
  assert.equal(legacyConversionPlan("dot", "fromOoxml").inputType, "docm");
  assert.equal(legacyConversionPlan("xls", "fromOoxml").saveFormat, 56);
  assert.equal(legacyConversionPlan("xlt", "fromOoxml").saveFormat, 17);
  assert.equal(legacyConversionPlan("ppt", "fromOoxml").saveFormat, 1);
  assert.equal(legacyConversionPlan("pps", "fromOoxml").saveFormat, 7);
  assert.equal(legacyConversionPlan("pot", "fromOoxml").saveFormat, 5);

  assert.equal(legacyConversionPlan("docx", "toOoxml"), null);
  assert.equal(legacyConversionPlan("doc", "sideways"), null);
  assert.equal(legacyConversionPlan("", "toOoxml"), null);
});

test("legacy conversion base64 helpers round-trip binary bytes", () => {
  const input = Uint8Array.from([0, 1, 2, 127, 128, 200, 255]);
  const encoded = encodeBase64Bytes(input);
  assert.equal(encoded, "AAECf4DI/w==");
  assert.deepEqual([...decodeBase64Bytes(encoded)], [...input]);
  assert.throws(() => decodeBase64Bytes(""), /Missing bytesBase64/);
});

test("trusted worker registers legacy.convert and validates request input", async () => {
  const handlers = new Map();
  let logged = "";
  const fakeOrca = {
    log(message) {
      logged = message;
    },
    panels: {
      handle(name, handler) {
        handlers.set(name, handler);
        return { dispose() {} };
      },
    },
  };
  activate(fakeOrca);
  for (const name of [
    "legacy.convert",
    "legacy.begin",
    "legacy.chunk",
    "legacy.finish",
    "legacy.read",
    "legacy.abort",
  ]) {
    assert.ok(handlers.has(name), `missing handler ${name}`);
  }

  const handler = handlers.get("legacy.convert");
  const service = createLegacyService();
  assert.throws(() => service.convertRequest(null), /Invalid legacy conversion request/);
  await assert.rejects(
    handler({ direction: "sideways", fileType: "doc", bytesBase64: "AA==" }, {}),
    /Unsupported conversion direction/,
  );
  await assert.rejects(
    handler({ direction: "toOoxml", fileType: "xlsx", bytesBase64: "AA==" }, {}),
    /Unsupported legacy Office format/,
  );
  assert.equal(logged, "");
});

test("legacy service transfers files in bounded chunks and reassembles output", async () => {
  const input = Buffer.alloc(CONVERSION_CHUNK_BYTES * 2 + 123, 0x41);
  const reversed = Buffer.from(input).reverse();
  const service = createLegacyService(
    () => {},
    {
      convert: async ({ direction, fileType, bytes }) => {
        assert.equal(direction, "toOoxml");
        assert.equal(fileType, "doc");
        assert.equal(bytes.length, input.length);
        return { fileType: "docm", bytes: reversed, converter: "fake" };
      },
    },
  );
  const begin = service.beginRequest({
    direction: "toOoxml",
    fileType: "doc",
    totalBytes: input.length,
  });
  assert.equal(begin.chunkSize, CONVERSION_CHUNK_BYTES);
  assert.equal(typeof begin.id, "string");

  assert.throws(
    () =>
      service.chunkRequest({
        id: begin.id,
        index: 1,
        dataBase64: encodeBase64Bytes(input.subarray(0, 10)),
      }),
    /out of order/,
  );
  let offset = 0;
  let index = 0;
  while (offset < input.length) {
    const chunk = input.subarray(offset, offset + CONVERSION_CHUNK_BYTES);
    const progress = service.chunkRequest({
      id: begin.id,
      index,
      dataBase64: encodeBase64Bytes(chunk),
    });
    assert.equal(progress.nextIndex, index + 1);
    offset += chunk.length;
    index++;
  }
  const finished = await service.finishRequest({ id: begin.id });
  assert.equal(finished.fileType, "docm");
  assert.equal(finished.totalBytes, input.length);
  assert.equal(finished.converter, "fake");

  const parts = [];
  let readOffset = 0;
  for (;;) {
    const part = service.readRequest({
      id: begin.id,
      offset: readOffset,
      length: CONVERSION_CHUNK_BYTES,
    });
    parts.push(Buffer.from(part.dataBase64, "base64"));
    assert.equal(part.offset, readOffset);
    readOffset = part.nextOffset;
    if (part.done) break;
  }
  assert.deepEqual(Buffer.concat(parts), reversed);
  assert.equal(service.abortRequest({ id: begin.id }).ok, true);
});

test("legacy service validates incomplete transfers and rejects oversized chunks", () => {
  const service = createLegacyService(
    () => {},
    { convert: async () => ({ fileType: "docm", bytes: Buffer.from("x"), converter: "fake" }) },
  );
  assert.throws(
    () => service.beginRequest({ direction: "toOoxml", fileType: "txt", totalBytes: 10 }),
    /Unsupported legacy Office format/,
  );
  assert.throws(
    () => service.beginRequest({ direction: "toOoxml", fileType: "doc", totalBytes: 0 }),
    /Invalid legacy conversion byte length/,
  );
  const begin = service.beginRequest({ direction: "toOoxml", fileType: "doc", totalBytes: 20 });
  assert.throws(
    () =>
      service.chunkRequest({
        id: begin.id,
        index: 0,
        dataBase64: encodeBase64Bytes(Buffer.alloc(CONVERSION_CHUNK_BYTES + 1)),
      }),
    /chunk too large/,
  );
  service.chunkRequest({
    id: begin.id,
    index: 0,
    dataBase64: encodeBase64Bytes(Buffer.alloc(10)),
  });
  assert.throws(() => service.finishRequest({ id: begin.id }), /received 10 of 20 bytes/);
  assert.throws(
    () => service.readRequest({ id: begin.id, offset: 0, length: 10 }),
    /Unknown or expired/,
  );
});
