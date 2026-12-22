import assert from "node:assert/strict";
import test from "node:test";
import { ZipArchive } from "./editor/zip.mjs";
import { PptxDeck, txBodyPlainText } from "./editor/ooxml/model.mjs";
import { DocxDocument } from "./editor/ooxml/docx-model.mjs";
import {
  XlsxWorkbook,
  transformFormulaReferences,
  translateFormulaReferences,
} from "./editor/ooxml/xlsx-model.mjs";
import { resolveColorElement } from "./editor/ooxml/colors.mjs";
import { resolveCssFont } from "./editor/render.mjs";
import {
  computeAutoSumFormula,
  computeCurrentRegion,
  computeFillTarget,
  detectHeaderRow,
  encodeClipboardTable,
  parseClipboardTable,
} from "./editor/xlsx-ui.mjs";
import { replaceLiteral } from "./editor/replace-utils.mjs";
import { renderMarkdown } from "./editor/markdown-ui.mjs";
import { parseXmind } from "./editor/xmind-ui.mjs";

/* --------------------------------------------------------------------------
 * Minimal zero-dependency XML DOM for Node.js unit testing
 * (In Orca's browser frame, native DOMParser & XMLSerializer are used.)
 * -------------------------------------------------------------------------- */

function unescapeXml(s) {
  return s
    .replace(/&lt;/g, "<")
    .replace(/&gt;/g, ">")
    .replace(/&quot;/g, '"')
    .replace(/&apos;/g, "'")
    .replace(/&amp;/g, "&");
}

function escapeXml(s) {
  return String(s)
    .replace(/&/g, "&amp;")
    .replace(/</g, "&lt;")
    .replace(/>/g, "&gt;");
}

function escapeAttr(s) {
  return escapeXml(s).replace(/"/g, "&quot;");
}

class MiniNode {
  constructor(nodeType, nodeName, doc) {
    this.nodeType = nodeType;
    this.nodeName = nodeName;
    this.tagName = nodeName;
    const colon = nodeName.indexOf(":");
    this.prefix = colon >= 0 ? nodeName.slice(0, colon) : null;
    this.localName = colon >= 0 ? nodeName.slice(colon + 1) : nodeName;
    this.ownerDocument = doc;
    this.parentNode = null;
    this.childNodes = [];
    this._attrs = [];
    this._text = "";
  }
  get attributes() { return this._attrs; }
  get firstChild() { return this.childNodes[0] || null; }
  get nextSibling() {
    if (!this.parentNode) return null;
    const i = this.parentNode.childNodes.indexOf(this);
    return i >= 0 ? this.parentNode.childNodes[i + 1] || null : null;
  }
  get textContent() {
    if (this.nodeType === 3) return this._text;
    return this.childNodes.map((c) => c.textContent).join("");
  }
  set textContent(v) {
    if (this.nodeType === 3) {
      this._text = String(v);
      return;
    }
    this.childNodes = [];
    if (v !== "" && v !== null && v !== undefined) {
      const t = new MiniNode(3, "#text", this.ownerDocument);
      t._text = String(v);
      t.parentNode = this;
      this.childNodes.push(t);
    }
  }
  getAttribute(name) {
    const found = this._attrs.find((a) => a.name === name);
    return found ? found.value : null;
  }
  setAttribute(name, value) {
    const str = String(value);
    const existing = this._attrs.find((a) => a.name === name);
    if (existing) {
      existing.value = str;
    } else {
      const colon = name.indexOf(":");
      this._attrs.push({
        name,
        prefix: colon >= 0 ? name.slice(0, colon) : null,
        localName: colon >= 0 ? name.slice(colon + 1) : name,
        value: str,
      });
    }
  }
  setAttributeNS(_ns, qualifiedName, value) {
    this.setAttribute(qualifiedName, value);
  }
  removeAttribute(name) {
    this._attrs = this._attrs.filter((a) => a.name !== name);
  }
  appendChild(child) {
    if (child.parentNode) child.parentNode.removeChild(child);
    child.parentNode = this;
    this.childNodes.push(child);
    return child;
  }
  insertBefore(child, ref) {
    if (!ref) return this.appendChild(child);
    if (child.parentNode) child.parentNode.removeChild(child);
    const idx = this.childNodes.indexOf(ref);
    if (idx < 0) return this.appendChild(child);
    child.parentNode = this;
    this.childNodes.splice(idx, 0, child);
    return child;
  }
  removeChild(child) {
    const idx = this.childNodes.indexOf(child);
    if (idx >= 0) {
      this.childNodes.splice(idx, 1);
      child.parentNode = null;
    }
    return child;
  }
  cloneNode(deep = false) {
    const copy = new MiniNode(this.nodeType, this.nodeName, this.ownerDocument);
    copy._text = this._text;
    copy._attrs = this._attrs.map((a) => ({ ...a }));
    if (deep) {
      for (const ch of this.childNodes) {
        copy.appendChild(ch.cloneNode(true));
      }
    }
    return copy;
  }
}

function parseMiniXml(xmlText) {
  const doc = {
    documentElement: null,
    createElement(name) { return new MiniNode(1, name, doc); },
    createElementNS(_ns, name) { return new MiniNode(1, name, doc); },
  };
  const stack = [];
  const tokenRe = /<\?[\s\S]*?\?>|<!--[\s\S]*?-->|<\/([A-Za-z0-9_.:-]+)\s*>|<([A-Za-z0-9_.:-]+)([^>]*?)(\/?)>|([^<]+)/g;
  let match;
  while ((match = tokenRe.exec(xmlText)) !== null) {
    if (match[0].startsWith("<?") || match[0].startsWith("<!--")) continue;
    if (match[1]) {
      stack.pop();
    } else if (match[2]) {
      const el = new MiniNode(1, match[2], doc);
      const attrStr = match[3] || "";
      const attrRe = /([A-Za-z0-9_.:-]+)\s*=\s*"([^"]*)"/g;
      let am;
      while ((am = attrRe.exec(attrStr)) !== null) {
        el.setAttribute(am[1], unescapeXml(am[2]));
      }
      if (stack.length > 0) stack[stack.length - 1].appendChild(el);
      else doc.documentElement = el;
      if (!match[4]) stack.push(el);
    } else if (match[5] !== undefined && stack.length > 0) {
      const text = unescapeXml(match[5]);
      if (text.length > 0) {
        const t = new MiniNode(3, "#text", doc);
        t._text = text;
        stack[stack.length - 1].appendChild(t);
      }
    }
  }
  return doc;
}

function serializeMiniNode(node) {
  if (node.nodeType === 3) return escapeXml(node._text);
  const attrs = node._attrs.map((a) => ` ${a.name}="${escapeAttr(a.value)}"`).join("");
  if (node.childNodes.length === 0) return `<${node.nodeName}${attrs}/>`;
  return `<${node.nodeName}${attrs}>${node.childNodes.map(serializeMiniNode).join("")}</${node.nodeName}>`;
}

function serializeMiniXml(doc) {
  const root = doc.documentElement || doc;
  return `<?xml version="1.0" encoding="UTF-8" standalone="yes"?>\n${serializeMiniNode(root)}`;
}

const xmlCodec = { parseXml: parseMiniXml, serializeXml: serializeMiniXml };

async function makeSamplePptxBytes() {
  const zip = new ZipArchive();
  zip.file("[Content_Types].xml", `<?xml version="1.0" encoding="UTF-8" standalone="yes"?>
<Types xmlns="http://schemas.openxmlformats.org/package/2006/content-types">
  <Default Extension="rels" ContentType="application/vnd.openxmlformats-package.relationships+xml"/>
  <Default Extension="xml" ContentType="application/xml"/>
  <Override PartName="/ppt/presentation.xml" ContentType="application/vnd.openxmlformats-officedocument.presentationml.presentation.main+xml"/>
  <Override PartName="/ppt/slides/slide1.xml" ContentType="application/vnd.openxmlformats-officedocument.presentationml.slide+xml"/>
  <Override PartName="/ppt/slides/slide2.xml" ContentType="application/vnd.openxmlformats-officedocument.presentationml.slide+xml"/>
</Types>`);

  zip.file("ppt/presentation.xml", `<?xml version="1.0" encoding="UTF-8" standalone="yes"?>
<p:presentation xmlns:a="http://schemas.openxmlformats.org/drawingml/2006/main" xmlns:r="http://schemas.openxmlformats.org/officeDocument/2006/relationships" xmlns:p="http://schemas.openxmlformats.org/presentationml/2006/main">
  <p:sldIdLst>
    <p:sldId id="256" r:id="rId1"/>
    <p:sldId id="257" r:id="rId2"/>
  </p:sldIdLst>
  <p:sldSz cx="12192000" cy="6858000"/>
</p:presentation>`);

  zip.file("ppt/_rels/presentation.xml.rels", `<?xml version="1.0" encoding="UTF-8" standalone="yes"?>
<Relationships xmlns="http://schemas.openxmlformats.org/package/2006/relationships">
  <Relationship Id="rId1" Type="http://schemas.openxmlformats.org/officeDocument/2006/relationships/slide" Target="slides/slide1.xml"/>
  <Relationship Id="rId2" Type="http://schemas.openxmlformats.org/officeDocument/2006/relationships/slide" Target="slides/slide2.xml"/>
</Relationships>`);

  zip.file("ppt/slides/slide1.xml", `<?xml version="1.0" encoding="UTF-8" standalone="yes"?>
<p:sld xmlns:a="http://schemas.openxmlformats.org/drawingml/2006/main" xmlns:r="http://schemas.openxmlformats.org/officeDocument/2006/relationships" xmlns:p="http://schemas.openxmlformats.org/presentationml/2006/main">
  <p:cSld>
    <p:spTree>
      <p:nvGrpSpPr><p:cNvPr id="1" name=""/><p:cNvGrpSpPr/><p:nvPr/></p:nvGrpSpPr>
      <p:grpSpPr/>
      <p:sp>
        <p:nvSpPr><p:cNvPr id="2" name="Title 1"/><p:cNvSpPr/><p:nvPr/></p:nvSpPr>
        <p:spPr>
          <a:xfrm><a:off x="914400" y="457200"/><a:ext cx="8000000" cy="1000000"/></a:xfrm>
          <a:prstGeom prst="rect"><a:avLst/></a:prstGeom>
          <a:solidFill><a:srgbClr val="FFFFFF"/></a:solidFill>
        </p:spPr>
        <p:txBody>
          <a:bodyPr/>
          <a:lstStyle/>
          <a:p><a:pPr algn="l"/><a:r><a:rPr lang="ko-KR" sz="3200" b="1"><a:solidFill><a:srgbClr val="112233"/></a:solidFill></a:rPr><a:t>초기 제목</a:t></a:r></a:p>
        </p:txBody>
      </p:sp>
      <p:graphicFrame>
        <p:nvGraphicFramePr><p:cNvPr id="3" name="Table 1"/><p:cNvGraphicFramePr/><p:nvPr/></p:nvGraphicFramePr>
        <p:xfrm><a:off x="914400" y="2000000"/><a:ext cx="6000000" cy="2000000"/></p:xfrm>
        <a:graphic><a:graphicData uri="http://schemas.openxmlformats.org/drawingml/2006/table">
          <a:tbl>
            <a:tblGrid><a:gridCol w="3000000"/><a:gridCol w="3000000"/></a:tblGrid>
            <a:tr h="1000000">
              <a:tc><a:txBody><a:bodyPr/><a:lstStyle/><a:p><a:r><a:rPr sz="1400"/><a:t>항목</a:t></a:r></a:p></a:txBody><a:tcPr/></a:tc>
              <a:tc><a:txBody><a:bodyPr/><a:lstStyle/><a:p><a:r><a:rPr sz="1400"/><a:t>수치</a:t></a:r></a:p></a:txBody><a:tcPr/></a:tc>
            </a:tr>
          </a:tbl>
        </a:graphicData></a:graphic>
      </p:graphicFrame>
    </p:spTree>
  </p:cSld>
</p:sld>`);

  zip.file("ppt/slides/slide2.xml", `<?xml version="1.0" encoding="UTF-8" standalone="yes"?>
<p:sld xmlns:a="http://schemas.openxmlformats.org/drawingml/2006/main" xmlns:r="http://schemas.openxmlformats.org/officeDocument/2006/relationships" xmlns:p="http://schemas.openxmlformats.org/presentationml/2006/main">
  <p:cSld>
    <p:spTree>
      <p:nvGrpSpPr><p:cNvPr id="1" name=""/><p:cNvGrpSpPr/><p:nvPr/></p:nvGrpSpPr>
      <p:grpSpPr/>
      <p:sp>
        <p:nvSpPr><p:cNvPr id="2" name="Slide 2 Body"/><p:cNvSpPr/><p:nvPr/></p:nvSpPr>
        <p:spPr><a:xfrm><a:off x="500000" y="500000"/><a:ext cx="5000000" cy="1000000"/></a:xfrm><a:prstGeom prst="rect"><a:avLst/></a:prstGeom></p:spPr>
        <p:txBody><a:bodyPr/><a:lstStyle/><a:p><a:r><a:rPr sz="2000"/><a:t>두 번째 슬라이드</a:t></a:r></a:p></p:txBody>
      </p:sp>
    </p:spTree>
  </p:cSld>
</p:sld>`);

  const u8 = await zip.generateAsync({ type: "uint8array" });
  return u8.buffer.slice(u8.byteOffset, u8.byteOffset + u8.byteLength);
}

test("resolves DrawingML colors with schemeClr and modifiers", () => {
  const doc = parseMiniXml(`<a:schemeClr xmlns:a="http://schemas.openxmlformats.org/drawingml/2006/main" val="accent1"><a:alpha val="50000"/></a:schemeClr>`);
  const css = resolveColorElement(doc.documentElement, { accent1: "2563EB" });
  assert.equal(css, "rgba(37, 99, 235, 0.5)");
});

test("maps Korean NanumSquare font weight variants cleanly", () => {
  const eb = resolveCssFont("NanumSquare ExtraBold", false);
  assert.equal(eb.fontWeight, 800);
  assert.ok(eb.fontFamily.includes("NanumSquareOTFEB00"));
});

test("loads PPTX, edits text/table/transform/style/notes/slides, and round-trips losslessly", async () => {
  const bytes = await makeSamplePptxBytes();
  const deck = await PptxDeck.load(bytes, xmlCodec);
  assert.equal(deck.slideCount, 2);

  // Edit title text while preserving run formatting (32pt bold #112233)
  assert.equal(deck.updateShapeText(0, "0", "수정된 제목\n부제목"), true);
  let s0 = deck.getSlideData(0);
  assert.equal(txBodyPlainText(s0.elements[0].txBody), "수정된 제목\n부제목");
  assert.equal(s0.elements[0].txBody.paragraphs[0].runs[0].fontSizePt, 32);
  assert.equal(s0.elements[0].txBody.paragraphs[0].runs[0].bold, true);
  assert.equal(s0.elements[0].txBody.paragraphs[0].runs[0].color, "#112233");

  // Edit table cell
  assert.equal(deck.updateTableCellText(0, "1", 0, 1, "98.5%"), true);
  s0 = deck.getSlideData(0);
  assert.equal(txBodyPlainText(s0.elements[1].table.rows[0].cells[1].txBody), "98.5%");

  // Move & resize shape
  assert.equal(deck.updateElementTransform(0, "0", { x: 1000000, y: 600000, cx: 9000000, cy: 1200000 }), true);
  s0 = deck.getSlideData(0);
  assert.equal(s0.elements[0].xfrm.x, 1000000);
  assert.equal(s0.elements[0].xfrm.cx, 9000000);

  // Update shape style
  assert.equal(deck.updateElementStyle(0, "0", { fillColor: "#FEF3C7", fontSizePt: 28, italic: true }), true);
  s0 = deck.getSlideData(0);
  assert.equal(s0.elements[0].fill.color, "#fef3c7");
  assert.equal(s0.elements[0].txBody.paragraphs[0].runs[0].fontSizePt, 28);
  assert.equal(s0.elements[0].txBody.paragraphs[0].runs[0].italic, true);

  // Add shape, duplicate, and undo snapshot test
  const snapBeforeAdd = deck.captureXmlSnapshot();
  const addedPath = deck.addShape(0, { kind: "textbox", text: "추가 메모" });
  assert.equal(addedPath, "2");
  assert.equal(deck.getSlideData(0).elements.length, 3);
  deck.restoreXmlSnapshot(snapBeforeAdd);
  assert.equal(deck.getSlideData(0).elements.length, 2);

  // Speaker notes creation & update
  assert.equal(deck.updateNotesText(0, "발표자 핵심 포인트"), true);
  assert.equal(deck.getSlideData(0).notesText, "발표자 핵심 포인트");

  // Slide management: duplicate, reorder, hide
  const dupIdx = deck.duplicateSlide(1);
  assert.equal(dupIdx, 2);
  assert.equal(deck.slideCount, 3);
  assert.equal(deck.toggleHideSlide(2), true);
  assert.equal(deck.getSlideData(2).hidden, true);
  assert.equal(deck.reorderSlide(0, 1), true);

  // Search across slides and notes
  const hits = deck.search("발표자 핵심");
  assert.equal(hits.length, 1);
  assert.equal(hits[0].kind, "notes");
  assert.equal(hits[0].slideIndex, 1);

  // Round-trip export & reload
  const exported = await deck.exportBytes();
  const reloaded = await PptxDeck.load(exported, xmlCodec);
  assert.equal(reloaded.slideCount, 3);
  assert.equal(txBodyPlainText(reloaded.getSlideData(1).elements[0].txBody), "수정된 제목\n부제목");
  assert.equal(reloaded.getSlideData(1).notesText, "발표자 핵심 포인트");
  assert.equal(reloaded.getSlideData(2).hidden, true);
});

test("PPTX supports connectors, tables, image embedding, background, rotation, copy/paste across slides", async () => {
  const bytes = await makeSamplePptxBytes();
  const deck = await PptxDeck.load(bytes, xmlCodec);

  // Add arrow connector, table, and image
  const arrowPath = deck.addConnector(0, { tailEnd: "triangle", strokeColor: "#2563EB", strokeWidthPt: 2.5 });
  assert.ok(arrowPath);
  const tblPath = deck.addTable(0, { rows: 2, cols: 2 });
  assert.ok(tblPath);
  assert.equal(deck.addTableRow(0, tblPath), true);
  assert.equal(deck.addTableCol(0, tblPath), true);
  let s0 = deck.getSlideData(0);
  const addedTbl = s0.elements.find((e) => e.path === tblPath);
  assert.equal(addedTbl.table.rows.length, 3);
  assert.equal(addedTbl.table.rows[0].cells.length, 3);
  assert.equal(deck.deleteTableRow(0, tblPath), true);
  assert.equal(deck.deleteTableCol(0, tblPath), true);

  // Embed 1x1 PNG image
  const tinyPng = new Uint8Array([137, 80, 78, 71, 13, 10, 26, 10, 0, 0, 0, 13, 73, 72, 68, 82]);
  const picPath = deck.addImage(0, { bytes: tinyPng, mimeType: "image/png", widthPx: 200, heightPx: 100 });
  assert.ok(picPath);

  // Background color, font family, strike, bullet, valign, rotation, align center
  assert.equal(deck.setSlideBackground(0, "#F8FAFC"), true);
  assert.equal(
    deck.updateElementStyle(0, "0", {
      fontFamily: "NanumSquare ExtraBold",
      strike: true,
      bullet: true,
      valign: "ctr",
      rotation: 15,
      fillColor: "#FFFFFF",
      fillOpacity: 0.5,
      strokeColor: "#0F172A",
      strokeDash: "dash",
    }),
    true,
  );
  assert.equal(deck.alignElementOnSlide(0, "0", "centerH"), true);

  // Copy shape from slide 0 and paste onto slide 1
  const clip = deck.copyElement(0, "0");
  assert.ok(clip?.xml);
  const pastedPath = deck.pasteElement(1, clip);
  assert.ok(pastedPath);

  const exported = await deck.exportBytes();
  const reloaded = await PptxDeck.load(exported, xmlCodec);
  const rs0 = reloaded.getSlideData(0);
  assert.equal(rs0.background.color, "#f8fafc");
  assert.equal(rs0.elements[0].xfrm.rot, 15);
  assert.equal(rs0.elements[0].txBody.anchor, "ctr");
  assert.equal(rs0.elements[0].txBody.paragraphs[0].bullet, "•");
  assert.equal(rs0.elements[0].txBody.paragraphs[0].runs[0].strike, true);
  assert.equal(reloaded.getSlideData(1).elements.length, 2);
});

test("DOCX loads, resolves styles, edits paragraphs and tables, and round-trips losslessly", async () => {
  const zip = new ZipArchive();
  zip.file("word/styles.xml", `<?xml version="1.0" encoding="UTF-8" standalone="yes"?>
<w:styles xmlns:w="http://schemas.openxmlformats.org/wordprocessingml/2006/main">
  <w:style w:type="paragraph" w:styleId="1"><w:name w:val="heading 1"/><w:pPr><w:outlineLvl w:val="0"/></w:pPr><w:rPr><w:b/><w:sz w:val="32"/></w:rPr></w:style>
</w:styles>`);
  zip.file("word/document.xml", `<?xml version="1.0" encoding="UTF-8" standalone="yes"?>
<w:document xmlns:w="http://schemas.openxmlformats.org/wordprocessingml/2006/main">
  <w:body>
    <w:p><w:pPr><w:pStyle w:val="1"/></w:pPr><w:r><w:t>연구 개요</w:t></w:r></w:p>
    <w:p><w:r><w:t>초기 본문</w:t></w:r></w:p>
    <w:sectPr/>
  </w:body>
</w:document>`);
  const bytes = await zip.generateAsync({ type: "uint8array" });

  const doc = await DocxDocument.load(bytes, xmlCodec);
  assert.equal(doc.getBlocks().length, 2);
  assert.equal(doc.getOutline().length, 1);
  assert.equal(doc.getOutline()[0].text, "연구 개요");

  assert.equal(doc.updateParagraphText(1, "수정된 본문 내용"), true);
  assert.equal(doc.updateParagraphStyle(1, { bold: true, align: "center", fontSizePt: 14, color: "#2563EB" }), true);
  const newP = doc.insertParagraph(1, { text: "추가 문단", headingLevel: 1 });
  assert.equal(newP, 2);
  const tblIdx = doc.insertTable(2, { rows: 2, cols: 2 });
  assert.equal(tblIdx, 3);
  assert.equal(doc.updateTableCellText(tblIdx, 1, 0, "데이터 A"), true);
  assert.equal(doc.addTableRow(tblIdx), true);

  assert.equal(doc.search("데이터 A").length, 1);

  const exported = await doc.exportBytes();
  const reloaded = await DocxDocument.load(exported, xmlCodec);
  const blocks = reloaded.getBlocks();
  assert.equal(blocks.length, 4);
  assert.equal(blocks[1].plainText, "수정된 본문 내용");
  assert.equal(blocks[1].align, "center");
  assert.equal(blocks[3].kind, "table");
  assert.equal(blocks[3].rows.length, 3);
  assert.equal(blocks[3].rows[1].cells[0].plainText, "데이터 A");
});

test("XLSX loads, evaluates formulas, edits cells/rows/sheets, and round-trips losslessly", async () => {
  const zip = new ZipArchive();
  zip.file("[Content_Types].xml", `<?xml version="1.0" encoding="UTF-8" standalone="yes"?>
<Types xmlns="http://schemas.openxmlformats.org/package/2006/content-types">
  <Override PartName="/xl/workbook.xml" ContentType="application/vnd.openxmlformats-officedocument.spreadsheetml.sheet.main+xml"/>
  <Override PartName="/xl/worksheets/sheet1.xml" ContentType="application/vnd.openxmlformats-officedocument.spreadsheetml.worksheet+xml"/>
</Types>`);
  zip.file("xl/workbook.xml", `<?xml version="1.0" encoding="UTF-8" standalone="yes"?>
<workbook xmlns="http://schemas.openxmlformats.org/spreadsheetml/2006/main" xmlns:r="http://schemas.openxmlformats.org/officeDocument/2006/relationships">
  <sheets><sheet name="요약" sheetId="1" r:id="rId1"/></sheets>
</workbook>`);
  zip.file("xl/_rels/workbook.xml.rels", `<?xml version="1.0" encoding="UTF-8" standalone="yes"?>
<Relationships xmlns="http://schemas.openxmlformats.org/package/2006/relationships">
  <Relationship Id="rId1" Type="http://schemas.openxmlformats.org/officeDocument/2006/relationships/worksheet" Target="worksheets/sheet1.xml"/>
</Relationships>`);
  zip.file("xl/sharedStrings.xml", `<?xml version="1.0" encoding="UTF-8" standalone="yes"?>
<sst xmlns="http://schemas.openxmlformats.org/spreadsheetml/2006/main"><si><t>항목</t></si><si><t>점수</t></si></sst>`);
  zip.file("xl/worksheets/sheet1.xml", `<?xml version="1.0" encoding="UTF-8" standalone="yes"?>
<worksheet xmlns="http://schemas.openxmlformats.org/spreadsheetml/2006/main">
  <sheetData>
    <row r="1"><c r="A1" t="s"><v>0</v></c><c r="B1" t="s"><v>1</v></c></row>
    <row r="2"><c r="A2" t="inlineStr"><is><t>모델1</t></is></c><c r="B2"><v>80</v></c></row>
    <row r="3"><c r="A3" t="inlineStr"><is><t>모델2</t></is></c><c r="B3"><v>95</v></c></row>
  </sheetData>
</worksheet>`);
  const bytes = await zip.generateAsync({ type: "uint8array" });

  const wb = await XlsxWorkbook.load(bytes, xmlCodec);
  assert.equal(wb.sheetCount, 1);
  assert.equal(wb.getSheetData(0).cells.get("0,0").display, "항목");

  // Edit cells including SUM formula & text
  assert.equal(wb.setCellValue(0, 3, 0, "합계"), true);
  assert.equal(wb.setCellValue(0, 3, 1, "=SUM(B2:B3)"), true);
  assert.equal(wb.getSheetData(0).cells.get("3,1").display, "175");
  assert.equal(wb.getSheetData(0).cells.get("3,1").raw, "=SUM(B2:B3)");

  // Add and rename sheet
  const s2 = wb.addSheet("결과");
  assert.equal(s2, 1);
  assert.equal(wb.renameSheet(s2, "실험결과"), true);
  assert.equal(wb.setCellValue(s2, 0, 0, "완료"), true);
  assert.equal(wb.search("완료").length, 1);

  const exported = await wb.exportBytes();
  const reloaded = await XlsxWorkbook.load(exported, xmlCodec);
  assert.equal(reloaded.sheetCount, 2);
  assert.equal(reloaded.sheets[1].name, "실험결과");
  assert.equal(reloaded.getSheetData(0).cells.get("3,1").display, "175");
  assert.equal(reloaded.getSheetData(1).cells.get("0,0").display, "완료");
});

test("v0.3.0: PPTX multi-select move/align/delete, line spacing, table col/row resize, and cell alignment", async () => {
  const bytes = await makeSamplePptxBytes();
  const deck = await PptxDeck.load(bytes, xmlCodec);

  // Add a 2nd shape so we have multiple top-level shapes + table
  const p2 = deck.addShape(0, { kind: "rect", x: 3000000, y: 1200000, cx: 2000000, cy: 800000, text: "박스" });
  assert.equal(p2, "2");

  // Multi-select move
  assert.equal(deck.moveElements(0, ["0", "2"], 100000, 50000), true);
  let s0 = deck.getSlideData(0);
  assert.equal(s0.elements[0].xfrm.x, 1014400);
  assert.equal(s0.elements[2].xfrm.x, 3100000);

  // Multi-select align left
  assert.equal(deck.alignElements(0, ["0", "2"], "left"), true);
  s0 = deck.getSlideData(0);
  assert.equal(s0.elements[0].xfrm.x, s0.elements[2].xfrm.x);

  // Line spacing on shape
  assert.equal(deck.updateElementStyle(0, "0", { lineHeight: 1.5 }), true);

  // Table cell alignment, line spacing, fill, and col/row resizing on element "1"
  assert.equal(
    deck.updateTableCellStyle(0, "1", 0, 0, {
      align: "ctr",
      valign: "b",
      lineHeight: 1.4,
      fillColor: "#FEF08A",
    }),
    true,
  );
  assert.equal(deck.resizeTableCol(0, "1", 0, 500000), true);
  assert.equal(deck.setTableRowHeight(0, "1", 0, 1200000), true);

  // Multi-select duplicate & delete
  const dups = deck.duplicateElements(0, ["0", "2"]);
  assert.equal(dups.length, 2);
  assert.equal(deck.deleteElements(0, dups), true);

  const exported = await deck.exportBytes();
  const reloaded = await PptxDeck.load(exported, xmlCodec);
  const rs0 = reloaded.getSlideData(0);
  assert.equal(rs0.elements[0].txBody.paragraphs[0].lineHeight, 1.5);
  const tbl = rs0.elements[1].table;
  assert.equal(tbl.colWidthsEmu[0], 3500000);
  assert.equal(tbl.colWidthsEmu[1], 2500000);
  assert.equal(tbl.rows[0].heightEmu, 1200000);
  const c00 = tbl.rows[0].cells[0];
  assert.equal(c00.anchor, "b");
  assert.equal(c00.fill.color, "#fef08a");
  assert.equal(c00.txBody.paragraphs[0].align, "ctr");
  assert.equal(c00.txBody.paragraphs[0].lineHeight, 1.4);
});

test("v0.3.0: DOCX line spacing, cell alignment, table sizing & XLSX col/row resize and cell alignment", async () => {
  // DOCX check
  const dZip = new ZipArchive();
  dZip.file("word/document.xml", `<?xml version="1.0" encoding="UTF-8" standalone="yes"?>
<w:document xmlns:w="http://schemas.openxmlformats.org/wordprocessingml/2006/main">
  <w:body>
    <w:p><w:r><w:t>문단</w:t></w:r></w:p>
    <w:tbl><w:tblGrid><w:gridCol w:w="3000"/><w:gridCol w:w="3000"/></w:tblGrid>
      <w:tr><w:tc><w:p><w:r><w:t>셀</w:t></w:r></w:p></w:tc><w:tc><w:p><w:r><w:t>셀2</w:t></w:r></w:p></w:tc></w:tr>
    </w:tbl>
    <w:sectPr/>
  </w:body>
</w:document>`);
  const dDoc = await DocxDocument.load(await dZip.generateAsync({ type: "uint8array" }), xmlCodec);
  assert.equal(dDoc.updateParagraphStyle(0, { lineHeight: 1.5 }), true);
  assert.equal(dDoc.updateTableCellStyle(1, 0, 0, { align: "center", valign: "bottom", lineHeight: 1.3 }), true);
  assert.equal(dDoc.setTableColWidth(1, 0, 240), true);
  assert.equal(dDoc.setTableRowHeight(1, 0, 48), true);
  const dReload = await DocxDocument.load(await dDoc.exportBytes(), xmlCodec);
  const dBlocks = dReload.getBlocks();
  assert.equal(dBlocks[0].lineHeight, 1.5);
  assert.equal(dBlocks[1].colWidthsPx[0], 240);
  assert.equal(dBlocks[1].rows[0].heightPx, 48);
  assert.equal(dBlocks[1].rows[0].cells[0].align, "center");
  assert.equal(dBlocks[1].rows[0].cells[0].valign, "bottom");

  // XLSX check
  const xZip = new ZipArchive();
  xZip.file("xl/workbook.xml", `<?xml version="1.0" encoding="UTF-8" standalone="yes"?>
<workbook xmlns="http://schemas.openxmlformats.org/spreadsheetml/2006/main" xmlns:r="http://schemas.openxmlformats.org/officeDocument/2006/relationships">
  <sheets><sheet name="S1" sheetId="1" r:id="rId1"/></sheets>
</workbook>`);
  xZip.file("xl/_rels/workbook.xml.rels", `<?xml version="1.0" encoding="UTF-8" standalone="yes"?>
<Relationships xmlns="http://schemas.openxmlformats.org/package/2006/relationships">
  <Relationship Id="rId1" Type="http://schemas.openxmlformats.org/officeDocument/2006/relationships/worksheet" Target="worksheets/sheet1.xml"/>
</Relationships>`);
  xZip.file("xl/worksheets/sheet1.xml", `<?xml version="1.0" encoding="UTF-8" standalone="yes"?>
<worksheet xmlns="http://schemas.openxmlformats.org/spreadsheetml/2006/main">
  <sheetData><row r="1"><c r="A1" t="inlineStr"><is><t>Hello</t></is></c></row></sheetData>
</worksheet>`);
  const wb = await XlsxWorkbook.load(await xZip.generateAsync({ type: "uint8array" }), xmlCodec);
  assert.equal(wb.setColWidth(0, 0, 180), true);
  assert.equal(wb.setRowHeight(0, 0, 44), true);
  assert.equal(wb.setCellAlignment(0, 0, 0, { horizontal: "center", vertical: "bottom" }), true);
  const wbReload = await XlsxWorkbook.load(await wb.exportBytes(), xmlCodec);
  const sData = wbReload.getSheetData(0);
  assert.ok(sData.colWidthsPx.get(0) >= 175 && sData.colWidthsPx.get(0) <= 185);
  assert.ok(sData.rowHeightsPx.get(0) >= 42 && sData.rowHeightsPx.get(0) <= 46);
  assert.equal(sData.cells.get("0,0").style.align, "center");
  assert.equal(sData.cells.get("0,0").style.valign, "bottom");
});

test("WPS-style DOCX formatting, indentation and table column edits round-trip", async () => {
  const zip = new ZipArchive();
  zip.file("word/document.xml", `<?xml version="1.0" encoding="UTF-8" standalone="yes"?>
<w:document xmlns:w="http://schemas.openxmlformats.org/wordprocessingml/2006/main">
  <w:body>
    <w:p><w:r><w:t>正文段落</w:t></w:r></w:p>
    <w:tbl><w:tblGrid><w:gridCol w:w="3000"/><w:gridCol w:w="3000"/></w:tblGrid>
      <w:tr><w:tc><w:p><w:r><w:t>A1</w:t></w:r></w:p></w:tc><w:tc><w:p><w:r><w:t>B1</w:t></w:r></w:p></w:tc></w:tr>
      <w:tr><w:tc><w:p><w:r><w:t>A2</w:t></w:r></w:p></w:tc><w:tc><w:p><w:r><w:t>B2</w:t></w:r></w:p></w:tc></w:tr>
    </w:tbl>
    <w:sectPr/>
  </w:body>
</w:document>`);
  const doc = await DocxDocument.load(await zip.generateAsync({ type: "uint8array" }), xmlCodec);
  assert.equal(
    doc.updateParagraphStyle(0, {
      fontFamily: "Microsoft YaHei",
      strike: true,
      highlight: "#fef08a",
      indentLeftPx: 48,
    }),
    true,
  );
  assert.equal(doc.addTableCol(1, 0), true);
  assert.equal(doc.updateTableCellText(1, 0, 1, "新列"), true);
  assert.equal(doc.deleteTableCol(1, 1), true);

  const reloaded = await DocxDocument.load(await doc.exportBytes(), xmlCodec);
  const blocks = reloaded.getBlocks();
  assert.equal(blocks[0].fontFamily, undefined);
  const run = blocks[0].runs[0];
  assert.equal(run.fontFamily, "Microsoft YaHei");
  assert.equal(run.strike, true);
  assert.equal(run.highlight, "#fef08a");
  assert.equal(blocks[0].indentLeftPx, 48);
  assert.equal(blocks[1].colWidthsPx.length, 2);
  assert.equal(blocks[1].rows[0].cells.length, 2);
  assert.equal(blocks[1].rows[0].cells[0].plainText, "A1");
  assert.equal(blocks[1].rows[0].cells[1].plainText, "B1");
});

test("WPS-style Excel AutoSum picks contiguous numeric ranges above or to the left", () => {
  const cells = new Map([
    ["0,1", { raw: "Score", display: "Score" }],
    ["1,1", { raw: "80", display: "80" }],
    ["2,1", { raw: "95", display: "95" }],
    ["3,0", { raw: "10", display: "10" }],
    ["3,1", { raw: "20", display: "20" }],
    ["4,1", { raw: "=SUM(B2:B3)", display: "175" }],
    ["5,1", { raw: "note", display: "note" }],
    ["5,0", { raw: "10", display: "10" }],
  ]);
  const data = { cells };
  assert.equal(computeAutoSumFormula(data, 3, 1), "=SUM(B2:B3)");
  assert.equal(computeAutoSumFormula(data, 4, 1), "=SUM(B2:B4)");
  assert.equal(computeAutoSumFormula(data, 3, 2), "=SUM(A4:B4)");
  assert.equal(computeAutoSumFormula(data, 0, 1), null);
  assert.equal(computeAutoSumFormula(data, 6, 1), null);
  assert.equal(computeAutoSumFormula(null, 0, 0), null);
});

test("WPS-style XLSX column insert/delete shifts cells, widths and merges", async () => {
  const zip = new ZipArchive();
  zip.file("[Content_Types].xml", `<?xml version="1.0" encoding="UTF-8" standalone="yes"?>
<Types xmlns="http://schemas.openxmlformats.org/package/2006/content-types">
  <Override PartName="/xl/workbook.xml" ContentType="application/vnd.openxmlformats-officedocument.spreadsheetml.sheet.main+xml"/>
  <Override PartName="/xl/worksheets/sheet1.xml" ContentType="application/vnd.openxmlformats-officedocument.spreadsheetml.worksheet+xml"/>
</Types>`);
  zip.file("xl/workbook.xml", `<?xml version="1.0" encoding="UTF-8" standalone="yes"?>
<workbook xmlns="http://schemas.openxmlformats.org/spreadsheetml/2006/main" xmlns:r="http://schemas.openxmlformats.org/officeDocument/2006/relationships">
  <sheets><sheet name="S1" sheetId="1" r:id="rId1"/></sheets>
</workbook>`);
  zip.file("xl/_rels/workbook.xml.rels", `<?xml version="1.0" encoding="UTF-8" standalone="yes"?>
<Relationships xmlns="http://schemas.openxmlformats.org/package/2006/relationships">
  <Relationship Id="rId1" Type="http://schemas.openxmlformats.org/officeDocument/2006/relationships/worksheet" Target="worksheets/sheet1.xml"/>
</Relationships>`);
  zip.file("xl/worksheets/sheet1.xml", `<?xml version="1.0" encoding="UTF-8" standalone="yes"?>
<worksheet xmlns="http://schemas.openxmlformats.org/spreadsheetml/2006/main">
  <cols><col min="1" max="1" width="20" customWidth="1"/></cols>
  <sheetData>
    <row r="1"><c r="A1" t="inlineStr"><is><t>A</t></is></c><c r="B1" t="inlineStr"><is><t>B</t></is></c><c r="C1" t="inlineStr"><is><t>C</t></is></c></row>
  </sheetData>
  <mergeCells count="1"><mergeCell ref="A1:B1"/></mergeCells>
</worksheet>`);
  const wb = await XlsxWorkbook.load(await zip.generateAsync({ type: "uint8array" }), xmlCodec);
  assert.equal(wb.insertColumn(0, 0), true);
  let data = wb.getSheetData(0);
  assert.equal(data.cells.get("0,0"), undefined);
  assert.equal(data.cells.get("0,1").display, "A");
  assert.equal(data.cells.get("0,2").display, "B");
  assert.equal(data.cells.get("0,3").display, "C");
  assert.ok(data.colWidthsPx.get(1) >= 155 && data.colWidthsPx.get(1) <= 165);
  assert.deepEqual(data.merges[0], { r0: 0, c0: 1, r1: 0, c1: 2 });

  assert.equal(wb.deleteColumn(0, 0), true);
  data = wb.getSheetData(0);
  assert.equal(data.cells.get("0,0").display, "A");
  assert.equal(data.cells.get("0,1").display, "B");
  assert.equal(data.cells.get("0,2").display, "C");
  assert.ok(data.colWidthsPx.get(0) >= 155 && data.colWidthsPx.get(0) <= 165);
  assert.deepEqual(data.merges[0], { r0: 0, c0: 0, r1: 0, c1: 1 });

  assert.equal(wb.insertColumn(0, 1), true);
  data = wb.getSheetData(0);
  assert.equal(data.cells.get("0,1"), undefined);
  assert.equal(data.cells.get("0,2").display, "B");
  assert.equal(wb.deleteColumn(0, 1), true);
  data = wb.getSheetData(0);
  assert.equal(data.cells.get("0,1").display, "B");

  const reloaded = await XlsxWorkbook.load(await wb.exportBytes(), xmlCodec);
  const rd = reloaded.getSheetData(0);
  assert.equal(rd.cells.get("0,0").display, "A");
  assert.equal(rd.cells.get("0,1").display, "B");
  assert.equal(rd.cells.get("0,2").display, "C");
  assert.deepEqual(rd.merges[0], { r0: 0, c0: 0, r1: 0, c1: 1 });
});

test("Markdown renderer escapes HTML, blocks javascript URLs and renders common blocks", () => {
  const html = renderMarkdown(
    [
      "# 标题",
      "",
      "**粗体** *斜体* ~~删除~~ `code`",
      "",
      "- 项目一",
      "- [x] 已完成",
      "",
      "> 引用",
      "",
      "```js",
      "const a = 1 < 2;",
      "```",
      "",
      "<script>alert(1)</script>",
      "",
      "[bad](javascript:alert(1)) [ok](https://example.com)",
    ].join("\n"),
  );
  assert.ok(html.includes("<h1>标题</h1>"));
  assert.ok(html.includes("<strong>粗体</strong>"));
  assert.ok(html.includes("<em>斜体</em>"));
  assert.ok(html.includes("<del>删除</del>"));
  assert.ok(html.includes("<code>code</code>"));
  assert.ok(html.includes("<li>项目一</li>"));
  assert.ok(html.includes('data-md-task="5" disabled checked'));
  assert.ok(html.includes("<blockquote>引用</blockquote>"));
  assert.ok(html.includes("<pre><code>const a = 1 &lt; 2;</code></pre>"));
  assert.ok(!html.includes("<script>"));
  assert.ok(html.includes("&lt;script&gt;"));
  assert.ok(!html.includes('href="javascript:'));
  assert.ok(html.includes('href="https://example.com"'));
});

test("Markdown renders GFM tables with alignment and escaped cells", () => {
  const html = renderMarkdown(
    ["| 名称 | 数量 |", "| :--- | ---: |", "| **A** | <b>3</b> |"].join("\n"),
  );
  assert.ok(html.includes('<table><thead><tr>'));
  assert.ok(html.includes('<th class="md-align-left">名称</th>'));
  assert.ok(html.includes('<th class="md-align-right">数量</th>'));
  assert.ok(html.includes('<td class="md-align-left"><strong>A</strong></td>'));
  assert.ok(html.includes('<td class="md-align-right">&lt;b&gt;3&lt;/b&gt;</td>'));
});

test("Markdown interactive task checkboxes carry source line indices only when editable", () => {
  const staticHtml = renderMarkdown("- [ ] pending");
  assert.ok(staticHtml.includes("disabled"));
  assert.ok(staticHtml.includes('data-md-task="0"'));
  const liveHtml = renderMarkdown("- [x] done\n- [ ] todo", { interactive: true });
  assert.ok(!liveHtml.includes(" disabled"));
  assert.ok(liveHtml.includes('data-md-task="0" checked'));
  assert.ok(liveHtml.includes('data-md-task="1"'));
});

test("XMind parser reads content.json sheets and attached children", async () => {
  const zip = new ZipArchive();
  zip.file(
    "content.json",
    JSON.stringify([
      {
        title: "导图",
        rootTopic: {
          id: "root",
          title: "中心主题",
          notes: { plain: { content: "备注内容" } },
          children: {
            attached: [
              {
                id: "a",
                title: "分支一",
                children: { attached: [{ id: "a1", title: "子主题" }] },
              },
              { id: "b", title: "分支二" },
            ],
          },
        },
      },
    ]),
  );
  const sheets = await parseXmind(await zip.generateAsync({ type: "uint8array" }));
  assert.equal(sheets.length, 1);
  assert.equal(sheets[0].title, "导图");
  assert.equal(sheets[0].root.title, "中心主题");
  assert.equal(sheets[0].root.notes, "备注内容");
  assert.deepEqual(
    sheets[0].root.children.map((n) => n.title),
    ["分支一", "分支二"],
  );
  assert.equal(sheets[0].root.children[0].children[0].title, "子主题");
});

test("XLSX cell formatting applies to one cell, preserves raw/formula, resets fill, and round-trips", async () => {
  const zip = new ZipArchive();
  zip.file("[Content_Types].xml", `<?xml version="1.0" encoding="UTF-8" standalone="yes"?>
<Types xmlns="http://schemas.openxmlformats.org/package/2006/content-types">
  <Override PartName="/xl/workbook.xml" ContentType="application/vnd.openxmlformats-officedocument.spreadsheetml.sheet.main+xml"/>
  <Override PartName="/xl/worksheets/sheet1.xml" ContentType="application/vnd.openxmlformats-officedocument.spreadsheetml.worksheet+xml"/>
</Types>`);
  zip.file("xl/workbook.xml", `<?xml version="1.0" encoding="UTF-8" standalone="yes"?>
<workbook xmlns="http://schemas.openxmlformats.org/spreadsheetml/2006/main" xmlns:r="http://schemas.openxmlformats.org/officeDocument/2006/relationships">
  <sheets><sheet name="Format" sheetId="1" r:id="rId1"/></sheets>
</workbook>`);
  zip.file("xl/_rels/workbook.xml.rels", `<?xml version="1.0" encoding="UTF-8" standalone="yes"?>
<Relationships xmlns="http://schemas.openxmlformats.org/package/2006/relationships">
  <Relationship Id="rId1" Type="http://schemas.openxmlformats.org/officeDocument/2006/relationships/worksheet" Target="worksheets/sheet1.xml"/>
</Relationships>`);
  zip.file("xl/styles.xml", `<?xml version="1.0" encoding="UTF-8" standalone="yes"?>
<styleSheet xmlns="http://schemas.openxmlformats.org/spreadsheetml/2006/main">
  <fonts count="1"><font><sz val="11"/><color rgb="FF000000"/><name val="Calibri"/></font></fonts>
  <fills count="2"><fill><patternFill patternType="none"/></fill><fill><patternFill patternType="gray125"/></fill></fills>
  <borders count="1"><border><left/><right/><top/><bottom/><diagonal/></border></borders>
  <cellXfs count="1"><xf numFmtId="0" fontId="0" fillId="0" borderId="0" applyAlignment="1"><alignment horizontal="center" vertical="bottom"/></xf></cellXfs>
</styleSheet>`);
  zip.file("xl/worksheets/sheet1.xml", `<?xml version="1.0" encoding="UTF-8" standalone="yes"?>
<worksheet xmlns="http://schemas.openxmlformats.org/spreadsheetml/2006/main">
  <sheetData>
    <row r="1"><c r="A1" t="inlineStr"><is><t>Alpha</t></is></c><c r="B1" s="0" t="inlineStr"><is><t>Sibling</t></is></c></row>
    <row r="2"><c r="A2"><f>SUM(B2:B3)</f><v>30</v></c><c r="B2"><v>10</v></c></row>
    <row r="3"><c r="B3"><v>20</v></c></row>
  </sheetData>
</worksheet>`);

  const wb = await XlsxWorkbook.load(await zip.generateAsync({ type: "uint8array" }), xmlCodec);
  assert.equal(
    wb.setCellStyle(0, 0, 0, {
      bold: true,
      italic: true,
      underline: true,
      fontSizePt: 18,
      fontColor: "#ff0000",
      fillColor: "#00ff00",
    }),
    true,
  );
  assert.equal(wb.setCellStyle(0, 1, 0, { bold: true, fillColor: "#ffff00" }), true);

  let data = wb.getSheetData(0);
  let a1 = data.cells.get("0,0");
  assert.equal(a1.raw, "Alpha");
  assert.equal(a1.display, "Alpha");
  assert.equal(a1.style.font.bold, true);
  assert.equal(a1.style.font.italic, true);
  assert.equal(a1.style.font.underline, true);
  assert.equal(a1.style.font.sizePt, 18);
  assert.equal(a1.style.font.color, "#FF0000");
  assert.equal(a1.style.fill, "#00FF00");
  assert.equal(a1.style.align, "center");
  assert.equal(a1.style.valign, "bottom");

  const b1 = data.cells.get("0,1");
  assert.equal(b1.style.font.bold, false);
  assert.equal(b1.style.font.italic, false);
  assert.equal(b1.style.font.underline, false);
  assert.equal(b1.style.font.sizePt, 11);
  assert.equal(b1.style.font.color, "#000000");
  assert.equal(b1.style.fill, null);

  const a2 = data.cells.get("1,0");
  assert.equal(a2.raw, "=SUM(B2:B3)");
  assert.equal(a2.display, "30");
  assert.equal(a2.style.font.bold, true);
  assert.equal(a2.style.font.italic, false);
  assert.equal(a2.style.fill, "#FFFF00");

  // Resetting fill keeps other cell style attributes and sibling formatting intact.
  assert.equal(wb.setCellStyle(0, 0, 0, { fillColor: "" }), true);
  data = wb.getSheetData(0);
  a1 = data.cells.get("0,0");
  assert.equal(a1.style.fill, null);
  assert.equal(a1.style.font.bold, true);
  assert.equal(a1.style.font.sizePt, 18);
  assert.equal(a1.style.font.color, "#FF0000");
  assert.equal(data.cells.get("1,0").style.fill, "#FFFF00");
  assert.equal(data.cells.get("0,1").style.font.bold, false);

  const reloaded = await XlsxWorkbook.load(await wb.exportBytes(), xmlCodec);
  const rData = reloaded.getSheetData(0);
  const rA1 = rData.cells.get("0,0");
  assert.equal(rA1.raw, "Alpha");
  assert.equal(rA1.style.font.bold, true);
  assert.equal(rA1.style.font.italic, true);
  assert.equal(rA1.style.font.underline, true);
  assert.equal(rA1.style.font.sizePt, 18);
  assert.equal(rA1.style.font.color, "#FF0000");
  assert.equal(rA1.style.fill, null);
  assert.equal(rA1.style.align, "center");
  assert.equal(rA1.style.valign, "bottom");

  const rA2 = rData.cells.get("1,0");
  assert.equal(rA2.raw, "=SUM(B2:B3)");
  assert.equal(rA2.display, "30");
  assert.equal(rA2.style.font.bold, true);
  assert.equal(rA2.style.font.italic, false);
  assert.equal(rA2.style.fill, "#FFFF00");

  const rB1 = rData.cells.get("0,1");
  assert.equal(rB1.style.font.bold, false);
  assert.equal(rB1.style.font.underline, false);
  assert.equal(rB1.style.font.color, "#000000");
  assert.equal(rB1.style.fill, null);
});

test("XLSX setCellStyle creates styles.xml when missing, clamps font size, and resets fill by id", async () => {
  const zip = new ZipArchive();
  zip.file("xl/workbook.xml", `<?xml version="1.0" encoding="UTF-8" standalone="yes"?>
<workbook xmlns="http://schemas.openxmlformats.org/spreadsheetml/2006/main" xmlns:r="http://schemas.openxmlformats.org/officeDocument/2006/relationships">
  <sheets><sheet name="S1" sheetId="1" r:id="rId1"/></sheets>
</workbook>`);
  zip.file("xl/_rels/workbook.xml.rels", `<?xml version="1.0" encoding="UTF-8" standalone="yes"?>
<Relationships xmlns="http://schemas.openxmlformats.org/package/2006/relationships">
  <Relationship Id="rId1" Type="http://schemas.openxmlformats.org/officeDocument/2006/relationships/worksheet" Target="worksheets/sheet1.xml"/>
</Relationships>`);
  zip.file("xl/worksheets/sheet1.xml", `<?xml version="1.0" encoding="UTF-8" standalone="yes"?>
<worksheet xmlns="http://schemas.openxmlformats.org/spreadsheetml/2006/main">
  <sheetData><row r="1"><c r="A1" t="inlineStr"><is><t>X</t></is></c></row></sheetData>
</worksheet>`);
  const wb = await XlsxWorkbook.load(await zip.generateAsync({ type: "uint8array" }), xmlCodec);

  assert.equal(wb.setCellStyle(0, 0, 0, { bold: true, fontSizePt: 200, fillColor: "#112233" }), true);
  let cell = wb.getSheetData(0).cells.get("0,0");
  assert.equal(cell.style.font.bold, true);
  assert.equal(cell.style.font.sizePt, 96);
  assert.equal(cell.style.fill, "#112233");

  assert.equal(wb.setCellStyle(0, 0, 0, { fontSizePt: 1 }), true);
  cell = wb.getSheetData(0).cells.get("0,0");
  assert.equal(cell.style.font.sizePt, 6);
  assert.equal(cell.style.font.bold, true);
  assert.equal(cell.style.fill, "#112233");

  const reloaded = await XlsxWorkbook.load(await wb.exportBytes(), xmlCodec);
  const rCell = reloaded.getSheetData(0).cells.get("0,0");
  assert.equal(rCell.display, "X");
  assert.equal(rCell.style.font.bold, true);
  assert.equal(rCell.style.font.sizePt, 6);
  assert.equal(rCell.style.fill, "#112233");

  assert.equal(reloaded.setCellStyle(0, 0, 0, { fillColor: null }), true);
  const resetCell = reloaded.getSheetData(0).cells.get("0,0");
  assert.equal(resetCell.style.fill, null);
  assert.equal(resetCell.style.font.bold, true);
  assert.equal(resetCell.display, "X");
});

test("literal replace is case-insensitive, first/all aware and treats replacement text literally", () => {
  assert.deepEqual(replaceLiteral("Alpha alpha ALPHA", "alpha", "$&"), {
    text: "$& $& $&",
    count: 3,
  });
  assert.deepEqual(replaceLiteral("foo Foo foo", "foo", "bar", { all: false }), {
    text: "bar Foo foo",
    count: 1,
  });
  assert.deepEqual(replaceLiteral("abc", "", "x"), { text: "abc", count: 0 });
  assert.deepEqual(replaceLiteral("иван Иван", "ИВАН", "Даня"), {
    text: "Даня Даня",
    count: 2,
  });
});

test("clipboard TSV codec preserves tabs, quotes, newlines and external CRLF paste", () => {
  const matrix = [
    ["A", "B\tC", 'D"E'],
    ["line1\nline2", "", "last"],
  ];
  const text = encodeClipboardTable(matrix);
  assert.ok(text.includes('"B\tC"'));
  assert.ok(text.includes('"D""E"'));
  assert.deepEqual(parseClipboardTable(text), matrix);
  assert.deepEqual(parseClipboardTable("1\t2\r\n3\t4\r\n"), [
    ["1", "2"],
    ["3", "4"],
  ]);
  assert.deepEqual(parseClipboardTable("single"), [["single"]]);
});

test("Office models replace text in paragraphs, tables, shapes, notes and cells", async () => {
  // DOCX: cross-run paragraph + table cell, first-only then all.
  const docZip = new ZipArchive();
  docZip.file("word/document.xml", `<?xml version="1.0" encoding="UTF-8" standalone="yes"?>
<w:document xmlns:w="http://schemas.openxmlformats.org/wordprocessingml/2006/main"><w:body>
  <w:p><w:r><w:t>Alpha </w:t></w:r><w:r><w:t>alpha</w:t></w:r></w:p>
  <w:tbl><w:tr><w:tc><w:p><w:r><w:t>Table alpha text</w:t></w:r></w:p></w:tc></w:tr></w:tbl>
  <w:sectPr/>
</w:body></w:document>`);
  const doc = await DocxDocument.load(await docZip.generateAsync({ type: "uint8array" }), xmlCodec);
  assert.equal(doc.search("alpha").length, 2);
  const docHits = doc.search("alpha");
  assert.equal(doc.replaceMatch(docHits.find((m) => m.kind === "paragraph"), "alpha", "B", false), 1);
  assert.equal(doc.getBlocks()[0].plainText, "B alpha");
  const tableHit = doc.search("alpha").find((m) => m.kind === "table");
  assert.equal(doc.replaceMatch(tableHit, "alpha", "B", true), 1);
  assert.equal(doc.getBlocks()[1].rows[0].cells[0].plainText, "Table B text");
  assert.equal(doc.replaceAll("alpha", "Z"), 1);
  assert.equal(doc.getBlocks()[0].plainText, "B Z");
  const docReloaded = await DocxDocument.load(await doc.exportBytes(), xmlCodec);
  assert.equal(docReloaded.getBlocks()[0].plainText, "B Z");

  // PPTX: shape, table cell and speaker notes.
  const deck = await PptxDeck.load(await makeSamplePptxBytes(), xmlCodec);
  const shapeHit = deck.search("초기").find((m) => m.kind === "shape");
  assert.equal(deck.replaceMatch(shapeHit, "초기", "새", false), 1);
  assert.equal(txBodyPlainText(deck.getSlideData(0).elements[0].txBody), "새 제목");
  const tableHitPptx = deck.search("항목").find((m) => m.kind === "table");
  assert.equal(deck.replaceMatch(tableHitPptx, "항목", "항목2", true), 1);
  assert.equal(txBodyPlainText(deck.getSlideData(0).elements[1].table.rows[0].cells[0].txBody), "항목2");
  deck.updateNotesText(0, "Note alpha ALPHA");
  const notesHit = deck.search("alpha").find((m) => m.kind === "notes");
  assert.equal(deck.replaceMatch(notesHit, "alpha", "beta", false), 1);
  assert.equal(deck.getSlideData(0).notesText, "Note beta ALPHA");
  assert.equal(deck.replaceAll("ALPHA", "gamma"), 1);
  assert.equal(deck.getSlideData(0).notesText, "Note beta gamma");

  // XLSX: case-insensitive cell replace, first-only and all.
  const sheetZip = new ZipArchive();
  sheetZip.file("xl/workbook.xml", `<?xml version="1.0" encoding="UTF-8" standalone="yes"?>
<workbook xmlns="http://schemas.openxmlformats.org/spreadsheetml/2006/main" xmlns:r="http://schemas.openxmlformats.org/officeDocument/2006/relationships">
  <sheets><sheet name="Sheet1" sheetId="1" r:id="rId1"/></sheets>
</workbook>`);
  sheetZip.file("xl/_rels/workbook.xml.rels", `<?xml version="1.0" encoding="UTF-8" standalone="yes"?>
<Relationships xmlns="http://schemas.openxmlformats.org/package/2006/relationships">
  <Relationship Id="rId1" Type="http://schemas.openxmlformats.org/officeDocument/2006/relationships/worksheet" Target="worksheets/sheet1.xml"/>
</Relationships>`);
  sheetZip.file("xl/worksheets/sheet1.xml", `<?xml version="1.0" encoding="UTF-8" standalone="yes"?>
<worksheet xmlns="http://schemas.openxmlformats.org/spreadsheetml/2006/main"><sheetData>
  <row r="1">
    <c r="A1" t="inlineStr"><is><t>Alpha alpha</t></is></c>
    <c r="B1" t="inlineStr"><is><t>Alpha</t></is></c>
  </row>
</sheetData></worksheet>`);
  const wb = await XlsxWorkbook.load(await sheetZip.generateAsync({ type: "uint8array" }), xmlCodec);
  assert.equal(wb.search("alpha").length, 2);
  const cellHit = wb.search("alpha").find((m) => m.ref === "A1");
  assert.equal(wb.replaceMatch(cellHit, "alpha", "X", false), 1);
  assert.equal(wb.getSheetData(0).cells.get("0,0").raw, "X alpha");
  assert.equal(wb.replaceAll("alpha", "Y"), 2);
  assert.equal(wb.getSheetData(0).cells.get("0,0").raw, "X Y");
  assert.equal(wb.getSheetData(0).cells.get("0,1").raw, "Y");
});

test("Excel freeze panes, sort, auto filter and formula reference sync round-trip", async () => {
  const zip = new ZipArchive();
  zip.file("xl/workbook.xml", `<?xml version="1.0" encoding="UTF-8" standalone="yes"?>
<workbook xmlns="http://schemas.openxmlformats.org/spreadsheetml/2006/main" xmlns:r="http://schemas.openxmlformats.org/officeDocument/2006/relationships">
  <sheets><sheet name="Data" sheetId="1" r:id="rId1"/></sheets>
</workbook>`);
  zip.file("xl/_rels/workbook.xml.rels", `<?xml version="1.0" encoding="UTF-8" standalone="yes"?>
<Relationships xmlns="http://schemas.openxmlformats.org/package/2006/relationships">
  <Relationship Id="rId1" Type="http://schemas.openxmlformats.org/officeDocument/2006/relationships/worksheet" Target="worksheets/sheet1.xml"/>
</Relationships>`);
  zip.file("xl/worksheets/sheet1.xml", `<?xml version="1.0" encoding="UTF-8" standalone="yes"?>
<worksheet xmlns="http://schemas.openxmlformats.org/spreadsheetml/2006/main">
  <sheetData>
    <row r="1"><c r="A1" t="inlineStr"><is><t>Name</t></is></c><c r="B1" t="inlineStr"><is><t>Score</t></is></c></row>
    <row r="2"><c r="A2" t="inlineStr"><is><t>Alice</t></is></c><c r="B2"><v>80</v></c></row>
    <row r="3"><c r="A3" t="inlineStr"><is><t>Bob</t></is></c><c r="B3"><v>100</v></c></row>
    <row r="4"><c r="A4" t="inlineStr"><is><t>Cara</t></is></c><c r="B4"><v>50</v></c></row>
    <row r="5"><c r="A5" t="inlineStr"><is><t>Total</t></is></c><c r="B5"><f>SUM(B2:B4)</f><v>230</v></c></row>
  </sheetData>
</worksheet>`);
  const bytes = await zip.generateAsync({ type: "uint8array" });

  const wb = await XlsxWorkbook.load(bytes, xmlCodec);
  assert.equal(wb.setFreeze(0, 1, 1), true);
  assert.equal(wb.sortRows(0, { row0: 1, row1: 3, keyCol: 1, direction: "asc" }), true);
  let data = wb.getSheetData(0);
  assert.equal(data.freezeRows, 1);
  assert.equal(data.freezeCols, 1);
  assert.equal(data.cells.get("1,0").display, "Cara");
  assert.equal(data.cells.get("2,0").display, "Alice");
  assert.equal(data.cells.get("3,0").display, "Bob");
  assert.equal(data.cells.get("4,1").formula, "SUM(B2:B4)");

  assert.equal(wb.setAutoFilter(0, { r0: 0, c0: 0, r1: 4, c1: 2 }), true);
  assert.equal(wb.setAutoFilterCriteria(0, 1, ["100"]), true);
  data = wb.getSheetData(0);
  assert.ok(data.rowHidden.has(1));
  assert.ok(data.rowHidden.has(2));
  assert.ok(!data.rowHidden.has(3));
  assert.ok(data.rowHidden.has(4));
  assert.equal(data.autoFilter.filters.get(1).has("100"), true);

  const reloaded = await XlsxWorkbook.load(await wb.exportBytes(), xmlCodec);
  let rd = reloaded.getSheetData(0);
  assert.equal(rd.freezeRows, 1);
  assert.equal(rd.freezeCols, 1);
  assert.equal(rd.cells.get("3,0").display, "Bob");
  assert.equal(rd.autoFilter.filters.get(1).has("100"), true);
  assert.ok(rd.rowHidden.has(1));
  assert.equal(reloaded.setAutoFilterCriteria(0, 1, null), true);
  rd = reloaded.getSheetData(0);
  assert.equal(rd.rowHidden.size, 0);
  assert.equal(reloaded.removeAutoFilter(0), true);
  assert.equal(reloaded.getSheetData(0).autoFilter, null);

  const wb2 = await XlsxWorkbook.load(bytes, xmlCodec);
  assert.equal(wb2.insertRow(0, 2), true);
  let d2 = wb2.getSheetData(0);
  assert.equal(d2.cells.get("5,1").formula, "SUM(B2:B5)");
  assert.equal(d2.cells.get("5,1").display, "230");
  assert.equal(wb2.deleteRow(0, 2), true);
  d2 = wb2.getSheetData(0);
  assert.equal(d2.cells.get("4,1").formula, "SUM(B2:B4)");
  assert.equal(d2.cells.get("4,1").display, "230");
  assert.equal(wb2.deleteRow(0, 1), true);
  d2 = wb2.getSheetData(0);
  assert.equal(d2.cells.get("3,1").formula, "SUM(B2:B3)");
  assert.equal(d2.cells.get("3,1").display, "150");

  const wb3 = await XlsxWorkbook.load(bytes, xmlCodec);
  assert.equal(wb3.insertColumn(0, 1), true);
  let d3 = wb3.getSheetData(0);
  assert.equal(d3.cells.get("4,2").formula, "SUM(C2:C4)");
  assert.equal(d3.cells.get("4,2").display, "230");
  assert.equal(wb3.deleteColumn(0, 1), true);
  d3 = wb3.getSheetData(0);
  assert.equal(d3.cells.get("4,1").formula, "SUM(B2:B4)");
});

test("formula references preserve strings, absolute markers and cross-sheet targets", () => {
  const opts = { formulaSheetName: "Sheet1", targetSheetName: "Sheet1" };
  assert.equal(
    transformFormulaReferences('SUM(A1:A3)+$B$2+IF(C2>0,"A2",A2)', {
      ...opts,
      operation: "insert-row",
      index: 1,
    }),
    'SUM(A1:A4)+$B$3+IF(C3>0,"A2",A3)',
  );
  assert.equal(
    transformFormulaReferences("SUM(A1:A3)+B2", { ...opts, operation: "delete-row", index: 1 }),
    "SUM(A1:A2)+#REF!",
  );
  assert.equal(
    transformFormulaReferences("Other!B2+'My Sheet'!B3", {
      formulaSheetName: "Sheet1",
      targetSheetName: "Other",
      operation: "insert-col",
      index: 1,
    }),
    "Other!C2+'My Sheet'!B3",
  );
  assert.equal(
    transformFormulaReferences("'My Sheet'!A2", {
      formulaSheetName: "Other",
      targetSheetName: "My Sheet",
      operation: "delete-row",
      index: 1,
    }),
    "#REF!",
  );
});

test("Excel current region and header detection helpers", () => {
  const cells = new Map([
    ["0,0", { raw: "Name", display: "Name" }],
    ["0,1", { raw: "Score", display: "Score" }],
    ["1,0", { raw: "Alice", display: "Alice" }],
    ["1,1", { raw: "80", display: "80" }],
    ["2,0", { raw: "Bob", display: "Bob" }],
    ["2,1", { raw: "100", display: "100" }],
  ]);
  const data = { cells, rowCount: 20, colCount: 10 };
  const region = computeCurrentRegion(data, 1, 1);
  assert.deepEqual(region, { r0: 0, c0: 0, r1: 2, c1: 1 });
  assert.equal(detectHeaderRow(data, region), true);
  assert.equal(detectHeaderRow(data, { r0: 1, c0: 0, r1: 2, c1: 1 }), false);
});

test("Word page setup, image insertion, and table merge/split round-trip", async () => {
  const zip = new ZipArchive();
  zip.file("[Content_Types].xml", `<?xml version="1.0" encoding="UTF-8" standalone="yes"?>
<Types xmlns="http://schemas.openxmlformats.org/package/2006/content-types">
  <Default Extension="rels" ContentType="application/vnd.openxmlformats-package.relationships+xml"/>
  <Default Extension="xml" ContentType="application/xml"/>
  <Override PartName="/word/document.xml" ContentType="application/vnd.openxmlformats-officedocument.wordprocessingml.document.main+xml"/>
</Types>`);
  zip.file("word/document.xml", `<?xml version="1.0" encoding="UTF-8" standalone="yes"?>
<w:document xmlns:w="http://schemas.openxmlformats.org/wordprocessingml/2006/main">
  <w:body>
    <w:p><w:r><w:t>Before</w:t></w:r></w:p>
    <w:tbl>
      <w:tblGrid><w:gridCol w:w="3000"/><w:gridCol w:w="3000"/><w:gridCol w:w="3000"/></w:tblGrid>
      <w:tr>
        <w:tc><w:p><w:r><w:t>A1</w:t></w:r></w:p></w:tc>
        <w:tc><w:p><w:r><w:t>B1</w:t></w:r></w:p></w:tc>
        <w:tc><w:p><w:r><w:t>C1</w:t></w:r></w:p></w:tc>
      </w:tr>
      <w:tr>
        <w:tc><w:p><w:r><w:t>A2</w:t></w:r></w:p></w:tc>
        <w:tc><w:p><w:r><w:t>B2</w:t></w:r></w:p></w:tc>
        <w:tc><w:p><w:r><w:t>C2</w:t></w:r></w:p></w:tc>
      </w:tr>
      <w:tr>
        <w:tc><w:p><w:r><w:t>A3</w:t></w:r></w:p></w:tc>
        <w:tc><w:p><w:r><w:t>B3</w:t></w:r></w:p></w:tc>
        <w:tc><w:p><w:r><w:t>C3</w:t></w:r></w:p></w:tc>
      </w:tr>
    </w:tbl>
    <w:sectPr>
      <w:pgSz w:w="11906" w:h="16838"/>
      <w:pgMar w:top="1440" w:right="1440" w:bottom="1440" w:left="1440" w:header="720" w:footer="720" w:gutter="0"/>
    </w:sectPr>
  </w:body>
</w:document>`);
  const bytes = await zip.generateAsync({ type: "uint8array" });
  const doc = await DocxDocument.load(bytes, xmlCodec);

  let page = doc.getPageSetup();
  assert.equal(page.paper, "A4");
  assert.equal(page.orientation, "portrait");
  assert.equal(page.marginTopPx, 96);
  assert.equal(
    doc.updatePageSetup({
      paper: "Letter",
      orientation: "landscape",
      marginTopPx: 48,
      marginRightPx: 72,
      marginBottomPx: 60,
      marginLeftPx: 84,
    }),
    true,
  );
  page = doc.getPageSetup();
  assert.equal(page.paper, "Letter");
  assert.equal(page.orientation, "landscape");
  assert.equal(page.widthPx, 1056);
  assert.equal(page.heightPx, 816);
  assert.deepEqual(
    [page.marginTopPx, page.marginRightPx, page.marginBottomPx, page.marginLeftPx],
    [48, 72, 60, 84],
  );

  assert.equal(doc.mergeTableCellDown(1, 0, 1), true);
  let table = doc.getBlocks()[1];
  assert.equal(table.rows[0].cells[1].rowSpan, 2);
  assert.equal(table.rows[0].cells[1].vMergeRestart, true);
  assert.equal(table.rows[1].cells[1].vMergeContinue, true);
  assert.ok(table.rows[0].cells[1].plainText.includes("B1"));
  assert.ok(table.rows[0].cells[1].plainText.includes("B2"));
  assert.equal(doc.mergeTableCellDown(1, 0, 1), true);
  table = doc.getBlocks()[1];
  assert.equal(table.rows[0].cells[1].rowSpan, 3);
  assert.ok(table.rows[0].cells[1].plainText.includes("B3"));
  assert.equal(table.rows[2].cells[1].vMergeContinue, true);
  assert.equal(doc.splitTableCell(1, 0, 1), true);
  table = doc.getBlocks()[1];
  assert.equal(table.rows[0].cells[1].rowSpan, 1);
  assert.equal(table.rows[1].cells[1].vMergeContinue, false);
  assert.equal(table.rows[2].cells[1].vMergeContinue, false);

  assert.equal(doc.mergeTableCellRight(1, 0, 0), true);
  table = doc.getBlocks()[1];
  assert.equal(table.rows[0].cells.length, 2);
  assert.equal(table.rows[0].cells[0].gridSpan, 2);
  assert.ok(table.rows[0].cells[0].plainText.includes("A1"));
  assert.ok(table.rows[0].cells[0].plainText.includes("B1"));
  assert.equal(doc.splitTableCell(1, 0, 0), true);
  table = doc.getBlocks()[1];
  assert.equal(table.rows[0].cells.length, 3);
  assert.equal(table.rows[0].cells[0].gridSpan, 1);
  assert.equal(table.rows[0].cells[2].plainText, "C1");

  assert.equal(doc.mergeTableCellRight(1, 0, 0), true);
  assert.equal(doc.mergeTableCellDown(1, 0, 0), true);
  table = doc.getBlocks()[1];
  assert.equal(table.rows[0].cells[0].gridSpan, 2);
  assert.equal(table.rows[0].cells[0].rowSpan, 2);
  assert.equal(table.rows[1].cells.length, 2);
  assert.equal(table.rows[1].cells[0].vMergeContinue, true);
  assert.equal(table.rows[0].cells[0].plainText.includes("A1"), true);
  assert.equal(table.rows[0].cells[0].plainText.includes("A2"), true);
  assert.equal(doc.splitTableCell(1, 0, 0), true);
  table = doc.getBlocks()[1];
  assert.equal(table.rows[0].cells.length, 3);
  assert.equal(table.rows[1].cells.length, 3);
  assert.equal(table.rows[0].cells[0].gridSpan, 1);
  assert.equal(table.rows[0].cells[0].rowSpan, 1);

  const png = Buffer.from(
    "iVBORw0KGgoAAAANSUhEUgAAAAEAAAABCAQAAAC1HAwCAAAAC0lEQVR42mP8/x8AAwMCAO+/p9sAAAAASUVORK5CYII=",
    "base64",
  );
  const imageIndex = doc.insertImage(0, {
    bytes: png,
    mimeType: "image/png",
    widthPx: 200,
    heightPx: 100,
    name: "dot.png",
  });
  assert.equal(imageIndex, 1);
  let blocks = doc.getBlocks();
  assert.equal(blocks[1].kind, "paragraph");
  assert.equal(blocks[1].images.length, 1);
  assert.equal(blocks[1].images[0].mediaPath, "word/media/image1.png");
  assert.equal(blocks[1].images[0].widthPx, 200);
  assert.equal(doc.updateParagraphText(1, "Caption"), true);
  blocks = doc.getBlocks();
  assert.equal(blocks[1].plainText, "Caption");
  assert.equal(blocks[1].images.length, 1);

  const exported = await doc.exportBytes();
  const reloaded = await DocxDocument.load(exported, xmlCodec);
  const rpage = reloaded.getPageSetup();
  assert.equal(rpage.paper, "Letter");
  assert.equal(rpage.orientation, "landscape");
  assert.equal(rpage.widthPx, 1056);
  assert.equal(rpage.heightPx, 816);
  const rblocks = reloaded.getBlocks();
  assert.equal(rblocks[1].plainText, "Caption");
  assert.equal(rblocks[1].images[0].mediaPath, "word/media/image1.png");
  const rtbl = rblocks[2];
  assert.equal(rtbl.kind, "table");
  assert.equal(rtbl.rows[0].cells.length, 3);
  assert.equal(rtbl.rows[0].cells[0].plainText.includes("A1"), true);

  const exportedZip = await ZipArchive.loadAsync(exported);
  const ct = await exportedZip.file("[Content_Types].xml").async("string");
  assert.ok(ct.includes('Extension="png"'));
  assert.ok(ct.includes('ContentType="image/png"'));
  const rels = await exportedZip.file("word/_rels/document.xml.rels").async("string");
  assert.ok(rels.includes('Target="media/image1.png"'));
});

test("Excel merge/unmerge and fill formula translation", async () => {
  assert.equal(
    translateFormulaReferences('SUM(A1:B2)+$C$3+"A1"+OTHER!D4', 2, 1),
    'SUM(B3:C4)+$C$3+"A1"+OTHER!E6',
  );
  assert.equal(translateFormulaReferences("A1", -1, 0), "#REF!");
  assert.equal(translateFormulaReferences("A1", 0, -1), "#REF!");
  assert.deepEqual(
    computeFillTarget({ r0: 0, c0: 0, r1: 0, c1: 1 }, 3, 1),
    { r0: 0, c0: 0, r1: 3, c1: 1 },
  );
  assert.deepEqual(
    computeFillTarget({ r0: 0, c0: 0, r1: 0, c1: 1 }, 2, 4),
    { r0: 0, c0: 0, r1: 2, c1: 4 },
  );
  assert.equal(computeFillTarget({ r0: 0, c0: 0, r1: 0, c1: 1 }, 0, 1), null);

  const zip = new ZipArchive();
  zip.file("xl/workbook.xml", `<?xml version="1.0" encoding="UTF-8" standalone="yes"?>
<workbook xmlns="http://schemas.openxmlformats.org/spreadsheetml/2006/main" xmlns:r="http://schemas.openxmlformats.org/officeDocument/2006/relationships">
  <sheets><sheet name="Sheet1" sheetId="1" r:id="rId1"/></sheets>
</workbook>`);
  zip.file("xl/_rels/workbook.xml.rels", `<?xml version="1.0" encoding="UTF-8" standalone="yes"?>
<Relationships xmlns="http://schemas.openxmlformats.org/package/2006/relationships">
  <Relationship Id="rId1" Type="http://schemas.openxmlformats.org/officeDocument/2006/relationships/worksheet" Target="worksheets/sheet1.xml"/>
</Relationships>`);
  zip.file("xl/worksheets/sheet1.xml", `<?xml version="1.0" encoding="UTF-8" standalone="yes"?>
<worksheet xmlns="http://schemas.openxmlformats.org/spreadsheetml/2006/main">
  <sheetData>
    <row r="1"><c r="A1"><v>10</v></c><c r="B1"><v>20</v></c></row>
    <row r="2"><c r="A2"><v>30</v></c><c r="B2"><v>40</v></c></row>
  </sheetData>
</worksheet>`);
  const bytes = await zip.generateAsync({ type: "uint8array" });
  const wb = await XlsxWorkbook.load(bytes, xmlCodec);
  assert.equal(wb.mergeCells(0, { r0: 0, c0: 0, r1: 1, c1: 1 }), true);
  let data = wb.getSheetData(0);
  assert.deepEqual(data.merges, [{ r0: 0, c0: 0, r1: 1, c1: 1 }]);
  assert.equal(data.cells.get("0,0").display, "10");
  assert.equal(data.cells.get("1,1").display, "");
  assert.equal(wb.mergeCells(0, { r0: 0, c0: 0, r1: 0, c1: 1 }), false);
  assert.equal(wb.mergeCells(0, { r0: 3, c0: 0, r1: 3, c1: 0 }), false);

  const exported = await wb.exportBytes();
  const reloaded = await XlsxWorkbook.load(exported, xmlCodec);
  assert.deepEqual(reloaded.getSheetData(0).merges, [{ r0: 0, c0: 0, r1: 1, c1: 1 }]);
  assert.equal(reloaded.unmergeCells(0, { r0: 0, c0: 0, r1: 0, c1: 0 }), true);
  assert.deepEqual(reloaded.getSheetData(0).merges, []);
});

test("Word page breaks, header/footer, table borders/shading and comments round-trip", async () => {
  const zip = new ZipArchive();
  zip.file("[Content_Types].xml", `<?xml version="1.0" encoding="UTF-8" standalone="yes"?>
<Types xmlns="http://schemas.openxmlformats.org/package/2006/content-types">
  <Default Extension="rels" ContentType="application/vnd.openxmlformats-package.relationships+xml"/>
  <Default Extension="xml" ContentType="application/xml"/>
  <Override PartName="/word/document.xml" ContentType="application/vnd.openxmlformats-officedocument.wordprocessingml.document.main+xml"/>
</Types>`);
  zip.file("word/_rels/document.xml.rels", `<?xml version="1.0" encoding="UTF-8" standalone="yes"?>
<Relationships xmlns="http://schemas.openxmlformats.org/package/2006/relationships"/>`);
  zip.file("word/document.xml", `<?xml version="1.0" encoding="UTF-8" standalone="yes"?>
<w:document xmlns:w="http://schemas.openxmlformats.org/wordprocessingml/2006/main" xmlns:r="http://schemas.openxmlformats.org/officeDocument/2006/relationships">
  <w:body>
    <w:p><w:r><w:t>Intro</w:t></w:r></w:p>
    <w:p><w:r><w:t>Second</w:t></w:r></w:p>
    <w:sectPr><w:pgSz w:w="11906" w:h="16838"/></w:sectPr>
  </w:body>
</w:document>`);
  const bytes = await zip.generateAsync({ type: "uint8array" });
  const doc = await DocxDocument.load(bytes, xmlCodec);

  const breakIdx = doc.insertPageBreak(0);
  assert.equal(breakIdx, 1);
  let blocks = doc.getBlocks();
  assert.equal(blocks[1].pageBreak, true);
  assert.equal(blocks[1].plainText, "");

  const tblIdx = doc.insertTable(0, { rows: 2, cols: 2 });
  assert.equal(tblIdx, 1);
  assert.equal(
    doc.setTableBorders(tblIdx, { preset: "outside", size: 8, color: "#336699" }),
    true,
  );
  assert.equal(
    doc.updateTableCellStyle(tblIdx, 0, 0, { fill: "#fff2cc" }),
    true,
  );
  assert.equal(doc.updateHeaderFooter({ header: "Report header", footer: "Report footer" }), true);
  assert.deepEqual(doc.getHeaderFooter(), { header: "Report header", footer: "Report footer" });

  const commentId = doc.addComment(0, { text: "Please verify this", author: "Tester" });
  assert.ok(commentId);
  assert.equal(doc.getComments().length, 1);
  assert.equal(doc.getComments()[0].text, "Please verify this");
  blocks = doc.getBlocks();
  assert.ok(blocks[0].commentIds.includes(commentId));
  assert.equal(doc.updateComment(commentId, "Verified"), true);
  assert.equal(doc.getComments()[0].text, "Verified");
  assert.equal(doc.updateParagraphText(0, "Intro updated"), true);
  blocks = doc.getBlocks();
  assert.equal(blocks[0].plainText, "Intro updated");
  assert.ok(blocks[0].commentIds.includes(commentId));

  const exported = await doc.exportBytes();
  const reloaded = await DocxDocument.load(exported, xmlCodec);
  const rblocks = reloaded.getBlocks();
  assert.equal(rblocks[1].kind, "table");
  assert.equal(rblocks[2].pageBreak, true);
  const rtbl = rblocks[1];
  assert.equal(rtbl.borders.top.val, "single");
  assert.equal(rtbl.borders.top.size, 8);
  assert.equal(rtbl.borders.top.color, "#336699");
  assert.equal(rtbl.borders.insideH.val, "nil");
  assert.equal(rtbl.rows[0].cells[0].fill, "#FFF2CC");
  assert.deepEqual(reloaded.getHeaderFooter(), {
    header: "Report header",
    footer: "Report footer",
  });
  assert.equal(reloaded.getComments().length, 1);
  assert.equal(reloaded.getComments()[0].text, "Verified");
  assert.ok(reloaded.getBlocks()[0].commentIds.includes(commentId));

  const exportedZip = await ZipArchive.loadAsync(exported);
  const ct = await exportedZip.file("[Content_Types].xml").async("string");
  assert.ok(ct.includes('PartName="/word/header1.xml"'));
  assert.ok(ct.includes('PartName="/word/footer1.xml"'));
  assert.ok(ct.includes('PartName="/word/comments.xml"'));
  assert.ok(exportedZip.file("word/header1.xml"));
  assert.ok(exportedZip.file("word/footer1.xml"));
  assert.ok(exportedZip.file("word/comments.xml"));

  assert.equal(reloaded.deleteComment(commentId), true);
  assert.equal(reloaded.getComments().length, 0);
  assert.equal(reloaded.getBlocks()[0].commentIds.length, 0);
});
