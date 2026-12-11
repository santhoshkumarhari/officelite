import { describe, it } from "node:test";
import assert from "node:assert/strict";
import * as ol from "../dist/index.js";

const W_NS = 'xmlns:w="http://schemas.openxmlformats.org/wordprocessingml/2006/main"';
const R_NS = 'xmlns:r="http://schemas.openxmlformats.org/officeDocument/2006/relationships"';
const REL_NS = 'xmlns="http://schemas.openxmlformats.org/package/2006/relationships"';
const MAIN_NS = 'xmlns="http://schemas.openxmlformats.org/spreadsheetml/2006/main"';
const XDR_NS =
  'xmlns:xdr="http://schemas.openxmlformats.org/drawingml/2006/spreadsheetDrawing" ' +
  'xmlns:a="http://schemas.openxmlformats.org/drawingml/2006/main" ' +
  'xmlns:c="http://schemas.openxmlformats.org/drawingml/2006/chart" ' +
  'xmlns:r="http://schemas.openxmlformats.org/officeDocument/2006/relationships"';
const CHART_NS = 'xmlns:c="http://schemas.openxmlformats.org/drawingml/2006/chart"';

function parityXlsx() {
  const pngBytes = new Uint8Array([137, 80, 78, 71, 13, 10, 26, 10, 1, 2, 3]);
  const sheetXml =
    `<worksheet ${MAIN_NS} ${R_NS}><dimension ref="A1:B3"/><sheetData>` +
    `<row r="1"><c r="A1" t="inlineStr"><is><t>Site</t></is></c><c r="B1" t="inlineStr"><is><t>Sales</t></is></c></row>` +
    `<row r="2"><c r="A2" t="inlineStr"><is><t>North</t></is></c><c r="B2"><v>10</v></c></row>` +
    `</sheetData><drawing r:id="rId5"/>` +
    `<hyperlinks><hyperlink ref="A1" r:id="rId9" display="Example"/></hyperlinks></worksheet>`;
  const sheetRels =
    `<Relationships ${REL_NS}>` +
    `<Relationship Id="rId1" Type="http://schemas.openxmlformats.org/officeDocument/2006/relationships/comments" Target="../comments1.xml"/>` +
    `<Relationship Id="rId5" Type="http://schemas.openxmlformats.org/officeDocument/2006/relationships/drawing" Target="../drawings/drawing1.xml"/>` +
    `<Relationship Id="rId9" Type="http://schemas.openxmlformats.org/officeDocument/2006/relationships/hyperlink" Target="https://example.com" TargetMode="External"/>` +
    `</Relationships>`;
  const commentsXml =
    `<comments ${MAIN_NS}><authors><author>Ada</author></authors><commentList>` +
    `<comment ref="B2" authorId="0"><text><t>Looks good</t></text></comment>` +
    `<comment ref="A2" authorId="0"><text><p><r><t>Line1</t></r></p><p><r><t>Line2</t></r></p></text></comment>` +
    `</commentList></comments>`;
  const drawingXml =
    `<xdr:wsDr ${XDR_NS}>` +
    `<xdr:twoCellAnchor><xdr:from><xdr:col>1</xdr:col><xdr:row>2</xdr:row></xdr:from>` +
    `<xdr:pic><xdr:blipFill><a:blip r:embed="rId1"/></xdr:blipFill></xdr:pic></xdr:twoCellAnchor>` +
    `<xdr:twoCellAnchor><xdr:from><xdr:col>0</xdr:col><xdr:row>0</xdr:row></xdr:from>` +
    `<xdr:graphicFrame><a:graphic><a:graphicData><c:chart r:id="rId2"/></a:graphicData></a:graphic></xdr:graphicFrame></xdr:twoCellAnchor>` +
    `</xdr:wsDr>`;
  const drawingRels =
    `<Relationships ${REL_NS}>` +
    `<Relationship Id="rId1" Type="http://schemas.openxmlformats.org/officeDocument/2006/relationships/image" Target="../media/image1.png"/>` +
    `<Relationship Id="rId2" Type="http://schemas.openxmlformats.org/officeDocument/2006/relationships/chart" Target="../charts/chart1.xml"/>` +
    `</Relationships>`;
  const chartXml =
    `<c:chartSpace ${CHART_NS}><c:chart><c:title><c:tx><c:rich><a:p xmlns:a="http://schemas.openxmlformats.org/drawingml/2006/main"><a:r><a:t>Sales</a:t></a:r></a:p></c:rich></c:tx></c:title><c:plotArea>` +
    `<c:barChart><c:ser><c:tx><c:strRef><c:f>Sheet1!$B$1</c:f></c:strRef></c:tx>` +
    `<c:cat><c:strRef><c:f>Sheet1!$A$2:$A$3</c:f></c:strRef></c:cat>` +
    `<c:val><c:numRef><c:f>Sheet1!$B$2:$B$3</c:f></c:numRef></c:val></c:ser></c:barChart>` +
    `</c:plotArea></c:chart></c:chartSpace>`;
  return ol.zipWrite([
    {
      name: "xl/workbook.xml",
      data:
        `<workbook ${MAIN_NS} ${R_NS}><sheets>` +
        `<sheet name="Sheet1" sheetId="1" r:id="rId1"/></sheets></workbook>`,
    },
    {
      name: "xl/_rels/workbook.xml.rels",
      data:
        `<Relationships ${REL_NS}>` +
        `<Relationship Id="rId1" Type="http://schemas.openxmlformats.org/officeDocument/2006/relationships/worksheet" Target="worksheets/sheet1.xml"/>` +
        `</Relationships>`,
    },
    { name: "xl/worksheets/sheet1.xml", data: sheetXml },
    { name: "xl/worksheets/_rels/sheet1.xml.rels", data: sheetRels },
    { name: "xl/comments1.xml", data: commentsXml },
    { name: "xl/drawings/drawing1.xml", data: drawingXml },
    { name: "xl/drawings/_rels/drawing1.xml.rels", data: drawingRels },
    { name: "xl/media/image1.png", data: pngBytes },
    { name: "xl/charts/chart1.xml", data: chartXml },
  ]);
}

describe("xlsx parity read (comments/images/charts/hyperlinks)", () => {
  it("reads comments with authors and paragraphs", async () => {
    const wb = await ol.xlsx.read(parityXlsx());
    assert.deepEqual(wb.sheets[0].comments[0], { ref: "B2", author: "Ada", text: "Looks good" });
    assert.equal(wb.sheets[0].comments[1].text, "Line1\nLine2");
  });

  it("reads embedded images with anchor cell and bytes", async () => {
    const wb = await ol.xlsx.read(parityXlsx());
    const [img] = wb.sheets[0].images;
    assert.equal(img.name, "image1.png");
    assert.equal(img.target, "xl/media/image1.png");
    assert.equal(img.col, 2);
    assert.equal(img.row, 3);
    assert.deepEqual([...img.data], [137, 80, 78, 71, 13, 10, 26, 10, 1, 2, 3]);
  });

  it("reads chart type, title, and series refs", async () => {
    const wb = await ol.xlsx.read(parityXlsx());
    assert.equal(wb.charts.length, 1);
    assert.equal(wb.charts[0].type, "bar");
    assert.equal(wb.charts[0].title, "Sales");
    assert.deepEqual(wb.charts[0].series[0], {
      name: "Sheet1!$B$1",
      values: "Sheet1!$B$2:$B$3",
      categories: "Sheet1!$A$2:$A$3",
    });
    assert.equal(wb.sheets[0].charts.length, 1);
  });

  it("reads hyperlink targets", async () => {
    const wb = await ol.xlsx.read(parityXlsx());
    assert.deepEqual(wb.sheets[0].hyperlinks, [
      { ref: "A1", target: "https://example.com", display: "Example" },
    ]);
  });

  it("honors includeImages: false", async () => {
    const wb = await ol.xlsx.read(parityXlsx(), { includeImages: false });
    assert.equal(wb.sheets[0].images[0].name, "image1.png");
    assert.equal(wb.sheets[0].images[0].data, undefined);
  });
});

describe("docx parity read (headers/footers/footnotes)", () => {
  it("reads header, footer, footnotes, and skips separators", async () => {
    const buf = ol.docx.write(
      { blocks: ["Body"] },
      {
        parts: {
          "word/header1.xml":
            `<w:hdr ${W_NS}><w:p><w:r><w:t>Confidential</w:t></w:r></w:p></w:hdr>`,
          "word/footer1.xml":
            `<w:ftr ${W_NS}><w:p><w:r><w:t>Page footer</w:t></w:r></w:p></w:ftr>`,
          "word/footnotes.xml":
            `<w:footnotes ${W_NS}>` +
            `<w:footnote w:type="separator" w:id="0"><w:p><w:r><w:t>---</w:t></w:r></w:p></w:footnote>` +
            `<w:footnote w:id="1"><w:p><w:r><w:t>Source note</w:t></w:r></w:p></w:footnote>` +
            `</w:footnotes>`,
          "word/endnotes.xml":
            `<w:endnotes ${W_NS}><w:endnote w:id="7"><w:p><w:r><w:t>End note</w:t></w:r></w:p></w:endnote></w:endnotes>`,
        },
      }
    );
    const doc = await ol.docx.read(buf);
    assert.equal(doc.text, "Body");
    assert.deepEqual(doc.headers, ["Confidential"]);
    assert.deepEqual(doc.footers, ["Page footer"]);
    assert.deepEqual(doc.footnotes, [{ id: "1", text: "Source note" }]);
    assert.deepEqual(doc.endnotes, [{ id: "7", text: "End note" }]);
  });
});

describe("pptx parity read (notes/images)", () => {
  function parityPptx() {
    const rels =
      `<Relationships ${REL_NS}>` +
      `<Relationship Id="rId1" Type="http://schemas.openxmlformats.org/officeDocument/2006/relationships/slideLayout" Target="../slideLayouts/slideLayout1.xml"/>` +
      `<Relationship Id="rId2" Type="http://schemas.openxmlformats.org/officeDocument/2006/relationships/image" Target="../media/image1.png"/>` +
      `<Relationship Id="rId3" Type="http://schemas.openxmlformats.org/officeDocument/2006/relationships/notesSlide" Target="../notesSlides/notesSlide1.xml"/>` +
      `</Relationships>`;
    const notes =
      `<p:notes xmlns:p="http://schemas.openxmlformats.org/presentationml/2006/main" ` +
      `xmlns:a="http://schemas.openxmlformats.org/drawingml/2006/main"><p:cSld><p:spTree>` +
      `<p:sp><p:txBody><a:p><a:r><a:t>Remember this</a:t></a:r></a:p></p:txBody></p:sp>` +
      `</p:spTree></p:cSld></p:notes>`;
    return ol.pptx.write(
      { slides: [{ title: "Hi" }] },
      {
        parts: {
          "ppt/slides/_rels/slide1.xml.rels": rels,
          "ppt/notesSlides/notesSlide1.xml": notes,
          "ppt/media/image1.png": new Uint8Array([9, 8, 7]),
        },
      }
    );
  }

  it("reads slide images and speaker notes", async () => {
    const pres = await ol.pptx.read(parityPptx());
    const [slide] = pres.slides;
    assert.equal(slide.images.length, 1);
    assert.equal(slide.images[0].target, "ppt/media/image1.png");
    assert.deepEqual([...slide.images[0].data], [9, 8, 7]);
    assert.equal(slide.notes, "Remember this");
  });

  it("honors includeImages: false", async () => {
    const pres = await ol.pptx.read(parityPptx(), { includeImages: false });
    assert.equal(pres.slides[0].images[0].data, undefined);
    assert.equal(pres.slides[0].notes, "Remember this");
  });
});

describe("pdf parity read (hex text/images/annotations)", () => {
  it("decodes hex strings, TJ arrays, image dicts, and annotations", async () => {
    const pdf = [
      "%PDF-1.4",
      "1 0 obj << /Type /Catalog /Pages 2 0 R >> endobj",
      "2 0 obj << /Type /Pages /Kids [3 0 R] /Count 1 >> endobj",
      "3 0 obj << /Type /Page /Parent 2 0 R /Contents 4 0 R /Annots [6 0 R] >> endobj",
      "4 0 obj << /Length 60 >> stream",
      "BT (Hello) Tj <576f726c64> Tj [<4869> 10 ( there)] TJ ET",
      "endstream endobj",
      "5 0 obj << /Type /XObject /Subtype /Image /Width 4 /Height 2 /ColorSpace /DeviceRGB /BitsPerComponent 8 /Filter /FlateDecode /Length 3 >> stream",
      "abc",
      "endstream endobj",
      "6 0 obj << /Type /Annot /Subtype /Text /Contents (Check this) /Title (Ada) >> endobj",
      "trailer << /Root 1 0 R >>",
      "%%EOF",
    ].join("\n");
    const doc = await ol.pdf.read(new TextEncoder().encode(pdf));
    assert.ok(doc.text.includes("HelloWorld"), doc.text);
    assert.ok(doc.text.includes("Hi there"), doc.text);
    assert.deepEqual(doc.images, [
      { object: 5, width: 4, height: 2, colorSpace: "DeviceRGB", bitsPerComponent: 8, filter: "FlateDecode" },
    ]);
    assert.deepEqual(doc.annotations, [
      { object: 6, type: "Text", contents: "Check this", title: "Ada" },
    ]);
  });
});

