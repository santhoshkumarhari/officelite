import { describe, it } from "node:test";
import assert from "node:assert/strict";
import * as ol from "../dist/index.js";

describe("xlsx data-validations write/read", () => {
  it("round-trips list and whole-number validations", async () => {
    const buf = ol.xlsx.write({
      sheets: [
        {
          name: "S",
          rows: [["a", "b", "c"]],
          dataValidations: [
            {
              type: "list",
              sqref: "B2:B3",
              formula1: '"a,b"',
              showDropDown: true,
              allowBlank: true,
              errorTitle: "Bad",
              error: "Pick one",
            },
            {
              type: "whole",
              operator: "between",
              cells: ["C5"],
              formula1: "1",
              formula2: "10",
            },
            { type: "list", sqref: "D1", formula1: '"x"', showDropDown: false },
          ],
        },
      ],
    });
    const sheetXml = new TextDecoder().decode(ol.zipRead(buf).files.get("xl/worksheets/sheet1.xml"));
    assert.ok(sheetXml.includes('showDropDown="0"'), sheetXml);
    assert.ok(sheetXml.includes('showDropDown="1"'), sheetXml);

    const wb = await ol.xlsx.read(buf);
    const [list, whole, hidden] = wb.sheets[0].dataValidations;
    assert.equal(list.type, "list");
    assert.equal(list.sqref, "B2:B3");
    assert.deepEqual(list.cells, ["B2", "B3"]);
    assert.equal(list.formula1, '"a,b"');
    assert.equal(list.showDropDown, true);
    assert.equal(list.allowBlank, true);
    assert.equal(list.error, "Pick one");
    assert.equal(whole.type, "whole");
    assert.equal(whole.operator, "between");
    assert.equal(whole.sqref, "C5");
    assert.deepEqual(whole.cells, ["C5"]);
    assert.equal(whole.formula1, "1");
    assert.equal(whole.formula2, "10");
    assert.equal(hidden.showDropDown, false);
  });
});

describe("docx footnotes/endnotes write", () => {
  it("round-trips footnotes with separator and inline reference", async () => {
    const buf = ol.docx.write(
      { blocks: [{ runs: [{ text: "Claim" }, { text: "", footnote: 2 }] }] },
      {
        footnotes: [{ text: "Source note" }],
        endnotes: [{ id: 5, text: "End note" }],
      }
    );
    const names = ol.zipRead(buf).names;
    assert.ok(names.includes("word/footnotes.xml"));
    assert.ok(names.includes("word/endnotes.xml"));
    const docXml = new TextDecoder().decode(ol.zipRead(buf).files.get("word/document.xml"));
    assert.ok(docXml.includes('<w:footnoteReference w:id="2"/>'), docXml);
    const footnotesXml = new TextDecoder().decode(ol.zipRead(buf).files.get("word/footnotes.xml"));
    assert.ok(footnotesXml.includes('w:type="separator"'), footnotesXml);

    const doc = await ol.docx.read(buf);
    assert.equal(doc.text, "Claim");
    assert.deepEqual(doc.footnotes, [{ id: "2", text: "Source note" }]);
    assert.deepEqual(doc.endnotes, [{ id: "5", text: "End note" }]);
  });
});

describe("pptx speaker notes write", () => {
  it("round-trips notes only on slides that have them", async () => {
    const buf = ol.pptx.write({
      slides: [
        { title: "One", notes: "Remember\nthis" },
        { title: "Two" },
      ],
    });
    const names = ol.zipRead(buf).names;
    assert.ok(names.includes("ppt/notesSlides/notesSlide1.xml"));
    assert.ok(!names.some((n) => n.includes("notesSlide2")));
    const pres = await ol.pptx.read(buf);
    assert.equal(pres.slides[0].notes, "Remember\nthis");
    assert.equal(pres.slides[1].notes, undefined);
  });
});
