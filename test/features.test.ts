import { describe, expect, it } from "vitest";
import { readXlsx, toXlsx } from "../src/index";
import { parseMerges, parseRange } from "../src/ranges";
import { writeZip } from "../src/zip";
import { part, partNames } from "./helpers";

const sheetXml = (file: Uint8Array, n = 1) => part(file, `xl/worksheets/sheet${n}.xml`);

describe("merged cells", () => {
  it("writes and reads back merged ranges", async () => {
    const file = toXlsx(
      [
        ["Quarterly report", null, null],
        ["Item", "Q1", "Q2"],
      ],
      { merge: ["A1:C1", "$A$2:$A$3", "c3:b3"] },
    );
    const xml = await sheetXml(file);
    expect(xml).toContain('<mergeCells count="3"><mergeCell ref="A1:C1"/><mergeCell ref="A2:A3"/><mergeCell ref="B3:C3"/></mergeCells>');
    expect(xml.indexOf("<mergeCells")).toBeGreaterThan(xml.indexOf("</sheetData>"));
    expect(xml.indexOf("<mergeCells")).toBeLessThan(xml.indexOf("<pageMargins"));
    const book = await readXlsx(file);
    expect(book.sheets[0]!.merges).toEqual(["A1:C1", "A2:A3", "B3:C3"]);
  });

  it("doesn't widen a column for a merged title", async () => {
    const xml = await sheetXml(toXlsx([["A long title that spans three columns"], ["a", "b", "c"]], { merge: ["A1:C1"] }));
    expect(xml).toContain('<col min="1" max="1" width="6" customWidth="1"/>');
  });

  it("rejects invalid and overlapping ranges", () => {
    const bad = ["A1", "A0:B1", "A1:B", "1:2", "A1:B2:C3", "XFE1:XFE2", "A1:A1048577", "", "A 1:B2"];
    for (const range of bad) expect(() => toXlsx([[1]], { merge: [range] }), range).toThrow(RangeError);
    expect(() => toXlsx([[1]], { merge: [5 as never] })).toThrow(RangeError);
    expect(() => toXlsx([[1]], { merge: "A1:B2" as never })).toThrow(TypeError);
    expect(() => toXlsx([[1]], { merge: ["A1:B2", "B2:C3"] })).toThrow(/overlap/);
    expect(() => toXlsx([[1]], { merge: ["A1:A10", "A5:B5"] })).toThrow(/overlap/);
    expect(() => toXlsx([[1]], { merge: ["A1:B1", "A2:B2", "C1:C2"] })).not.toThrow();
  });

  it("checks many ranges quickly", () => {
    const list = Array.from({ length: 20_000 }, (_, i) => `A${i + 1}:C${i + 1}`);
    const start = performance.now();
    expect(parseMerges(list)).toHaveLength(20_000);
    expect(performance.now() - start).toBeLessThan(1000);
  });

  it("parses ranges", () => {
    expect(parseRange("B2:A1")).toEqual({ r1: 0, c1: 0, r2: 1, c2: 1 });
    expect(parseRange("XFD1048576")).toEqual({ r1: 1048575, c1: 16383, r2: 1048575, c2: 16383 });
    expect(parseRange(null)).toBeNull();
  });
});

describe("autoFilter", () => {
  it("covers the header and all rows with true", async () => {
    const file = toXlsx(
      [
        { name: "Asha", city: "Pune", age: 31 },
        { name: "Ravi", city: "Delhi", age: 28 },
      ],
      { autoFilter: true, sheetName: "It's data" },
    );
    const xml = await sheetXml(file);
    expect(xml).toContain('</sheetData><autoFilter ref="A1:C3"/>');
    const workbook = await part(file, "xl/workbook.xml");
    expect(workbook).toContain(
      `<definedNames><definedName name="_xlnm._FilterDatabase" localSheetId="0" hidden="1">'It''s data'!$A$1:$C$3</definedName></definedNames>`,
    );
  });

  it("uses a given range, and skips empty sheets", async () => {
    expect(await sheetXml(toXlsx([[1, 2]], { autoFilter: "A1:D20" }))).toContain('<autoFilter ref="A1:D20"/>');
    const empty = toXlsx([], { autoFilter: true });
    expect(await sheetXml(empty)).not.toContain("autoFilter");
    expect(await part(empty, "xl/workbook.xml")).not.toContain("definedName");
    expect(() => toXlsx([[1]], { autoFilter: "nope" })).toThrow(RangeError);
    expect(() => toXlsx([[1]], { autoFilter: 3 as never })).toThrow(TypeError);
  });
});

describe("hyperlinks", () => {
  it("writes external links with a relationship per address", async () => {
    const file = toXlsx([
      [
        { value: "Docs", link: "https://example.com/docs?a=1&b=2" },
        { link: "mailto:team@example.com" },
        { value: "Again", link: "https://example.com/docs?a=1&b=2" },
        { value: "Bold link", link: "http://example.com", style: { bold: true } },
      ],
    ]);
    const xml = await sheetXml(file);
    expect(xml).toContain(
      '<hyperlinks><hyperlink ref="A1" r:id="rId1"/><hyperlink ref="B1" r:id="rId2"/><hyperlink ref="C1" r:id="rId1"/><hyperlink ref="D1" r:id="rId3"/></hyperlinks>',
    );
    expect(partNames(file)).toContain("xl/worksheets/_rels/sheet1.xml.rels");
    const rels = await part(file, "xl/worksheets/_rels/sheet1.xml.rels");
    expect(rels).toContain(
      '<Relationship Id="rId1" Type="http://schemas.openxmlformats.org/officeDocument/2006/relationships/hyperlink" Target="https://example.com/docs?a=1&amp;b=2" TargetMode="External"/>',
    );
    expect(rels).toContain('Target="http://example.com/"');
    const styles = await part(file, "xl/styles.xml");
    expect(styles).toContain('<font><u/><sz val="11"/><color rgb="FF0563C1"/><name val="Calibri"/><family val="2"/></font>');
    expect(styles).toContain('<font><b/><u/><sz val="11"/><color rgb="FF0563C1"/><name val="Calibri"/><family val="2"/></font>');

    const book = await readXlsx(file);
    expect(book.sheets[0]!.rows).toEqual([["Docs", "mailto:team@example.com", "Again", "Bold link"]]);
    expect(book.sheets[0]!.links).toEqual([
      { ref: "A1", url: "https://example.com/docs?a=1&b=2" },
      { ref: "B1", url: "mailto:team@example.com" },
      { ref: "C1", url: "https://example.com/docs?a=1&b=2" },
      { ref: "D1", url: "http://example.com/" },
    ]);
  });

  it("only allows http, https and mailto", () => {
    const bad = ["javascript:alert(1)", "file:///C:/Windows/system32/calc.exe", "ftp://example.com", "data:text/html,hi", "not a url", "", "//example.com", "vbscript:x"];
    for (const link of bad) expect(() => toXlsx([[{ value: "x", link }]]), link).toThrow(TypeError);
    expect(() => toXlsx([[{ value: "x", link: `https://example.com/${"a".repeat(2100)}` }]])).toThrow(RangeError);
    expect(() => toXlsx([[{ value: "x", link: " HTTPS://Example.com/a b " }]])).not.toThrow();
  });

  it("keeps links on each sheet separate", async () => {
    const file = toXlsx({ A: [[{ value: "a", link: "https://a.example" }]], B: [[1]], C: [[{ value: "c", link: "https://c.example" }]] });
    expect(partNames(file)).toEqual(expect.arrayContaining(["xl/worksheets/_rels/sheet1.xml.rels", "xl/worksheets/_rels/sheet3.xml.rels"]));
    expect(partNames(file)).not.toContain("xl/worksheets/_rels/sheet2.xml.rels");
    const book = await readXlsx(file);
    expect(book.sheets.map((s) => s.links)).toEqual([[{ ref: "A1", url: "https://a.example/" }], [], [{ ref: "A1", url: "https://c.example/" }]]);
  });

  it("reads links to places in the workbook", async () => {
    const enc = new TextEncoder();
    const MAIN = "http://schemas.openxmlformats.org/spreadsheetml/2006/main";
    const REL = "http://schemas.openxmlformats.org/officeDocument/2006/relationships";
    const file = writeZip(
      Object.entries({
        "_rels/.rels": `<Relationships xmlns="http://schemas.openxmlformats.org/package/2006/relationships"><Relationship Id="rId1" Type="${REL}/officeDocument" Target="xl/workbook.xml"/></Relationships>`,
        "xl/workbook.xml": `<workbook xmlns="${MAIN}" xmlns:r="${REL}"><sheets><sheet name="S" sheetId="1" r:id="rId1"/></sheets></workbook>`,
        "xl/_rels/workbook.xml.rels": `<Relationships xmlns="http://schemas.openxmlformats.org/package/2006/relationships"><Relationship Id="rId1" Type="${REL}/worksheet" Target="worksheets/s.xml"/></Relationships>`,
        "xl/worksheets/s.xml": `<worksheet xmlns="${MAIN}" xmlns:r="${REL}"><sheetData><row r="1"><c r="A1" t="inlineStr"><is><t>go</t></is></c></row></sheetData><hyperlinks><hyperlink ref="A1" location="S!B2" display="go"/><hyperlink ref="A2" r:id="rId9"/></hyperlinks></worksheet>`,
      }).map(([name, text]) => ({ name, data: enc.encode(text) })),
    );
    const book = await readXlsx(file);
    expect(book.sheets[0]!.links).toEqual([{ ref: "A1", url: "#S!B2" }]);
    expect(book.sheets[0]!.merges).toEqual([]);
  });
});

describe("per-sheet options", () => {
  it("takes { rows, ...options } next to plain rows", async () => {
    const file = toXlsx(
      {
        Sales: { rows: [{ item: "Pen", amount: 20 }], merge: ["C1:D1"], columnFormats: { amount: "inr" }, autoFilter: true },
        Plain: [{ item: "Book" }],
      },
      { freezeHeader: true },
    );
    const sales = await sheetXml(file, 1);
    const plain = await sheetXml(file, 2);
    expect(sales).toContain('state="frozen"');
    expect(plain).toContain('state="frozen"');
    expect(sales).toContain('<mergeCell ref="C1:D1"/>');
    expect(plain).not.toContain("mergeCell");
    expect(sales).toContain('<autoFilter ref="A1:B2"/>');
    expect(plain).not.toContain("autoFilter");
    const book = await readXlsx(file);
    expect(book.sheets.map((s) => s.name)).toEqual(["Sales", "Plain"]);
    expect(book.sheets[0]!.rows).toEqual([
      ["item", "amount"],
      ["Pen", 20],
    ]);
    expect(book.sheets[0]!.merges).toEqual(["C1:D1"]);
    expect(await part(file, "xl/workbook.xml")).toContain('localSheetId="0"');
  });

  it("lets a sheet turn off a shared option", async () => {
    const file = toXlsx({ A: { rows: [{ x: 1 }], freezeHeader: false, header: false } }, { freezeHeader: true });
    const xml = await sheetXml(file);
    expect(xml).not.toContain("frozen");
    expect(xml).not.toContain('s="1"');
  });

  it("rejects a sheet that is neither rows nor { rows }", () => {
    expect(() => toXlsx({ A: { merge: [] } as never })).toThrow(/rows/);
  });
});
