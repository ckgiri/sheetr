import { describe, expect, it } from "vitest";
import { toXlsx, XLSX_MIME_TYPE } from "../src/index";
import { part, partNames } from "./helpers";

describe("toXlsx", () => {
  it("returns a ZIP file with the required parts", () => {
    const file = toXlsx([["a", 1]]);
    expect(file).toBeInstanceOf(Uint8Array);
    expect([...file.subarray(0, 4)]).toEqual([0x50, 0x4b, 0x03, 0x04]);
    expect(partNames(file)).toEqual([
      "[Content_Types].xml",
      "_rels/.rels",
      "xl/workbook.xml",
      "xl/_rels/workbook.xml.rels",
      "xl/styles.xml",
      "xl/worksheets/sheet1.xml",
      "xl/sharedStrings.xml",
    ]);
    expect(XLSX_MIME_TYPE).toBe("application/vnd.openxmlformats-officedocument.spreadsheetml.sheet");
  });

  it("writes each cell type", async () => {
    const date = new Date(2024, 0, 15);
    const file = toXlsx([["text", 42, -1.5, true, false, date, null, undefined, "end"]]);
    const xml = await part(file, "xl/worksheets/sheet1.xml");
    expect(xml).toContain('<c r="A1" t="s"><v>0</v></c>');
    expect(xml).toContain('<c r="B1"><v>42</v></c>');
    expect(xml).toContain('<c r="C1"><v>-1.5</v></c>');
    expect(xml).toContain('<c r="D1" t="b"><v>1</v></c>');
    expect(xml).toContain('<c r="E1" t="b"><v>0</v></c>');
    expect(xml).toContain('<c r="F1" s="2"><v>45306</v></c>');
    expect(xml).not.toContain('r="G1"');
    expect(xml).not.toContain('r="H1"');
    expect(xml).toContain('<c r="I1" t="s"><v>1</v></c>');
  });

  it("writes non-finite numbers as text", async () => {
    const file = toXlsx([[NaN, Infinity, -Infinity]]);
    const strings = await part(file, "xl/sharedStrings.xml");
    expect(strings).toContain("<t>NaN</t>");
    expect(strings).toContain("<t>Infinity</t>");
    expect(strings).toContain("<t>-Infinity</t>");
  });

  it("turns object rows into a bold header and rows", async () => {
    const file = toXlsx([
      { name: "Asha", age: 31 },
      { name: "Ravi", city: "Pune" },
    ]);
    const xml = await part(file, "xl/worksheets/sheet1.xml");
    const strings = await part(file, "xl/sharedStrings.xml");
    expect(strings).toMatch(/<t>name<\/t>.*<t>age<\/t>.*<t>city<\/t>/);
    expect(xml).toContain('<c r="A1" s="1" t="s">');
    expect(xml).toContain('<c r="C1" s="1" t="s">');
    expect(xml).toContain('<c r="B2"><v>31</v></c>');
    expect(xml).not.toContain('r="C2"');
    expect(xml).not.toContain('r="B3"');
    expect(xml).not.toMatch(/r="A2" s="1"/);
  });

  it("can turn the bold header off, or on for array rows", async () => {
    const off = await part(toXlsx([{ a: 1 }], { header: false }), "xl/worksheets/sheet1.xml");
    expect(off).not.toContain('s="1"');
    const on = await part(toXlsx([["A", "B"], [1, 2]], { header: true }), "xl/worksheets/sheet1.xml");
    expect(on).toContain('<c r="A1" s="1" t="s">');
    expect(on).toContain('<c r="A2"><v>1</v></c>');
  });

  it("freezes the header row", async () => {
    const xml = await part(toXlsx([{ a: 1 }], { freezeHeader: true }), "xl/worksheets/sheet1.xml");
    expect(xml).toContain('<pane ySplit="1" topLeftCell="A2" activePane="bottomLeft" state="frozen"/>');
    const plain = await part(toXlsx([{ a: 1 }]), "xl/worksheets/sheet1.xml");
    expect(plain).not.toContain("<pane");
  });

  it("writes several sheets", async () => {
    const file = toXlsx({ Users: [{ id: 1 }], Orders: [["x"]], Empty: [] });
    const workbook = await part(file, "xl/workbook.xml");
    expect(workbook).toContain('<sheet name="Users" sheetId="1" r:id="rId1"/>');
    expect(workbook).toContain('<sheet name="Orders" sheetId="2" r:id="rId2"/>');
    expect(workbook).toContain('<sheet name="Empty" sheetId="3" r:id="rId3"/>');
    expect(partNames(file)).toContain("xl/worksheets/sheet3.xml");
    expect(await part(file, "xl/worksheets/sheet3.xml")).toContain("<sheetData/>");
    const types = await part(file, "[Content_Types].xml");
    expect(types).toContain('PartName="/xl/worksheets/sheet3.xml"');
  });

  it("uses sheetName for a single sheet", async () => {
    const workbook = await part(toXlsx([[1]], { sheetName: "Report" }), "xl/workbook.xml");
    expect(workbook).toContain('<sheet name="Report"');
  });

  it("sanitizes sheet names", async () => {
    const long = "A very long sheet name that goes past the limit";
    const file = toXlsx({
      "Q1/Q2: [draft]?*\\": [[1]],
      [long]: [[1]],
      [`${long} too`]: [[1]],
      "": [[1]],
      "'quoted'": [[1]],
      sales: [[1]],
      SALES: [[1]],
      History: [[1]],
      "Tab\tname": [[1]],
    });
    const workbook = await part(file, "xl/workbook.xml");
    const names = [...workbook.matchAll(/<sheet name="([^"]*)"/g)].map((m) => m[1]);
    expect(names).toEqual([
      "Q1_Q2_ _draft____",
      "A very long sheet name that goe",
      "A very long sheet name that (2)",
      "Sheet4",
      "quoted",
      "sales",
      "SALES (2)",
      "History_",
      "Tabname",
    ]);
    for (const name of names) expect(name!.length).toBeLessThanOrEqual(31);
  });

  it("does not split an emoji when cutting a sheet name", async () => {
    const name = `${"x".repeat(30)}😀`;
    const workbook = await part(toXlsx({ [name]: [[1]] }), "xl/workbook.xml");
    expect(workbook).toContain(`<sheet name="${"x".repeat(30)}"`);
  });

  it("escapes XML and keeps Unicode", async () => {
    const file = toXlsx([['<b>Tom & "Jerry"</b>', "emoji 😀🎉", "नमस्ते दुनिया", "a > b"]], { sheetName: "A&B <1>" });
    const strings = await part(file, "xl/sharedStrings.xml");
    expect(strings).toContain("<t>&lt;b&gt;Tom &amp; &quot;Jerry&quot;&lt;/b&gt;</t>");
    expect(strings).toContain("<t>emoji 😀🎉</t>");
    expect(strings).toContain("<t>नमस्ते दुनिया</t>");
    expect(strings).toContain("<t>a &gt; b</t>");
    expect(await part(file, "xl/workbook.xml")).toContain('<sheet name="A&amp;B &lt;1&gt;"');
  });

  it("removes characters that are invalid in XML", async () => {
    const bad = `a${String.fromCharCode(0)}b${String.fromCharCode(7)}c${String.fromCharCode(0x1b)}d${String.fromCharCode(0xffff)}e${String.fromCharCode(0xd800)}f`;
    const keep = `tab${String.fromCharCode(9)}line${String.fromCharCode(10)}end`;
    const strings = await part(toXlsx([[bad, keep]]), "xl/sharedStrings.xml");
    expect(strings).toContain("<t>abcdef</t>");
    expect(strings).toContain(`<t xml:space="preserve">${keep}</t>`);
    for (let i = 0; i < strings.length; i++) {
      const c = strings.charCodeAt(i);
      if (c < 32) expect([9, 10]).toContain(c);
    }
  });

  it("protects text that looks like an Excel escape", async () => {
    const strings = await part(toXlsx([["_x0041_"]]), "xl/sharedStrings.xml");
    expect(strings).toContain("<t>_x005F_x0041_</t>");
  });

  it("writes formulas, with or without a cached value", async () => {
    const file = toXlsx([
      [1, 2, 3],
      [{ formula: "SUM(A1:C1)" }, { formula: "=A1*2", value: 2 }, { formula: 'IF(A1>0,"yes","no")', value: "yes" }],
    ]);
    const xml = await part(file, "xl/worksheets/sheet1.xml");
    expect(xml).toContain('<c r="A2"><f>SUM(A1:C1)</f></c>');
    expect(xml).toContain('<c r="B2"><f>A1*2</f><v>2</v></c>');
    expect(xml).toContain('<c r="C2" t="str"><f>IF(A1&gt;0,&quot;yes&quot;,&quot;no&quot;)</f><v>yes</v></c>');
    expect(await part(file, "xl/workbook.xml")).toContain('fullCalcOnLoad="1"');
  });

  it("writes date-only and date-time values with date formats", async () => {
    const file = toXlsx([[new Date(2024, 1, 29), new Date(2024, 1, 29, 13, 30, 15)]]);
    const xml = await part(file, "xl/worksheets/sheet1.xml");
    expect(xml).toContain('<c r="A1" s="2"><v>45351</v></c>');
    expect(xml).toMatch(/<c r="B1" s="3"><v>45351\.5626736111/);
    const styles = await part(file, "xl/styles.xml");
    expect(styles).toContain('<numFmt numFmtId="164" formatCode="yyyy-mm-dd"/>');
    expect(styles).toContain('<numFmt numFmtId="165" formatCode="yyyy-mm-dd hh:mm:ss"/>');
  });

  it("uses UTC dates when asked", async () => {
    const d = new Date(Date.UTC(2024, 0, 1, 12));
    const xml = await part(toXlsx([[d]], { utc: true }), "xl/worksheets/sheet1.xml");
    expect(xml).toContain('<c r="A1" s="3"><v>45292.5</v></c>');
  });

  it("handles dates Excel can't show", async () => {
    const file = toXlsx([[new Date("1850-06-01T00:00:00Z"), new Date(NaN), new Date(1900, 0, 1)]]);
    const xml = await part(file, "xl/worksheets/sheet1.xml");
    expect(xml).toContain('<c r="A1" t="s">');
    expect(xml).not.toContain('r="B1"');
    expect(xml).toContain('<c r="C1" s="2"><v>1</v></c>');
  });

  it("sizes columns automatically", async () => {
    const xml = await part(toXlsx([["id", "a much longer piece of text"], [1, "x"]]), "xl/worksheets/sheet1.xml");
    expect(xml).toContain('<col min="1" max="1" width="6" customWidth="1"/>');
    expect(xml).toContain('<col min="2" max="2" width="29" customWidth="1"/>');
    const capped = await part(toXlsx([["y".repeat(500)]]), "xl/worksheets/sheet1.xml");
    expect(capped).toContain('width="60"');
  });

  it("uses given column widths and sizes the rest automatically", async () => {
    const xml = await part(toXlsx([["a", "b", "c", "d"]], { columnWidths: [10, null, 30] }), "xl/worksheets/sheet1.xml");
    expect(xml).toContain(
      '<cols><col min="1" max="1" width="10" customWidth="1"/><col min="2" max="2" width="6" customWidth="1"/>' +
        '<col min="3" max="3" width="30" customWidth="1"/><col min="4" max="4" width="6" customWidth="1"/></cols>',
    );
  });

  it("reuses shared strings", async () => {
    const strings = await part(toXlsx([["x", "x"], ["x", "y"]]), "xl/sharedStrings.xml");
    expect(strings).toContain('count="4" uniqueCount="2"');
  });

  it("cuts text longer than Excel allows", async () => {
    const strings = await part(toXlsx([["z".repeat(40000)]]), "xl/sharedStrings.xml");
    expect(strings).toContain(`<t>${"z".repeat(32767)}</t>`);
  });

  it("omits sharedStrings.xml when there is no text", () => {
    expect(partNames(toXlsx([[1, 2]]))).not.toContain("xl/sharedStrings.xml");
  });

  it("rejects bad input", () => {
    expect(() => toXlsx({})).toThrow(/at least one sheet/);
    expect(() => toXlsx("nope" as never)).toThrow(TypeError);
    expect(() => toXlsx({ A: "nope" } as never)).toThrow(/must be an array/);
  });

  it("writes the same bytes for the same input", () => {
    const rows = [{ a: 1, b: "x", c: new Date(2020, 0, 1) }];
    expect(toXlsx(rows)).toEqual(toXlsx(rows));
  });

  it("writes 50,000 rows x 5 columns quickly", () => {
    const rows = Array.from({ length: 50_000 }, (_, i) => ({
      id: i,
      name: `User ${i}`,
      email: `user${i}@example.com`,
      score: i * 1.5,
      active: i % 2 === 0,
    }));
    // Best of two runs, so a busy test machine doesn't cause a false failure.
    let best = Infinity;
    let file: Uint8Array = new Uint8Array(0);
    for (let run = 0; run < 2; run++) {
      const start = performance.now();
      file = toXlsx(rows);
      best = Math.min(best, performance.now() - start);
    }
    expect(file.length).toBeGreaterThan(1_000_000);
    expect(best).toBeLessThan(2000);
  }, 30_000);
});
