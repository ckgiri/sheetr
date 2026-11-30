import { describe, expect, it } from "vitest";
import { readXlsx, toXlsx, type CellStyle } from "../src/index";
import { formattedWidth, NUMBER_FORMATS } from "../src/styles";
import { part } from "./helpers";

const sheetXml = (file: Uint8Array) => part(file, "xl/worksheets/sheet1.xml");
const stylesXml = (file: Uint8Array) => part(file, "xl/styles.xml");

/** The `<xf>` elements inside cellXfs. */
function cellXfs(styles: string): string[] {
  const section = /<cellXfs count="(\d+)">([\s\S]*?)<\/cellXfs>/.exec(styles)!;
  const list = section[2]!.match(/<xf [^>]*?(?:\/>|>[\s\S]*?<\/xf>)/g) ?? [];
  expect(Number(section[1])).toBe(list.length);
  return list;
}

function count(styles: string, tag: string): number {
  const m = new RegExp(`<${tag} count="(\\d+)">([\\s\\S]*?)</${tag}>`).exec(styles)!;
  const inner = tag.slice(0, -1);
  const found = m[2]!.match(new RegExp(`<${inner}[ >/]`, "g"))?.length ?? 0;
  expect(Number(m[1])).toBe(found);
  return found;
}

/** The style index of a cell, such as "B2". */
function styleOf(xml: string, ref: string): number {
  const m = new RegExp(`<c r="${ref}"(?: s="(\\d+)")?`).exec(xml);
  if (!m) throw new Error(`no cell ${ref}`);
  return Number(m[1] ?? 0);
}

describe("cell styles", () => {
  it("keeps plain files the same as before", async () => {
    const styles = await stylesXml(toXlsx([{ a: 1, d: new Date(2024, 0, 1) }]));
    expect(cellXfs(styles)).toEqual([
      '<xf numFmtId="0" fontId="0" fillId="0" borderId="0" xfId="0"/>',
      '<xf numFmtId="0" fontId="1" fillId="0" borderId="0" xfId="0" applyFont="1"/>',
      '<xf numFmtId="164" fontId="0" fillId="0" borderId="0" xfId="0" applyNumberFormat="1"/>',
      '<xf numFmtId="165" fontId="0" fillId="0" borderId="0" xfId="0" applyNumberFormat="1"/>',
      '<xf numFmtId="164" fontId="1" fillId="0" borderId="0" xfId="0" applyFont="1" applyNumberFormat="1"/>',
      '<xf numFmtId="165" fontId="1" fillId="0" borderId="0" xfId="0" applyFont="1" applyNumberFormat="1"/>',
    ]);
    expect(count(styles, "fonts")).toBe(2);
    expect(count(styles, "fills")).toBe(2);
    expect(count(styles, "borders")).toBe(1);
  });

  it("writes fonts, fills, borders and alignment", async () => {
    const style: CellStyle = {
      bold: true,
      italic: true,
      underline: true,
      strike: true,
      color: "#1a7f37",
      fill: "#FFF",
      fontSize: 14,
      font: "Arial",
      align: "center",
      valign: "middle",
      wrap: true,
      border: { style: "medium", color: "#888888" },
    };
    const file = toXlsx([[{ value: "Hi", style }]]);
    const styles = await stylesXml(file);
    expect(styles).toContain('<font><b/><i/><strike/><u/><sz val="14"/><color rgb="FF1A7F37"/><name val="Arial"/></font>');
    expect(styles).toContain('<fill><patternFill patternType="solid"><fgColor rgb="FFFFFFFF"/><bgColor indexed="64"/></patternFill></fill>');
    expect(styles).toContain(
      '<border><left style="medium"><color rgb="FF888888"/></left><right style="medium"><color rgb="FF888888"/></right>' +
        '<top style="medium"><color rgb="FF888888"/></top><bottom style="medium"><color rgb="FF888888"/></bottom><diagonal/></border>',
    );
    const xf = cellXfs(styles)[styleOf(await sheetXml(file), "A1")]!;
    expect(xf).toBe(
      '<xf numFmtId="0" fontId="2" fillId="2" borderId="1" xfId="0" applyFont="1" applyFill="1" applyBorder="1" applyAlignment="1">' +
        '<alignment horizontal="center" vertical="center" wrapText="1"/></xf>',
    );
  });

  it("writes borders in every form", async () => {
    const borders = [true, "thick", { bottom: true }, { top: "thin", bottom: "thick" }, { left: true, style: "medium" }] as const;
    const file = toXlsx([borders.map((border) => ({ value: 1, style: { border } }))]);
    const styles = await stylesXml(file);
    expect(styles).toContain('<border><left style="thin"/><right style="thin"/><top style="thin"/><bottom style="thin"/><diagonal/></border>');
    expect(styles).toContain('<border><left style="thick"/><right style="thick"/><top style="thick"/><bottom style="thick"/><diagonal/></border>');
    expect(styles).toContain('<border><left/><right/><top/><bottom style="thin"/><diagonal/></border>');
    expect(styles).toContain('<border><left/><right/><top style="thin"/><bottom style="thick"/><diagonal/></border>');
    expect(styles).toContain('<border><left style="medium"/><right/><top/><bottom/><diagonal/></border>');
    expect(count(styles, "borders")).toBe(6);
  });

  it("writes each font, fill, border and cell format once", async () => {
    const rows = Array.from({ length: 300 }, (_, i) => [
      { value: i, style: { bold: true, fill: "#eeeeee" } },
      { value: i, style: { bold: true, fill: "#EEE" } },
      { value: i, style: { border: true, fill: "#eeeeee" } },
      { value: i, style: { numFmt: "#,##0.00", border: "thin" } },
    ]);
    const styles = await stylesXml(toXlsx(rows));
    expect(count(styles, "fonts")).toBe(2);
    expect(count(styles, "fills")).toBe(3);
    expect(count(styles, "borders")).toBe(2);
    expect(cellXfs(styles)).toHaveLength(6 + 3);
    expect(new Set(cellXfs(styles)).size).toBe(cellXfs(styles).length);
  });

  it("styles empty cells, formulas, booleans and dates", async () => {
    const file = toXlsx([
      [
        { style: { fill: "#ff0000" } },
        { formula: "1+1", value: 2, style: { bold: true } },
        { value: true, style: { italic: true } },
        { value: new Date(2024, 0, 2), style: { bold: true } },
        { value: new Date(2024, 0, 2, 10, 30), style: { bold: true } },
        { value: null },
      ],
    ]);
    const xml = await sheetXml(file);
    expect(xml).toMatch(/<c r="A1" s="\d+"\/>/);
    expect(xml).toMatch(/<c r="B1" s="1"><f>1\+1<\/f><v>2<\/v><\/c>/);
    expect(xml).toMatch(/<c r="C1" s="\d+" t="b"><v>1<\/v><\/c>/);
    expect(styleOf(xml, "D1")).toBe(4);
    expect(styleOf(xml, "E1")).toBe(5);
    expect(xml).not.toContain('r="F1"');
  });

  it("keeps objects that are not cells as JSON text", async () => {
    const book = await readXlsx(toXlsx([[{ value: 1, other: 2 }, {}]]));
    expect(book.sheets[0]!.rows).toEqual([['{"value":1,"other":2}', "{}"]]);
  });

  it("round-trips styled values", async () => {
    const d = new Date(2024, 4, 6);
    const rows = [
      [{ value: "Name", style: { bold: true } }, { value: 12.5, style: { numFmt: "inr" } }, { value: d, style: { numFmt: "dd-mm-yyyy" } }],
      [{ value: "=not a formula", style: { italic: true } }, { value: 0.25, style: { numFmt: "0%" } }, { value: null, style: { fill: "#eee" } }],
    ];
    const book = await readXlsx(toXlsx(rows));
    expect(book.sheets[0]!.rows).toEqual([
      ["Name", 12.5, d],
      ["=not a formula", 0.25, null],
    ]);
  });

  it("rejects bad styles", () => {
    const bad: unknown[] = [
      { color: "green" },
      { color: "#12345" },
      { fill: 123 },
      { fontSize: 0 },
      { fontSize: 1000 },
      { font: "" },
      { font: "x".repeat(32) },
      { align: "middle" },
      { valign: "center" },
      { border: "dotted" },
      { border: { top: "double" } },
      { border: { color: "red" } },
      { numFmt: 5 },
      { numFmt: '"open' },
      { numFmt: "[Red0" },
      { numFmt: "0;0;0;0;0" },
      { numFmt: "" },
    ];
    for (const style of bad) {
      expect(() => toXlsx([[{ value: 1, style: style as CellStyle }]]), JSON.stringify(style)).toThrow(TypeError);
    }
  });
});

describe("number formats", () => {
  it("uses built-in ids, presets and custom ids from 164", async () => {
    const formats = ["integer", "decimal", "percent", "0.00%", "@", "date", "datetime", "inr", "usd", "eur", "#,##0.000", "dd-mm-yyyy", "inr"];
    const file = toXlsx([formats.map((numFmt) => ({ value: 1234.5, style: { numFmt } }))]);
    const styles = await stylesXml(file);
    const xfs = cellXfs(styles);
    const xml = await sheetXml(file);
    const ids = formats.map((_, i) => Number(/numFmtId="(\d+)"/.exec(xfs[styleOf(xml, `${String.fromCharCode(65 + i)}1`)]!)![1]));
    expect(ids).toEqual([3, 4, 9, 10, 49, 164, 165, 166, 167, 168, 169, 170, 166]);
    expect(styles).toContain('<numFmts count="7">');
    expect(styles).toContain('<numFmt numFmtId="170" formatCode="dd-mm-yyyy"/>');
    expect(styles).toContain('<numFmt numFmtId="167" formatCode="&quot;$&quot;#,##0.00"/>');
    const rupee = String.fromCodePoint(0x20b9);
    expect(NUMBER_FORMATS.inr).toContain(rupee);
    expect(styles).toContain(`[&gt;=10000000]&quot;${rupee}&quot;##\\,##\\,##\\,##0.00;`);
    expect(styles).toContain(`&quot;${String.fromCodePoint(0x20ac)}&quot;#,##0.00`);
  });

  it("applies columnFormats by position or by header name", async () => {
    const rows = [
      { item: "Pen", price: 20, share: 0.25, when: new Date(2024, 0, 2) },
      { item: "Book", price: 1234567.5, share: 0.75, when: new Date(2024, 0, 3) },
    ];
    const named = toXlsx(rows, { columnFormats: { price: "inr", share: "percent", when: "dd-mm-yyyy", missing: "usd" } });
    const byPosition = toXlsx(rows, { columnFormats: [null, "inr", "percent", "dd-mm-yyyy"] });
    for (const file of [named, byPosition]) {
      const xml = await sheetXml(file);
      const xfs = cellXfs(await stylesXml(file));
      expect(styleOf(xml, "B1")).toBe(1); // the header stays bold
      expect(xfs[styleOf(xml, "B2")]).toContain('numFmtId="166"');
      expect(xfs[styleOf(xml, "B3")]).toContain('numFmtId="166"');
      expect(xfs[styleOf(xml, "C2")]).toContain('numFmtId="9"');
      expect(xfs[styleOf(xml, "D2")]).toContain('numFmtId="167"');
      expect(styleOf(xml, "A2")).toBe(0);
      const book = await readXlsx(file);
      expect(book.sheets[0]!.rows[2]).toEqual(["Book", 1234567.5, 0.75, new Date(2024, 0, 3)]);
    }
  });

  it("widens columns for formatted numbers", async () => {
    const xml = await sheetXml(toXlsx([[{ value: 12345678.5, style: { numFmt: "inr" } }]]));
    const width = Number(/<col min="1" max="1" width="(\d+)"/.exec(xml)![1]);
    expect(width).toBeGreaterThanOrEqual("12,345,678.50".length + 2);
  });

  it("estimates formatted widths, including formula results", async () => {
    // The estimate reads the first section, so it may be a character wide; never narrow.
    expect(formattedWidth(1234567.5, NUMBER_FORMATS.inr)).toBeGreaterThanOrEqual("x12,34,567.50".length);
    expect(formattedWidth(1234567.5, NUMBER_FORMATS.inr)).toBeLessThanOrEqual("x12,34,567.50".length + 1);
    expect(formattedWidth(1234567.5, "#,##0.00")).toBe("1,234,567.50".length);
    expect(formattedWidth(0.1 + 0.2, "0.00")).toBe(4);
    expect(formattedWidth(0.256, "0%")).toBe(3);
    const xml = await sheetXml(toXlsx([[{ formula: "SUM(1,2)", value: 13579995.65, style: { numFmt: "inr" } }]]));
    expect(xml).toContain('<col min="1" max="1" width="17" customWidth="1"/>');
  });
});

describe("header and column styles", () => {
  it("adds headerStyle on top of bold", async () => {
    const file = toXlsx([{ a: 1, b: 2 }], { headerStyle: { fill: "#1a7f37", color: "#ffffff" } });
    const xml = await sheetXml(file);
    const xf = cellXfs(await stylesXml(file))[styleOf(xml, "A1")]!;
    expect(xf).toContain('fontId="2"');
    expect(await stylesXml(file)).toContain('<font><b/><sz val="11"/><color rgb="FFFFFFFF"/><name val="Calibri"/><family val="2"/></font>');
    expect(styleOf(xml, "B1")).toBe(styleOf(xml, "A1"));
    expect(styleOf(xml, "A2")).toBe(0);
  });

  it("styles the first array row when headerStyle is set, and can turn bold off", async () => {
    const xml = await sheetXml(toXlsx([["A"], [1]], { headerStyle: { bold: false, italic: true } }));
    expect(styleOf(xml, "A1")).toBeGreaterThan(5);
    expect(styleOf(xml, "A2")).toBe(0);
  });

  it("merges column styles with cell styles", async () => {
    const file = toXlsx(
      [
        ["Name", "Amount"],
        ["Pen", { value: 20, style: { bold: true } }],
        ["Book", 30],
      ],
      { header: true, columnStyles: { Amount: { fill: "#eeeeee", numFmt: "integer" } }, columnFormats: [null, "decimal"] },
    );
    const xml = await sheetXml(file);
    const xfs = cellXfs(await stylesXml(file));
    expect(xfs[styleOf(xml, "B2")]).toMatch(/numFmtId="4" fontId="1" fillId="2"/);
    expect(xfs[styleOf(xml, "B3")]).toMatch(/numFmtId="4" fontId="0" fillId="2"/);
    expect(styleOf(xml, "B1")).toBe(1);
  });
});
