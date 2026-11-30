import { deflateRawSync } from "node:zlib";
import { describe, expect, it } from "vitest";
import { readXlsx, toObjects, toXlsx, toXlsxAsync } from "../src/index";
import { writeZip, type ZipInput } from "../src/zip";
import { partNames } from "./helpers";

const enc = new TextEncoder();

function canDeflateRaw(): boolean {
  try {
    new CompressionStream("deflate-raw" as CompressionFormat);
    return true;
  } catch {
    return false;
  }
}
const MAIN = "http://schemas.openxmlformats.org/spreadsheetml/2006/main";
const REL = "http://schemas.openxmlformats.org/officeDocument/2006/relationships";

/** Builds an .xlsx file by hand, as other programs might write it. */
function handmade(opts: {
  sheet: string;
  strings?: string;
  styles?: string;
  workbookPr?: string;
  compress?: boolean;
  prefix?: string;
}): Uint8Array {
  const files: Record<string, string> = {
    "[Content_Types].xml": `<?xml version="1.0"?><Types xmlns="http://schemas.openxmlformats.org/package/2006/content-types"/>`,
    "_rels/.rels": `<?xml version="1.0"?><Relationships xmlns="http://schemas.openxmlformats.org/package/2006/relationships"><Relationship Id="rId1" Type="${REL}/officeDocument" Target="/xl/workbook.xml"/></Relationships>`,
    "xl/workbook.xml": `<?xml version="1.0"?><workbook xmlns="${MAIN}" xmlns:r="${REL}">${opts.workbookPr ?? ""}<sheets><sheet name="Data &amp; more" sheetId="7" r:id="rId3"/></sheets></workbook>`,
    "xl/_rels/workbook.xml.rels": `<?xml version="1.0"?><Relationships xmlns="http://schemas.openxmlformats.org/package/2006/relationships"><Relationship Id="rId3" Type="${REL}/worksheet" Target="worksheets/data.xml"/><Relationship Id="rId4" Type="${REL}/sharedStrings" Target="sharedStrings.xml"/><Relationship Id="rId5" Type="${REL}/styles" Target="styles.xml"/></Relationships>`,
    "xl/worksheets/data.xml": opts.sheet,
  };
  if (opts.strings) files["xl/sharedStrings.xml"] = opts.strings;
  if (opts.styles) files["xl/styles.xml"] = opts.styles;
  const entries: ZipInput[] = Object.entries(files).map(([name, text]) => {
    const data = enc.encode(text);
    return opts.compress ? { name, data, deflated: new Uint8Array(deflateRawSync(data)) } : { name, data };
  });
  return writeZip(entries);
}

describe("readXlsx round trips", () => {
  it("reads back every cell type", async () => {
    const rows = [
      ["text", 42, -1.5, true, false, null, "end"],
      [0, 1e-7, 123456789.123, "", " padded ", "line1\nline2\r\nline3", "tab\there"],
    ];
    const book = await readXlsx(toXlsx(rows));
    expect(book.sheets).toHaveLength(1);
    expect(book.sheets[0]!.name).toBe("Sheet1");
    expect(book.sheets[0]!.rows).toEqual(rows);
  });

  it("keeps Unicode, emoji, Hindi text and special characters", async () => {
    const rows = [
      ["नमस्ते दुनिया", "😀🎉👨‍👩‍👧", "日本語", "Ünïcödé"],
      ['<tag a="1">', "Tom & Jerry", "it's", "_x0041_ stays"],
    ];
    const book = await readXlsx(toXlsx(rows));
    expect(book.sheets[0]!.rows).toEqual(rows);
  });

  it("reads back dates and date-times", async () => {
    const rows = [
      [new Date(2024, 0, 15), new Date(2024, 1, 29, 13, 30, 15), new Date(1999, 11, 31, 23, 59, 59, 500)],
      [new Date(1900, 0, 1), new Date(1900, 1, 28), new Date(1900, 2, 1)],
    ];
    const book = await readXlsx(toXlsx(rows));
    expect(book.sheets[0]!.rows).toEqual(rows);
  });

  it("reads back UTC dates", async () => {
    const rows = [[new Date("2024-06-30T18:45:00.000Z"), new Date("2024-06-30T00:00:00.000Z")]];
    const book = await readXlsx(toXlsx(rows, { utc: true }), { utc: true });
    expect(book.sheets[0]!.rows).toEqual(rows);
  });

  it("reads back several sheets with sanitized names", async () => {
    const book = await readXlsx(
      toXlsx({
        People: [{ name: "Asha", age: 31 }, { name: "Ravi" }],
        "Q1/Q2": [[1, 2], [3]],
        Empty: [],
      }),
    );
    expect(book.sheets.map((s) => s.name)).toEqual(["People", "Q1_Q2", "Empty"]);
    expect(book.sheets[0]!.rows).toEqual([
      ["name", "age"],
      ["Asha", 31],
      ["Ravi", null],
    ]);
    expect(book.sheets[1]!.rows).toEqual([
      [1, 2],
      [3, null],
    ]);
    expect(book.sheets[2]!.rows).toEqual([]);
  });

  it("fills gaps in sparse rows with null", async () => {
    const book = await readXlsx(toXlsx([[1, null, 3], [], [null, null, null, "x"]]));
    expect(book.sheets[0]!.rows).toEqual([
      [1, null, 3, null],
      [null, null, null, null],
      [null, null, null, "x"],
    ]);
  });

  it("returns cached formula values", async () => {
    const book = await readXlsx(
      toXlsx([[{ formula: "1+1", value: 2 }, { formula: "A1&\"x\"", value: "2x" }, { formula: "NOW()" }, { formula: "A1>1", value: true }]]),
    );
    expect(book.sheets[0]!.rows).toEqual([[2, "2x", null, true]]);
  });

  it("reads files written with compression", async () => {
    const rows = Array.from({ length: 500 }, (_, i) => ({ id: i, name: `Name ${i}`, when: new Date(2024, 0, 1 + (i % 28)) }));
    const compressed = await toXlsxAsync(rows);
    const stored = toXlsx(rows);
    // Older runtimes without CompressionStream("deflate-raw") get an uncompressed file.
    if (canDeflateRaw()) expect(compressed.length).toBeLessThan(stored.length / 3);
    const book = await readXlsx(compressed);
    expect(toObjects(book.sheets[0]!.rows)).toEqual(rows);
  });

  it("accepts an ArrayBuffer and a Node Buffer", async () => {
    const file = toXlsx([["a"]]);
    const copy = file.slice().buffer;
    expect((await readXlsx(copy)).sheets[0]!.rows).toEqual([["a"]]);
    expect((await readXlsx(Buffer.from(file))).sheets[0]!.rows).toEqual([["a"]]);
  });

  it("round-trips 50,000 rows", async () => {
    const rows = Array.from({ length: 50_000 }, (_, i) => [i, `User ${i}`, i % 3 === 0, i / 7, "same"]);
    const book = await readXlsx(toXlsx(rows));
    // JSON comparison: much faster than deep equality for 250,000 cells.
    expect(JSON.stringify(book.sheets[0]!.rows)).toBe(JSON.stringify(rows));
  }, 30_000);
});

describe("readXlsx with files from other programs", () => {
  const styles = `<styleSheet xmlns="${MAIN}">
    <numFmts count="3">
      <numFmt numFmtId="164" formatCode="dd/mm/yyyy;@"/>
      <numFmt numFmtId="165" formatCode="&quot;Total: &quot;0.00"/>
      <numFmt numFmtId="166" formatCode="[h]:mm"/>
    </numFmts>
    <cellStyleXfs count="1"><xf numFmtId="14"/></cellStyleXfs>
    <cellXfs count="6">
      <xf numFmtId="0"/>
      <xf numFmtId="14" applyNumberFormat="1"/>
      <xf numFmtId="164"/>
      <xf numFmtId="165"><alignment horizontal="left"/></xf>
      <xf numFmtId="166"/>
      <xf numFmtId="22"/>
    </cellXfs>
  </styleSheet>`;

  const strings = `<sst xmlns="${MAIN}" count="3" uniqueCount="3">
    <si><t>plain</t></si>
    <si><r><rPr><b/></rPr><t>rich </t></r><r><t xml:space="preserve">text</t></r><rPh sb="0" eb="1"><t>IGNORED</t></rPh></si>
    <si><t>a &amp; b &lt;c&gt; &#233;&#x1F600; line_x000D_break</t></si>
  </sst>`;

  const sheet = `<?xml version="1.0" encoding="UTF-8"?>
  <worksheet xmlns="${MAIN}"><dimension ref="A1:E5"/><cols><col min="1" max="1" width="9"/></cols>
  <sheetData>
    <row r="1"><c r="A1" t="s"><v>0</v></c><c r="C1" t="s"><v>1</v></c><c r="E1" t="s"><v>2</v></c></row>
    <row r="3" spans="1:5">
      <c r="A3" t="inlineStr"><is><t>inline</t></is></c>
      <c r="B3" t="b"><v>1</v></c>
      <c r="C3" t="e"><v>#DIV/0!</v></c>
      <c r="D3"><f>SUM(1,2)</f><v>3</v></c>
      <c r="E3" t="str"><f>"a"&amp;"b"</f><v>ab</v></c>
    </row>
    <row r="4">
      <c r="A4" s="1"><v>45306</v></c>
      <c r="B4" s="2"><v>45307</v></c>
      <c r="C4" s="3"><v>12.5</v></c>
      <c r="D4" s="4"><v>1.5</v></c>
      <c r="E4" s="5"><v>45306.75</v></c>
    </row>
    <row r="5"><c r="B5" s="0"/><c r="C5"><v>7</v></c></row>
    <row r="9"><c r="A9" s="1"/></row>
  </sheetData><mergeCells count="1"><mergeCell ref="A1:B1"/></mergeCells></worksheet>`;

  it("reads shared, rich and inline strings, errors, formulas, dates and gaps", async () => {
    for (const compress of [false, true]) {
      const book = await readXlsx(handmade({ sheet, strings, styles, compress }));
      expect(book.sheets).toHaveLength(1);
      expect(book.sheets[0]!.name).toBe("Data & more");
      expect(book.sheets[0]!.rows).toEqual([
        ["plain", null, "rich text", null, "a & b <c> é😀 line\rbreak"],
        [null, null, null, null, null],
        ["inline", true, "#DIV/0!", 3, "ab"],
        [new Date(2024, 0, 15), new Date(2024, 0, 16), 12.5, 1.5, new Date(2024, 0, 15, 18)],
        [null, null, 7, null, null],
      ]);
    }
  });

  it("reads cells without references and with namespace prefixes", async () => {
    const prefixed = `<x:worksheet xmlns:x="${MAIN}"><x:sheetData>
      <x:row><x:c t="inlineStr"><x:is><x:t>one</x:t></x:is></x:c><x:c><x:v>2</x:v></x:c></x:row>
      <x:row><x:c><x:v>3</x:v></x:c></x:row>
    </x:sheetData></x:worksheet>`;
    const book = await readXlsx(handmade({ sheet: prefixed }));
    expect(book.sheets[0]!.rows).toEqual([
      ["one", 2],
      [3, null],
    ]);
  });

  it("uses the 1904 date system when the workbook says so", async () => {
    const s = `<worksheet xmlns="${MAIN}"><sheetData><row r="1"><c r="A1" s="1"><v>0</v></c><c r="B1" s="1"><v>43844</v></c></row></sheetData></worksheet>`;
    const book = await readXlsx(handmade({ sheet: s, styles, workbookPr: '<workbookPr date1904="1"/>' }));
    expect(book.sheets[0]!.rows).toEqual([[new Date(1904, 0, 1), new Date(2024, 0, 15)]]);
  });
});

describe("readXlsx errors", () => {
  it("rejects data that is not a ZIP file", async () => {
    await expect(readXlsx(enc.encode("name,age\nAsha,31\n"))).rejects.toThrow(/not a valid \.xlsx file/);
    await expect(readXlsx(new Uint8Array(0))).rejects.toThrow(/not a valid \.xlsx file/);
    await expect(readXlsx("hello" as never)).rejects.toThrow(TypeError);
  });

  it("rejects a ZIP file without a workbook", async () => {
    const zip = writeZip([{ name: "hello.txt", data: enc.encode("hi") }]);
    await expect(readXlsx(zip)).rejects.toThrow(/no workbook/);
  });

  it("rejects a corrupted file", async () => {
    const file = toXlsx([["hello world"]]);
    const names = partNames(file);
    expect(names).toContain("xl/sharedStrings.xml");
    const broken = file.slice();
    const text = new TextDecoder("latin1").decode(broken);
    const at = text.indexOf("hello world");
    broken[at] = "j".charCodeAt(0);
    await expect(readXlsx(broken)).rejects.toThrow(/checksum mismatch/);
  });
});

describe("toObjects", () => {
  it("uses the first row as keys", () => {
    expect(
      toObjects([
        ["name", "age"],
        ["Asha", 31],
        ["Ravi", null],
      ]),
    ).toEqual([
      { name: "Asha", age: 31 },
      { name: "Ravi", age: null },
    ]);
  });

  it("names empty and repeated headers, and skips empty rows", () => {
    expect(
      toObjects([
        ["id", null, "id", "id_2"],
        [1, 2, 3, 4, 5],
        [null, null, null, null],
        ["", null],
      ]),
    ).toEqual([{ id: 1, Column2: 2, id_2: 3, id_2_2: 4, Column5: 5 }]);
  });

  it("returns an empty list for no rows", () => {
    expect(toObjects([])).toEqual([]);
    expect(toObjects([["a"]])).toEqual([]);
  });
});
