import { readZipDirectory, readZipEntry } from "../src/zip";

/** Returns the text of one part inside an .xlsx file. */
export async function part(file: Uint8Array, name: string): Promise<string> {
  const entry = readZipDirectory(file).get(name.toLowerCase());
  if (!entry) throw new Error(`missing part ${name}`);
  return new TextDecoder().decode(await readZipEntry(file, entry));
}

/** Lists the part names inside an .xlsx file. */
export function partNames(file: Uint8Array): string[] {
  return [...readZipDirectory(file).values()].map((e) => e.name);
}
