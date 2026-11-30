// Small XML helpers: escaping for output and decoding for input.

/**
 * Removes characters that XML 1.0 does not allow: control characters below
 * U+0020 (except tab, line feed and carriage return), U+FFFE, U+FFFF and
 * unpaired surrogates. Returns the input unchanged when it is already clean.
 */
export function cleanXmlText(s: string): string {
  let out: string | null = null;
  let last = 0;
  for (let i = 0; i < s.length; i++) {
    const c = s.charCodeAt(i);
    let bad = false;
    if (c < 0x20) {
      bad = c !== 0x09 && c !== 0x0a && c !== 0x0d;
    } else if (c >= 0xd800 && c <= 0xdfff) {
      if (c <= 0xdbff) {
        const next = s.charCodeAt(i + 1);
        if (next >= 0xdc00 && next <= 0xdfff) {
          i++;
          continue;
        }
      }
      bad = true;
    } else if (c === 0xfffe || c === 0xffff) {
      bad = true;
    }
    if (bad) {
      out = (out ?? "") + s.slice(last, i);
      last = i + 1;
    }
  }
  return out === null ? s : out + s.slice(last);
}

/** Removes every control character below U+0020, including tab and newlines. */
export function stripControls(s: string): string {
  let out = "";
  for (let i = 0; i < s.length; i++) {
    if (s.charCodeAt(i) >= 0x20) out += s[i];
  }
  return out;
}

const ESCAPES: Record<string, string> = {
  "&": "&amp;",
  "<": "&lt;",
  ">": "&gt;",
  '"': "&quot;",
  "\r": "&#13;",
};
const ESCAPE_RE = /[&<>"\r]/g;
const NEEDS_ESCAPE = /[&<>"\r]/;

/** Escapes text for use in XML content or a double-quoted attribute. */
export function escapeXml(s: string): string {
  const clean = cleanXmlText(s);
  return NEEDS_ESCAPE.test(clean) ? clean.replace(ESCAPE_RE, (ch) => ESCAPES[ch] ?? ch) : clean;
}

// Excel reads "_xHHHH_" in strings as an escaped character. A literal match
// is protected by escaping its underscore as "_x005F_".
const EXCEL_ESCAPE_RE = /_x[0-9A-Fa-f]{4}_/g;
const EXCEL_UNESCAPE_RE = /_x([0-9A-Fa-f]{4})_/g;

/** Escapes a cell string: XML escaping plus protection of "_xHHHH_" text. */
export function escapeCellText(s: string): string {
  const protectedText = s.indexOf("_x") === -1 ? s : s.replace(EXCEL_ESCAPE_RE, "_x005F$&");
  return escapeXml(protectedText);
}

/** Decodes Excel "_xHHHH_" escapes in a cell string. */
export function unescapeCellText(s: string): string {
  if (s.indexOf("_x") === -1) return s;
  return s.replace(EXCEL_UNESCAPE_RE, (_m, hex: string) => String.fromCharCode(parseInt(hex, 16)));
}

const NAMED: Record<string, string> = { amp: "&", lt: "<", gt: ">", quot: '"', apos: "'" };
const ENTITY_RE = /&(?:#([0-9]{1,7})|#[xX]([0-9a-fA-F]{1,6})|(amp|lt|gt|quot|apos));/g;

/** Decodes XML entities and normalizes raw line breaks the way XML parsers do. */
export function decodeXml(s: string): string {
  let text = s;
  if (text.indexOf("\r") !== -1) text = text.replace(/\r\n?/g, "\n");
  if (text.indexOf("&") === -1) return text;
  return text.replace(ENTITY_RE, (match, dec?: string, hex?: string, name?: string) => {
    if (name) return NAMED[name] ?? match;
    const cp = dec !== undefined ? parseInt(dec, 10) : parseInt(hex ?? "", 16);
    return cp >= 0 && cp <= 0x10ffff ? String.fromCodePoint(cp) : match;
  });
}

const attrCache = new Map<string, RegExp>();

/**
 * Reads an attribute from the attribute text of a start tag. `name` may be a
 * regex fragment, such as `(?:[\w.-]+:)?id` for a prefixed attribute.
 */
export function getAttr(attrs: string, name: string): string | undefined {
  let re = attrCache.get(name);
  if (!re) {
    re = new RegExp(`(?:^|\\s)${name}\\s*=\\s*(?:"([^"]*)"|'([^']*)')`);
    attrCache.set(name, re);
  }
  const m = re.exec(attrs);
  if (!m) return undefined;
  return decodeXml(m[1] ?? m[2] ?? "");
}

const P = "(?:[\\w.-]+:)?"; // optional namespace prefix

/** Global regex that finds `<name ...>` start tags (any prefix). Group 1: attributes. */
export function startTagRe(name: string): RegExp {
  return new RegExp(`<${P}${name}\\b([^>]*)>`, "g");
}

/** Global regex that finds `<name>...</name>` elements. Group 1: inner XML (undefined when empty). */
export function elementRe(name: string): RegExp {
  return new RegExp(`<${P}${name}\\b[^>]*?(?:\\/>|>([\\s\\S]*?)<\\/${P}${name}>)`, "g");
}

const T_RE = elementRe("t");
const RPH_RE = elementRe("rPh");

/** Joins the text of all `<t>` runs in a string item, skipping phonetic runs. */
export function richText(xml: string): string {
  const source = xml.indexOf("rPh") === -1 ? xml : xml.replace(RPH_RE, "");
  let text = "";
  T_RE.lastIndex = 0;
  let m: RegExpExecArray | null;
  while ((m = T_RE.exec(source)) !== null) {
    if (m[1]) text += m[1];
  }
  return unescapeCellText(decodeXml(text));
}
