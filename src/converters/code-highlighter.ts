export type TokenKind =
  | "plain"
  | "keyword"
  | "string"
  | "comment"
  | "number"
  | "type"
  | "operator";

export interface CodeToken {
  text: string;
  kind: TokenKind;
}

export interface CodeThemePalette {
  backgroundHex: string;
  headerBgHex: string;
  headerTextHex: string;
  borderHex: string;
  plainHex: string;
  keywordHex: string;
  stringHex: string;
  commentHex: string;
  numberHex: string;
  typeHex: string;
  operatorHex: string;
}

export const LIGHT_CODE_PALETTE: CodeThemePalette = {
  backgroundHex: "F6F8FA",
  headerBgHex: "EAEEF2",
  headerTextHex: "57606A",
  borderHex: "D0D7DE",
  plainHex: "1F2328",
  keywordHex: "CF222E",
  stringHex: "0A3069",
  commentHex: "6E7781",
  numberHex: "0550AE",
  typeHex: "8250DF",
  operatorHex: "24292F",
};

export const DARK_CODE_PALETTE: CodeThemePalette = {
  backgroundHex: "1E222A",
  headerBgHex: "161920",
  headerTextHex: "9CA3AF",
  borderHex: "30363D",
  plainHex: "E6EDF3",
  keywordHex: "FF7B72",
  stringHex: "A5D6FF",
  commentHex: "8B949E",
  numberHex: "79C0FF",
  typeHex: "D2A8FF",
  operatorHex: "C9D1D9",
};

const KEYWORDS = new Set([
  "const",
  "let",
  "var",
  "function",
  "return",
  "if",
  "else",
  "elif",
  "for",
  "while",
  "do",
  "switch",
  "case",
  "break",
  "continue",
  "default",
  "try",
  "catch",
  "finally",
  "throw",
  "raise",
  "except",
  "import",
  "from",
  "export",
  "as",
  "async",
  "await",
  "class",
  "interface",
  "type",
  "enum",
  "struct",
  "impl",
  "fn",
  "def",
  "lambda",
  "yield",
  "new",
  "this",
  "self",
  "super",
  "extends",
  "implements",
  "public",
  "private",
  "protected",
  "static",
  "readonly",
  "final",
  "true",
  "false",
  "null",
  "None",
  "True",
  "False",
  "undefined",
  "in",
  "of",
  "is",
  "not",
  "and",
  "or",
  "SELECT",
  "FROM",
  "WHERE",
  "INSERT",
  "UPDATE",
  "DELETE",
  "JOIN",
  "LEFT",
  "RIGHT",
  "INNER",
  "GROUP",
  "ORDER",
  "BY",
  "HAVING",
  "CREATE",
  "TABLE",
  "ALTER",
  "DROP",
  "VALUES",
  "INTO",
  "AS",
  "ON",
  "AND",
  "OR",
  "NOT",
  "NULL",
]);

const TYPES = new Set([
  "string",
  "number",
  "boolean",
  "void",
  "any",
  "unknown",
  "never",
  "int",
  "float",
  "double",
  "char",
  "bool",
  "str",
  "list",
  "dict",
  "set",
  "tuple",
  "Promise",
  "Array",
  "Map",
  "Set",
  "Record",
  "Option",
  "Result",
  "Vec",
  "String",
  "i32",
  "i64",
  "u32",
  "u64",
  "usize",
  "f64",
]);

function usesHashComments(lang: string): boolean {
  return /^(py|python|bash|sh|zsh|yaml|yml|toml|ruby|rb|r|perl|powershell|ps1)$/i.test(lang);
}

function usesDashComments(lang: string): boolean {
  return /^(sql|lua|haskell|hs)$/i.test(lang);
}

/**
 * Tokenizes a single line of code cleanly without altering any whitespace or characters.
 */
export function tokenizeCodeLine(line: string, language: string): CodeToken[] {
  if (!line) return [];

  const tokens: CodeToken[] = [];
  const hashComment = usesHashComments(language);
  const dashComment = usesDashComments(language);

  let i = 0;
  while (i < line.length) {
    // Line comments
    if (
      (line[i] === "/" && line[i + 1] === "/") ||
      (hashComment && line[i] === "#") ||
      (dashComment && line[i] === "-" && line[i + 1] === "-")
    ) {
      tokens.push({ text: line.slice(i), kind: "comment" });
      break;
    }

    // Block comment fragment on same line
    if (line[i] === "/" && line[i + 1] === "*") {
      const end = line.indexOf("*/", i + 2);
      const stop = end >= 0 ? end + 2 : line.length;
      tokens.push({ text: line.slice(i, stop), kind: "comment" });
      i = stop;
      continue;
    }

    // Strings ("...", '...', `...`)
    if (line[i] === '"' || line[i] === "'" || line[i] === "`") {
      const quote = line[i];
      let j = i + 1;
      while (j < line.length) {
        if (line[j] === "\\" && j + 1 < line.length) {
          j += 2;
          continue;
        }
        if (line[j] === quote) {
          j++;
          break;
        }
        j++;
      }
      tokens.push({ text: line.slice(i, j), kind: "string" });
      i = j;
      continue;
    }

    // Numbers
    if (/[0-9]/.test(line[i]) && (i === 0 || !/[a-zA-Z0-9_]/.test(line[i - 1]))) {
      const m = line.slice(i).match(/^(?:0x[0-9a-fA-F]+|0b[01]+|\d+(?:\.\d+)?(?:[eE][+-]?\d+)?)/);
      if (m) {
        tokens.push({ text: m[0], kind: "number" });
        i += m[0].length;
        continue;
      }
    }

    // Identifiers / keywords / types
    if (/[a-zA-Z_$]/.test(line[i])) {
      const m = line.slice(i).match(/^[a-zA-Z_$][a-zA-Z0-9_$]*/);
      if (m) {
        const word = m[0];
        let kind: TokenKind = "plain";
        if (KEYWORDS.has(word)) kind = "keyword";
        else if (TYPES.has(word)) kind = "type";
        else if (/^[A-Z][a-zA-Z0-9_]*$/.test(word)) kind = "type";
        tokens.push({ text: word, kind });
        i += word.length;
        continue;
      }
    }

    // Whitespace run (kept verbatim!)
    if (/\s/.test(line[i])) {
      const m = line.slice(i).match(/^\s+/);
      if (m) {
        tokens.push({ text: m[0], kind: "plain" });
        i += m[0].length;
        continue;
      }
    }

    // Operators / punctuation
    const m = line.slice(i).match(/^[^\sa-zA-Z0-9_$"'`]+/);
    if (m) {
      tokens.push({ text: m[0], kind: "operator" });
      i += m[0].length;
      continue;
    }

    tokens.push({ text: line[i], kind: "plain" });
    i++;
  }

  return tokens;
}
