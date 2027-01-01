import type { ScriptOption } from "./scriptGenerators";

export interface HighlightedToken {
  text: string;
  color?: string;
}

const colors = {
  blue: "#0000ff",
  green: "#008000",
  red: "#ff0000",
  fuchsia: "#ff00ff",
  gray: "#808080",
  black: "#000000",
};

const sqlKeywords = [
  "END",
  "XACT_ABORT",
  "BEGIN",
  "DELETE",
  "ROLLBACK",
  "COMMIT",
  "CREATE",
  "TABLE",
  "TRAN",
  "TRANSACTION",
  "OUTPUT",
  "USING",
  "BY",
  "TARGET",
  "WITH",
  "AS",
  "VALUES",
  "MERGE",
  "ON",
  "WHEN",
  "THEN",
  "UNION",
  "UPDATE",
  "SET",
  "WHERE",
  "GO",
  "APPEND",
  "INSERT",
  "INTO",
  "TRUNCATE",
  "REMOVE",
  "SELECT",
  "FROM",
  "TYPE",
  "FOLDER",
  "CABINET",
  "ORDER BY",
  "DESC",
  "ASC",
  "GROUP BY",
  "ALTER",
  "ADD",
  "DROP",
  "GROUP",
  "PRIMARY",
  "KEY",
  "IDENTITY",
  "IF",
];

const sqlObjects = ["OBJECTS", "objects", "SYS", "sys"];
const sqlFunctions = [
  "@@SERVERNAME",
  "DB_NAME",
  "$action",
  "object_id",
  "OBJECT_ID",
  "UPPER",
  "LOWER",
  "SUBSTR",
  "COUNT",
  "MIN",
  "MAX",
  "AVG",
  "SUM",
  "DATEDIFF",
  "DATEADD",
  "DATEFLOOR",
  "DATETOSTRING",
  "ID",
  "max",
  "MFILE_URL",
];
const sqlOperators = [
  "SOURCE",
  "MATCHED",
  "+",
  "-",
  ">",
  "<",
  "&",
  "|",
  "*",
  "**",
  "!",
  "=",
  "AND",
  "OR",
  "SOME",
  "ALL",
  "ANY",
  "LIKE",
  "NOT",
  "NULL",
  "NULLDATE",
  "NULLSTRING",
  "NULLINT",
  "IN",
  "EXISTS",
];

const dqlKeywords = [
  "UNION",
  "UPDATE",
  "SET",
  "WHERE",
  "GO",
  "APPEND",
  "INSERT",
  "INTO",
  "TRUNCATE",
  "REMOVE",
  "SELECT",
  "FROM",
  "TYPE",
  "FOLDER",
  "CABINET",
  "ORDER BY",
  "DESC",
  "ASC",
  "GROUP BY",
  "ALTER",
  "ADD",
  "DROP",
  "GROUP",
];
const dqlObjects = ["OBJECTS", "objects"];
const dqlFunctions = [
  "UPPER",
  "LOWER",
  "SUBSTR",
  "COUNT",
  "MIN",
  "MAX",
  "AVG",
  "SUM",
  "DATEDIFF",
  "DATEADD",
  "DATEFLOOR",
  "DATETOSTRING",
  "ID",
  "MFILE_URL",
];
const dqlOperators = [
  "+",
  "-",
  ">",
  "<",
  "&",
  "|",
  "*",
  "**",
  "!",
  "=",
  "AND",
  "OR",
  "SOME",
  "ALL",
  "ANY",
  "LIKE",
  "NOT",
  "NULL",
  "NULLDATE",
  "NULLSTRING",
  "NULLINT",
  "IN",
  "EXISTS",
];

const daxKeywords = [
  "DEFINE",
  "EVALUATE",
  "MEASURE",
  "VAR",
  "RETURN",
  "ORDER BY",
  "START AT",
  "ASC",
  "DESC",
  "TABLE",
  "COLUMN",
  "MPARAMETER",
  "FUNCTION",
];
const daxTypes = ["INTEGER", "DOUBLE", "CURRENCY", "DATETIME", "BOOLEAN", "STRING"];
const daxFunctions = [
  "DATATABLE",
  "ROW",
  "SELECTCOLUMNS",
  "ADDCOLUMNS",
  "SUMMARIZE",
  "SUMMARIZECOLUMNS",
  "CALCULATE",
  "CALCULATETABLE",
  "FILTER",
  "ALL",
  "ALLEXCEPT",
  "ALLSELECTED",
  "REMOVEFILTERS",
  "KEEPFILTERS",
  "VALUES",
  "DISTINCT",
  "RELATED",
  "RELATEDTABLE",
  "USERELATIONSHIP",
  "CROSSFILTER",
  "COUNT",
  "COUNTA",
  "COUNTAX",
  "COUNTBLANK",
  "COUNTROWS",
  "DISTINCTCOUNT",
  "SUM",
  "SUMX",
  "AVERAGE",
  "AVERAGEX",
  "MIN",
  "MAX",
  "MINX",
  "MAXX",
  "DIVIDE",
  "IF",
  "IFERROR",
  "SWITCH",
  "AND",
  "OR",
  "NOT",
  "COALESCE",
  "ISBLANK",
  "ISERROR",
  "ISNUMBER",
  "ISTEXT",
  "CONTAINS",
  "CONTAINSROW",
  "TREATAS",
  "LOOKUPVALUE",
  "PATH",
  "PATHITEM",
  "DATE",
  "DATEDIFF",
  "DATEVALUE",
  "YEAR",
  "MONTH",
  "DAY",
  "TODAY",
  "NOW",
  "FORMAT",
  "VALUE",
  "CONVERT",
  "BLANK",
];
const daxBooleans = ["TRUE", "FALSE"];
const daxOperators = [
  "&&",
  "||",
  "=",
  "<>",
  ">=",
  "<=",
  ">",
  "<",
  "+",
  "-",
  "*",
  "/",
  "^",
  "&",
  "%",
  "IN",
  "NOT",
];

export function highlightScript(
  text: string,
  option: ScriptOption | undefined
): HighlightedToken[] {
  if (!text) return [];

  const tokens: HighlightedToken[] = [{ text }];
  const isDax = option === "dax-data-table";
  const isDql = option?.startsWith("dql-") ?? false;

  if (isDax) {
    applyPattern(tokens, /"(?:[^"]|"")*"/g, colors.red);
    applyPattern(tokens, /\/\*[\s\S]*?\*\/|\/\/[^\r\n]*/g, colors.green);
    applyTokenList(tokens, daxKeywords, colors.blue);
    applyTokenList(tokens, daxTypes, colors.black);
    applyTokenList(tokens, daxFunctions, colors.fuchsia);
    applyTokenList(tokens, daxBooleans, colors.green);
    applyTokenList(tokens, daxOperators, colors.gray);
  } else {
    if (!isDql) {
      applyPattern(tokens, /--[^\r\n]*|\/\*[\s\S]*?\*\/|\/\/[^\r\n]*/g, colors.green);
    }
    applyPattern(tokens, /'(?:''|[^'])*'/g, colors.red);
    applyTokenList(tokens, isDql ? dqlKeywords : sqlKeywords, colors.blue);
    applyTokenList(tokens, isDql ? dqlObjects : sqlObjects, colors.green);
    applyTokenList(tokens, isDql ? dqlFunctions : sqlFunctions, colors.fuchsia);
    applyTokenList(tokens, isDql ? dqlOperators : sqlOperators, colors.gray);
  }

  return tokens.filter((token) => token.text.length > 0);
}

function applyTokenList(tokens: HighlightedToken[], values: string[], color: string): void {
  const alternatives = values
    .map((value) => ({ value, escaped: escapeRegExp(value) }))
    .sort((left, right) => right.value.length - left.value.length)
    .map(({ value, escaped }) => (/^[\p{L}\p{N}_]/u.test(value) ? `\\b${escaped}\\b` : escaped));
  applyPattern(tokens, new RegExp(alternatives.join("|"), "gi"), color);
}

function applyPattern(tokens: HighlightedToken[], pattern: RegExp, color: string): void {
  const result: HighlightedToken[] = [];
  for (const token of tokens) {
    if (token.color) {
      result.push(token);
      continue;
    }

    let lastIndex = 0;
    pattern.lastIndex = 0;
    for (const match of token.text.matchAll(pattern)) {
      const index = match.index;
      if (index === undefined) continue;
      if (index > lastIndex) result.push({ text: token.text.slice(lastIndex, index) });
      result.push({ text: match[0], color });
      lastIndex = index + match[0].length;
    }
    if (lastIndex < token.text.length) result.push({ text: token.text.slice(lastIndex) });
  }
  tokens.splice(0, tokens.length, ...result);
}

function escapeRegExp(value: string): string {
  return value.replace(/[.*+?^${}()|[\]\\]/g, "\\$&");
}
