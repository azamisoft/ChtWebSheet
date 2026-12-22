import { lexicalParameters } from "./named-references.js";

// XLSX future-function wire names (MS-XLSX 2.2.3, plus newer 365 additions).
// No catch-all prefix for unrecognized UDFs or names in other workbooks.
const future = new Set([
  "ACOT",
  "ACOTH",
  "AGGREGATE",
  "ARABIC",
  "ARRAYTOTEXT",
  "BASE",
  "BETA.DIST",
  "BETA.INV",
  "BINOM.DIST",
  "BINOM.DIST.RANGE",
  "BINOM.INV",
  "BITAND",
  "BITLSHIFT",
  "BITOR",
  "BITRSHIFT",
  "BITXOR",
  "BYCOL",
  "BYROW",
  "CEILING.MATH",
  "CEILING.PRECISE",
  "CHISQ.DIST",
  "CHISQ.DIST.RT",
  "CHISQ.INV",
  "CHISQ.INV.RT",
  "CHISQ.TEST",
  "CHOOSECOLS",
  "CHOOSEROWS",
  "COMBINA",
  "CONCAT",
  "CONFIDENCE.NORM",
  "CONFIDENCE.T",
  "COT",
  "COTH",
  "COVARIANCE.P",
  "COVARIANCE.S",
  "CSC",
  "CSCH",
  "DAYS",
  "DECIMAL",
  "DETECTLANGUAGE",
  "DROP",
  "ERF.PRECISE",
  "ERFC.PRECISE",
  "EXPAND",
  "EXPON.DIST",
  "F.DIST",
  "F.DIST.RT",
  "F.INV",
  "F.INV.RT",
  "F.TEST",
  "FIELDVALUE",
  "FILTERXML",
  "FLOOR.MATH",
  "FLOOR.PRECISE",
  "FORECAST.ETS",
  "FORECAST.ETS.CONFINT",
  "FORECAST.ETS.SEASONALITY",
  "FORECAST.ETS.STAT",
  "FORECAST.LINEAR",
  "FORMULATEXT",
  "GAMMA",
  "GAMMA.DIST",
  "GAMMA.INV",
  "GAMMALN.PRECISE",
  "GAUSS",
  "GROUPBY",
  "HSTACK",
  "HYPGEOM.DIST",
  "IFNA",
  "IFS",
  "IMCOSH",
  "IMCOT",
  "IMCSC",
  "IMCSCH",
  "IMSEC",
  "IMSECH",
  "IMSINH",
  "IMTAN",
  "ISFORMULA",
  "ISOMITTED",
  "ISOWEEKNUM",
  "LAMBDA",
  "LET",
  "LOGNORM.DIST",
  "LOGNORM.INV",
  "MAKEARRAY",
  "MAP",
  "MAXIFS",
  "MINIFS",
  "MODE.MULT",
  "MODE.SNGL",
  "MUNIT",
  "NEGBINOM.DIST",
  "NORM.DIST",
  "NORM.INV",
  "NORM.S.DIST",
  "NORM.S.INV",
  "NUMBERVALUE",
  "PDURATION",
  "PERCENTILE.EXC",
  "PERCENTILE.INC",
  "PERCENTOF",
  "PERCENTRANK.EXC",
  "PERCENTRANK.INC",
  "PERMUTATIONA",
  "PHI",
  "PIVOTBY",
  "POISSON.DIST",
  "PQSOURCE",
  "PYTHON_STR",
  "PYTHON_TYPE",
  "PYTHON_TYPENAME",
  "QUARTILE.EXC",
  "QUARTILE.INC",
  "QUERYSTRING",
  "RANDARRAY",
  "RANK.AVG",
  "RANK.EQ",
  "REDUCE",
  "REGEXEXTRACT",
  "REGEXREPLACE",
  "REGEXTEST",
  "RRI",
  "SCAN",
  "SEC",
  "SECH",
  "SEQUENCE",
  "SHEET",
  "SHEETS",
  "SKEW.P",
  "SORTBY",
  "STDEV.P",
  "STDEV.S",
  "STOCKHISTORY",
  "SWITCH",
  "T.DIST",
  "T.DIST.2T",
  "T.DIST.RT",
  "T.INV",
  "T.INV.2T",
  "T.TEST",
  "TAKE",
  "TEXTAFTER",
  "TEXTBEFORE",
  "TEXTJOIN",
  "TEXTSPLIT",
  "TOCOL",
  "TOROW",
  "TRANSLATE",
  "TRIMRANGE",
  "UNICHAR",
  "UNICODE",
  "UNIQUE",
  "VALUETOTEXT",
  "VAR.P",
  "VAR.S",
  "VSTACK",
  "WEBSERVICE",
  "WEIBULL.DIST",
  "WRAPCOLS",
  "WRAPROWS",
  "XLOOKUP",
  "XMATCH",
  "XOR",
  "Z.TEST",
]);
const worksheet = new Set(["FILTER", "SORT", "PY"]);
function requiredPrefix(key) {
  if (worksheet.has(key)) return "_xlfn._xlws.";
  if (future.has(key)) return "_xlfn.";
  return "";
}

// Consume quoted strings, sheet qualifiers and structured field text intact.
// A qualified call belongs to its author, even if it shadows a built-in.
const calls =
  /"(?:[^"]|"")*"|'(?:[^']|'')*'|\[(?:'[^\n]|[^\]'])*\]|(?<![\p{L}\p{N}_.!\\\]])(?:_xlfn\.)?(?:_xlws\.)?([A-Z][A-Z\d._]*)(?=\s*\()/giu;
export function functionSpelling(text, mode) {
  if (typeof text !== "string") return text;
  return lexicalParameters(text, mode === "xlsx").replace(calls, (token, name) => {
    if (!name) return token;
    const key = name.toUpperCase();
    const prefix = requiredPrefix(key);
    if (prefix) return mode === "xlsx" ? prefix + key : key;
    if (mode !== "display" && (key === "JIS" || key === "DBCS")) return mode === "xlsx" ? "JIS" : "DBCS";
    return token;
  });
}

// Inspect actual XML call tokens even if both the expected-formula builder
// and the writer returned the same invalid, unprefixed string.
export function invalidFunctionSpelling(text) {
  for (const [token, name] of text.matchAll(calls)) {
    if (!name) continue;
    const key = name.toUpperCase();
    const prefix = requiredPrefix(key);
    if (prefix && token.toUpperCase() !== prefix.toUpperCase() + key) return name;
  }
  let missing;
  lexicalParameters(text, true, scope => { missing ??= scope; });
  if (missing) return missing + " parameter";
}

// Reuse lexical boundaries so text, quoted sheet names and headers never
// masquerade as externally hosted formulas.
export function hostCalls(expression){
 const found=new Set();
 for(const [,name] of String(expression||"").matchAll(calls)){
   const key=name?.toUpperCase();
   if(key && /^(?:PY|PYTHON_(?:TYPE|STR|TYPENAME)|STOCKHISTORY|FIELDVALUE|TRANSLATE|DETECTLANGUAGE|RTD|CUBEMEMBER|CUBEVALUE|CUBESET|CUBERANKEDMEMBER|CUBEMEMBERPROPERTY|CUBEKPIMEMBER|CUBESETCOUNT)$/.test(key))found.add(key);
 }
 return [...found];
}
