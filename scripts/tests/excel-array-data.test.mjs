import { checkWorkbook } from "./helpers/calculation-session.mjs";
function confirm(name, rows, cases, cell, value, opts = {}) {
  checkWorkbook(name, rows, cases, cell, value, {
    suite: "Array expressions",
    nativePrefix: "arrays",
    ...opts,
  });
}
const VAL = { error: "#VALUE!" },
  CAL = { error: "#CALC!" };
confirm(
  "01-compute",
  [
    [2, 10],
    [3, 40],
    [1, 20],
  ],
  {
    C1: ["A1:A3*B1:B3", 20, 60],
    D1: ["SUM(C1#)", 160, 200],
    D2: ["C2", 120],
    D3: ["ROWS(C1#)", 3],
    E1: ["IF(B1:B3>15,A1:A3,0)", 0, 2],
    F1: ["SUM(E1#)", 4, 6],
    F2: ["E2", 3],
    G1: ["A1:B3", 2],
    I1: ["SUM(G1#)", 76, 96],
    I2: ["H1", 10, 30],
    C6: ["SORTBY(A1:A3,B1:B2)", VAL],
    D6: ["SORTBY(A1:A3,B1:B3,0)", VAL],
    E6: ["CHOOSECOLS(A1:B3,{2,1})", 10, 30],
    G6: ["F6", 2],
    G7: ["SUM(E6#)", 76, 96],
    H6: ["IFERROR(A1:A3/0,-1)", -1],
    I6: ["SUM(H6#)", -3],
    A10: ["2*B1:B3", 20, 60],
    B10: ["SUM(A10#)", 140, 180],
    C10: ["SUM(A1:A3)+B1:B3", 16, 36],
    D10: ["SUM(C10#)", 88, 108],
    E10: ["A1+{1,2}", 3],
    G10: ["F10", 4],
  },
  "B1",
  "30",
);
confirm(
  "02-nested",
  [
    [2, 10, 3],
    [3, 40, 9],
    [1, 20, 4],
  ],
  {
    D1: ["SORTBY(A1:C2,A1:C1,-1)", 10, 3],
    D3: ["E1", 3, 2],
    E3: ["F1", 2, 1],
    F3: ["D2", 40, 9],
    G1: ["CHOOSEROWS(A1:B3,{3;1})", 1],
    I1: ["G2", 2],
    I2: ["SUM(G1#)", 33, 24],
    D5: ["XLOOKUP(3,A1:A3,B1:C3)", 40],
    F5: ["E5", 9],
    G5: ["SUM(D5#)", 49],
    D7: ["IFERROR(SORTBY(A1:A3,B1:B2),42)", 42],
    E7: ["EXPAND(B1:B3,4,1,0)", 10, 1],
    F7: ["SUM(E7#)", 70, 61],
    G7: ["UNIQUE({1;1},FALSE,TRUE)", CAL],
  },
  "B1",
  "1",
);
const table = (name, ref, fields, rows) => ({ name, ref, columns: fields.map((name) => ({ name })), rows });
confirm(
  "03-prices",
  [],
  {
    A7: ['STOCKHISTORY("ABC",45292,45294,0,0,1)', 12, 19],
    B7: ["SUM(A7#)", 42, 49],
    C7: ['STOCKHISTORY("ABC",45292,45294,1,1,0,1,2,3,4,5)', "Date"],
    C9: ["C8", 45292],
    D9: ["D8", 16],
    E9: ["E8", 10],
    F9: ["F8", 18],
    G9: ["G8", 9],
    H9: ["H8", 60],
    A11: ['IFERROR(STOCKHISTORY("NoSuch",45292),-1)', -1],
    B11: ['STOCKHISTORY("ABC",45292,45294,2,0,5)', 60],
  },
  "C2",
  "19",
  {
    tables: [
      table(
        "CWS_StockHistory",
        "A1",
        ["Symbol", "Date", "Close", "Open", "High", "Low", "Volume"],
        [
          ["ABC", 45292, 12, 10, 14, 9, 10],
          ["ABC", 45293, 14, 12, 16, 11, 20],
          ["ABC", 45294, 16, 14, 18, 12, 30],
        ],
      ),
    ],
  },
);
confirm(
  "04-feeds",
  [],
  {
    A8: ['TRANSLATE("hello","en","ja")', "こんにちは", "おはよう"],
    B8: ['DETECTLANGUAGE("hello")', "en"],
    C8: ['TRANSLATE("hello",,"ja")', "こんにちは", "おはよう"],
    D8: ['IFNA(TRANSLATE("unknown","en","ja"),"missing")', "missing"],
    E8: ['RTD("local","","ABC","price")', 30],
    F8: ['IFNA(RTD("local","","ABC"),-1)', -1],
    A9: ['UPPER(TRANSLATE("こんにちは","ja","en"))', "HELLO"],
    B9: ["LEN(A8)", 5, 4],
  },
  "D2",
  "おはよう",
  {
    tables: [
      table(
        "CWS_Translations",
        "A1",
        ["Text", "Source", "Target", "Translation"],
        [
          ["hello", "en", "ja", "こんにちは"],
          ["こんにちは", "ja", "en", "hello"],
        ],
      ),
      table(
        "CWS_RTD",
        "A5",
        ["ProgID", "Server", "Topic1", "Topic2", "Value"],
        [["local", "", "ABC", "price", 30]],
      ),
    ],
  },
);
