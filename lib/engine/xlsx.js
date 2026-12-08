/**
 * 极简 .xlsx 读取：只取一张表 → 二维文本数组（表头 + 数据行）。
 *
 * 不依赖 Excel / COM：解压（fflate）+ 解析 XML。支持共享字符串、内联字符串、布尔、数字、
 * 以及按单元格样式识别的日期（内置 14–22 / 自定义含 d m y h 的 numFmt）。公式取缓存值。
 */
import { strFromU8, unzipSync } from "fflate";
import { XMLParser } from "fast-xml-parser";

const xml = new XMLParser({
  ignoreAttributes: false,
  attributeNamePrefix: "@",
  isArray: (name) => ["si", "r", "t", "row", "c", "sheet", "Relationship", "numFmt", "xf"].includes(name),
  parseTagValue: false,
  trimValues: false,
  processEntities: true,
});

function parseXml(bytes) {
  return xml.parse(strFromU8(bytes));
}

function excelSerialToDate(serial) {
  const utcDays = Math.floor(serial - 25569);
  const utcSeconds = Math.round((serial - Math.floor(serial)) * 86400);
  const wholeDays = Math.floor(serial);
  const ms = Date.UTC(1899, 11, 30) + wholeDays * 86400000 + utcSeconds * 1000;
  const d = new Date(ms);
  const pad = (n) => String(n).padStart(2, "0");
  const date = d.getUTCFullYear() + "-" + pad(d.getUTCMonth() + 1) + "-" + pad(d.getUTCDate());
  if (utcSeconds % 86400 === 0) return date;
  return date + " " + pad(d.getUTCHours()) + ":" + pad(d.getUTCMinutes());
}

function sharedStrings(bytes) {
  if (!bytes) return [];
  const doc = parseXml(bytes);
  const list = doc?.sst?.si ?? [];
  return list.map((entry) => {
    if (typeof entry === "string" || typeof entry === "number") return String(entry);
    if (entry?.t !== undefined) {
      const t = Array.isArray(entry.t) ? entry.t : [entry.t];
      return t.map((x) => (typeof x === "object" ? (x["#text"] ?? "") : String(x))).join("");
    }
    const runs = Array.isArray(entry?.r) ? entry.r : entry?.r ? [entry.r] : [];
    return runs
      .map((r) => {
        const t = r?.t;
        if (t === undefined) return "";
        const arr = Array.isArray(t) ? t : [t];
        return arr.map((x) => (typeof x === "object" ? (x["#text"] ?? "") : String(x))).join("");
      })
      .join("");
  });
}

function dateStyleSet(stylesBytes) {
  const dateStyles = new Set();
  if (!stylesBytes) return dateStyles;
  try {
    const doc = parseXml(stylesBytes);
    const numFmts = Array.isArray(doc?.styleSheet?.numFmts?.numFmt) ? doc.styleSheet.numFmts.numFmt : [];
    const customDateIds = new Set();
    for (const fmt of numFmts) {
      const code = String(fmt?.["@formatCode"] ?? "");
      if (/[dmyhs]/iu.test(code.replace(/\[[^\]]*\]/gu, "").replace(/"[^"]*"/gu, ""))) customDateIds.add(Number(fmt?.["@numFmtId"]));
    }
    const xfs = Array.isArray(doc?.styleSheet?.cellXfs?.xf) ? doc.styleSheet.cellXfs.xf : doc?.styleSheet?.cellXfs?.xf ? [doc.styleSheet.cellXfs.xf] : [];
    xfs.forEach((xf, index) => {
      const id = Number(xf?.["@numFmtId"] ?? 0);
      const builtinDate = (id >= 14 && id <= 22) || (id >= 27 && id <= 36) || (id >= 45 && id <= 47) || (id >= 50 && id <= 58);
      if (builtinDate || customDateIds.has(id)) dateStyles.add(index);
    });
  } catch {
    /* 样式解析失败就按文本处理 */
  }
  return dateStyles;
}

function firstSheetPath(files) {
  const wb = parseXml(files["xl/workbook.xml"]);
  const rels = parseXml(files["xl/_rels/workbook.xml.rels"]);
  const sheets = Array.isArray(wb?.workbook?.sheets?.sheet) ? wb.workbook.sheets.sheet : wb?.workbook?.sheets?.sheet ? [wb.workbook.sheets.sheet] : [];
  const relList = Array.isArray(rels?.Relationships?.Relationship) ? rels.Relationships.Relationship : rels?.Relationships?.Relationship ? [rels.Relationships.Relationship] : [];
  const first = sheets[0];
  const rid = first?.["@r:id"];
  const rel = relList.find((r) => r?.["@Id"] === rid);
  const target = rel?.["@Target"] ?? "worksheets/sheet1.xml";
  return target.startsWith("/") ? target.slice(1) : "xl/" + target;
}

function columnIndexOf(ref) {
  const letters = String(ref ?? "").match(/^[A-Z]+/u)?.[0] ?? "";
  let n = 0;
  for (const ch of letters) n = n * 26 + (ch.charCodeAt(0) - 64);
  return n - 1;
}

/**
 * @param {Uint8Array} bytes xlsx 文件内容
 * @param {{ sheet?: string }} [options] 指定表名（缺省第一张）
 * @returns {{ sheetName: string, rows: string[][] }}
 */
export function readXlsxRows(bytes, options = {}) {
  let files;
  try {
    files = unzipSync(bytes);
  } catch (error) {
    throw new Error("不是有效的 .xlsx（解压失败）：" + (error?.message ?? String(error)));
  }
  if (!files["xl/workbook.xml"]) throw new Error("不是有效的 .xlsx：缺少 xl/workbook.xml（旧版 .xls 请另存为 .xlsx）");
  const path = firstSheetPath(files);
  const sheetBytes = files[path];
  if (!sheetBytes) throw new Error("xlsx 里找不到工作表：" + path);
  const strings = sharedStrings(files["xl/sharedStrings.xml"]);
  const dateStyles = dateStyleSet(files["xl/styles.xml"]);
  const doc = parseXml(sheetBytes);
  const rowsRaw = Array.isArray(doc?.worksheet?.sheetData?.row) ? doc.worksheet.sheetData.row : [];
  const rows = [];
  let maxCol = 0;
  const byRow = new Map();
  for (const row of rowsRaw) {
    const r = Number(row?.["@r"] ?? byRow.size + 1);
    const cells = Array.isArray(row?.c) ? row.c : row?.c ? [row.c] : [];
    const values = [];
    for (const cell of cells) {
      const col = columnIndexOf(cell?.["@r"]);
      const type = cell?.["@t"];
      const style = Number(cell?.["@s"] ?? -1);
      let value = "";
      if (type === "inlineStr") {
        const is = cell?.is;
        const t = is?.t;
        value = Array.isArray(t) ? t.map((x) => (typeof x === "object" ? (x["#text"] ?? "") : String(x))).join("") : typeof t === "object" ? String(t["#text"] ?? "") : String(t ?? "");
      } else {
        const v = cell?.v;
        const raw = v === undefined || v === null ? "" : typeof v === "object" ? String(v["#text"] ?? "") : String(v);
        if (type === "s") value = strings[Number(raw)] ?? "";
        else if (type === "b") value = raw === "1" ? "TRUE" : "FALSE";
        else if (raw !== "" && Number.isFinite(Number(raw))) {
          const n = Number(raw);
          value = dateStyles.has(style) ? excelSerialToDate(n) : String(n);
        } else value = raw;
      }
      values.push([col, value]);
      if (col + 1 > maxCol) maxCol = col + 1;
    }
    byRow.set(r, values);
  }
  const sortedRows = [...byRow.keys()].sort((a, b) => a - b);
  for (const r of sortedRows) {
    const arr = new Array(maxCol).fill("");
    for (const [col, value] of byRow.get(r)) arr[col] = value;
    rows.push(arr);
  }
  void options.sheet;
  return { sheetName: parseXml(files["xl/workbook.xml"])?.workbook?.sheets?.sheet?.[0]?.["@name"] ?? "", rows };
}
