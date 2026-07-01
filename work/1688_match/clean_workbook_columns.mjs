import fs from "node:fs/promises";
import path from "node:path";
import sharp from "sharp";
import { FileBlob, SpreadsheetFile, Workbook } from "@oai/artifact-tool";

const baseDir = "/Users/katiahuang/Documents/Codex/2026-06-29/1688-excel-url-5-sku-200";
const workbookPath = "/Users/katiahuang/Desktop/Seerfar-Product20260628_200_1688_matches.xlsx";
const previewPath = `${baseDir}/work/1688_match/cleaned_columns_preview.png`;
const imageDir = `${baseDir}/work/1688_match/batch_images`;

function headerIndexes(headers) {
  const out = {};
  headers.forEach((header, index) => {
    if (header != null && out[String(header)] == null) out[String(header)] = index;
  });
  return out;
}

function normSku(value) {
  if (value == null) return "";
  if (typeof value === "number" && Number.isInteger(value)) return String(value);
  return String(value).trim().replace(/\.0$/, "");
}

async function imageDataUrl(rank, sku) {
  const safeRank = String(rank || "").trim();
  const safeSku = normSku(sku);
  const candidates = [
    path.join(imageDir, `rank${safeRank}_sku${safeSku}.jpg`),
    path.join(imageDir, `rank${safeRank}_sku${safeSku}.webp`),
  ];
  for (const file of candidates) {
    try {
      const input = await fs.readFile(file);
      const png = await sharp(input).resize(64, 64, { fit: "inside", withoutEnlargement: true }).png().toBuffer();
      return `data:image/png;base64,${png.toString("base64")}`;
    } catch {
      // Try the next cached image extension.
    }
  }
  return null;
}

const input = await FileBlob.load(workbookPath);
const imported = await SpreadsheetFile.importXlsx(input);
const sourceSheet = imported.worksheets.getItem("Data");
const values = sourceSheet.getUsedRange().values;
const idx = headerIndexes(values[0]);

const headers = [
  "排名",
  "主图",
  "详情页地址",
  "售价",
  "重量",
  "SKU",
  "1688链接1",
  "匹配依据",
  "抓取状态",
  "货号",
];

const sourceColumns = [
  "排名",
  null,
  "详情页地址",
  "售价",
  "重量",
  "SKU",
  "1688链接1",
  "匹配依据",
  "抓取状态",
  "货号",
];

const rows = values.slice(1).map((row) => sourceColumns.map((name) => (name ? row[idx[name]] ?? "" : null)));

const wb = Workbook.create();
const sheet = wb.worksheets.add("Data");
sheet.getRangeByIndexes(0, 0, rows.length + 1, headers.length).values = [headers, ...rows];

const lastRow = rows.length + 1;
const lastCol = headers.length;
const all = sheet.getRangeByIndexes(0, 0, lastRow, lastCol);
all.format = { font: { name: "Arial", size: 10 }, wrapText: true, verticalAlignment: "center" };
sheet.getRangeByIndexes(0, 0, 1, lastCol).format = {
  fill: "#111827",
  font: { bold: true, color: "#FFFFFF", name: "Arial", size: 10 },
  horizontalAlignment: "center",
  verticalAlignment: "center",
};
all.format.borders = { preset: "all", style: "thin", color: "#E5E7EB" };

sheet.getRange(`D2:D${lastRow}`).format = { numberFormat: "¥#,##0.00", horizontalAlignment: "right" };
sheet.getRange(`G2:G${lastRow}`).format = { font: { color: "#0563C1", underline: "single" } };
sheet.getRange(`J2:J${lastRow}`).format = { horizontalAlignment: "center", wrapText: true };
sheet.getRange(`A2:A${lastRow}`).format.horizontalAlignment = "center";
sheet.getRange(`B2:B${lastRow}`).format.horizontalAlignment = "center";

sheet.getRange("A:A").format.columnWidth = 8;
sheet.getRange("B:B").format.columnWidth = 14;
sheet.getRange("C:C").format.columnWidth = 42;
sheet.getRange("D:D").format.columnWidth = 12;
sheet.getRange("E:E").format.columnWidth = 10;
sheet.getRange("F:F").format.columnWidth = 14;
sheet.getRange("G:G").format.columnWidth = 32;
sheet.getRange("H:H").format.columnWidth = 38;
sheet.getRange("I:I").format.columnWidth = 18;
sheet.getRange("J:J").format.columnWidth = 25;
sheet.getRange("1:1").format.rowHeight = 26;
sheet.getRange(`2:${lastRow}`).format.rowHeight = 58;
sheet.freezePanes.freezeRows(1);
sheet.freezePanes.freezeColumns(5);
sheet.showGridLines = false;
sheet.tables.add(`A1:J${lastRow}`, true, "Products1688MatchesCleaned");

let embedded = 0;
for (let rowIndex = 0; rowIndex < rows.length; rowIndex += 1) {
  const dataUrl = await imageDataUrl(rows[rowIndex][0], rows[rowIndex][5]);
  if (!dataUrl) continue;
  sheet.images.add({
    dataUrl,
    anchor: { from: { row: rowIndex + 1, col: 1, rowOffsetPx: 3, colOffsetPx: 18 }, extent: { widthPx: 52, heightPx: 52 } },
  });
  embedded += 1;
}

const preview = await wb.render({ sheetName: "Data", range: "A1:J12", scale: 1, format: "png" });
await fs.writeFile(previewPath, new Uint8Array(await preview.arrayBuffer()));
const exported = await SpreadsheetFile.exportXlsx(wb);
await exported.save(workbookPath);

const check = await wb.inspect({ kind: "region,table,drawing", sheetId: "Data", range: "A1:J8", tableMaxRows: 8, tableMaxCols: 10, maxChars: 12000 });
const errors = await wb.inspect({
  kind: "match",
  searchTerm: "#REF!|#DIV/0!|#VALUE!|#NAME\\?|#N/A",
  options: { useRegex: true, maxResults: 300 },
  maxChars: 3000,
});

console.log(JSON.stringify({ workbookPath, previewPath, rows: rows.length, columns: headers.length, embedded }, null, 2));
console.log("CHECK");
console.log(check.ndjson);
console.log("ERRORS");
console.log(errors.ndjson || "(no formula errors)");
