import fs from "node:fs/promises";
import sharp from "sharp";
import { FileBlob, SpreadsheetFile, Workbook } from "@oai/artifact-tool";

const baseDir = "/Users/katiahuang/Documents/Codex/2026-06-29/1688-excel-url-5-sku-200";
const modifiedPath = "/Users/katiahuang/Documents/Codex/2026-06-29/1/outputs/Seerfar-Product20260628_200_RMB.xlsx";
const originalPath = "/Users/katiahuang/Downloads/Seerfar-Product20260628_200.xlsx";
const outputPath = `${baseDir}/outputs/Seerfar-Product20260628_200_1688_matches.xlsx`;
const previewPath = `${baseDir}/work/1688_match/preview.png`;
const matchesPath = `${baseDir}/work/1688_match/matches.json`;

function normalizeUrl(value) {
  if (!value) return "";
  return String(value).replace(/\/$/, "");
}

function headerIndexes(headers) {
  const out = {};
  headers.forEach((h, i) => {
    if (h != null && out[String(h)] == null) out[String(h)] = i;
  });
  return out;
}

function categoryZh(category) {
  return String(category || "").split("\n")[0].trim();
}

function keywordFor(row) {
  const zh = categoryZh(row.category);
  const title = String(row.title || "");
  const rules = [
    [/宠物项圈挂件|GPS|трекер|камера/i, "宠物 定位器 GPS 项圈 摄像头"],
    [/止吠器|Ошейник электронный|обучения собак|Антилай/i, "止吠器 电子训狗项圈"],
    [/鱼缸潜水泵|насос|помпа/i, "鱼缸潜水泵 小型"],
    [/鱼缸\/饲养缸灯具|освещ/i, "鱼缸灯 支架"],
    [/宠物汽车座椅|автокресло|автогамак/i, "宠物汽车座椅 狗狗车载垫"],
    [/宠物自动喂食器|Автокормушка/i, "宠物自动喂食器 饮水"],
    [/胸背带|Шлейка/i, "宠物胸背带 战术"],
    [/宠物屋|Домик/i, "宠物窝 宠物屋"],
    [/宠物碗|Миска/i, "宠物碗 陶瓷"],
    [/宠物躺床|Лежак/i, "宠物床 狗窝"],
  ];
  for (const [regex, keyword] of rules) {
    if (regex.test(`${zh} ${title}`)) return keyword;
  }
  return zh || title.slice(0, 24);
}

async function importSheet(path, sheetName = "Data") {
  const input = await FileBlob.load(path);
  const wb = await SpreadsheetFile.importXlsx(input);
  const sheet = wb.worksheets.getItem(sheetName);
  return sheet.getUsedRange().values;
}

async function imageDataUrl(url, cache) {
  if (!url) return null;
  if (cache.has(url)) return cache.get(url);
  try {
    const res = await fetch(url, {
      headers: {
        "User-Agent": "Mozilla/5.0",
        Accept: "image/avif,image/webp,image/apng,image/svg+xml,image/*,*/*;q=0.8",
      },
    });
    if (!res.ok) throw new Error(`HTTP ${res.status}`);
    const input = Buffer.from(await res.arrayBuffer());
    const png = await sharp(input).resize(64, 64, { fit: "inside", withoutEnlargement: true }).png().toBuffer();
    const dataUrl = `data:image/png;base64,${png.toString("base64")}`;
    cache.set(url, dataUrl);
    return dataUrl;
  } catch (error) {
    console.warn(`image failed ${url}: ${error.message}`);
    cache.set(url, null);
    return null;
  }
}

let matches = {};
try {
  matches = JSON.parse(await fs.readFile(matchesPath, "utf8"));
} catch {
  matches = {};
}

const modified = await importSheet(modifiedPath);
const original = await importSheet(originalPath);
const modifiedHeaders = modified[0];
const originalHeaders = original[0];
const mi = headerIndexes(modifiedHeaders);
const oi = headerIndexes(originalHeaders);

const originalByUrl = new Map();
for (const row of original.slice(1)) {
  originalByUrl.set(normalizeUrl(row[oi["详情页地址"]]), row);
}

const headers = [
  "排名",
  "主图",
  "详情页地址",
  "售价",
  "重量",
  "SKU",
  "原始标题",
  "原始类目",
  "1688搜索词",
  "1688链接1",
  "1688链接2",
  "1688链接3",
  "1688链接4",
  "1688链接5",
  "相似度1",
  "相似度2",
  "相似度3",
  "相似度4",
  "相似度5",
  "匹配依据",
  "抓取状态",
  "货号",
  "运费",
];

const rows = [];
const imageUrls = [];
for (const mrow of modified.slice(1)) {
  const url = normalizeUrl(mrow[mi["详情页地址"]]);
  if (!url) continue;
  const orow = originalByUrl.get(url) || [];
  const meta = {
    sku: orow[oi["SKU"]] ?? "",
    title: orow[oi["标题"]] ?? "",
    category: orow[oi["类目"]] ?? "",
    imageUrl: orow[oi["主图"]] ?? "",
  };
  const key = String(meta.sku || mrow[mi["排名"]]);
  const found = matches[key] || {};
  const links = found.links || [];
  const scores = found.scores || [];
  const status = found.status || "待抓取";
  rows.push([
    mrow[mi["排名"]],
    null,
    mrow[mi["详情页地址"]],
    mrow[mi["售价"]],
    mrow[mi["重量"]],
    meta.sku,
    meta.title,
    meta.category,
    keywordFor(meta),
    links[0] || "",
    links[1] || "",
    links[2] || "",
    links[3] || "",
    links[4] || "",
    scores[0] || "",
    scores[1] || "",
    scores[2] || "",
    scores[3] || "",
    scores[4] || "",
    found.reason || "",
    status,
    null,
    null,
  ]);
  imageUrls.push(meta.imageUrl);
}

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
sheet.getRange(`J2:N${lastRow}`).format = { font: { color: "#0563C1", underline: "single" } };
sheet.getRange(`V2:V${lastRow}`).formulas = rows.map((_, i) => {
  const rowNum = i + 2;
  return [`="H--"&TEXT(W${rowNum},"0.00")&"+"&TEXT(D${rowNum},"0.00")&"=("&TEXT(W${rowNum}+D${rowNum},"0.00")&")"`];
});
sheet.getRange(`W2:W${lastRow}`).formulas = rows.map((_, i) => {
  const rowNum = i + 2;
  return [`=IFERROR(VALUE(SUBSTITUTE(E${rowNum}," g",""))*0.024+3,0)`];
});
sheet.getRange(`V2:V${lastRow}`).format = { horizontalAlignment: "center" };
sheet.getRange(`W2:W${lastRow}`).format = { numberFormat: "0.00", horizontalAlignment: "right" };
sheet.getRange(`A2:A${lastRow}`).format.horizontalAlignment = "center";
sheet.getRange(`B2:B${lastRow}`).format.horizontalAlignment = "center";
sheet.getRange("A:A").format.columnWidth = 8;
sheet.getRange("B:B").format.columnWidth = 14;
sheet.getRange("C:C").format.columnWidth = 42;
sheet.getRange("D:D").format.columnWidth = 12;
sheet.getRange("E:E").format.columnWidth = 10;
sheet.getRange("F:F").format.columnWidth = 14;
sheet.getRange("G:G").format.columnWidth = 48;
sheet.getRange("H:H").format.columnWidth = 28;
sheet.getRange("I:I").format.columnWidth = 26;
sheet.getRange("J:N").format.columnWidth = 28;
sheet.getRange("O:S").format.columnWidth = 10;
sheet.getRange("T:T").format.columnWidth = 38;
sheet.getRange("U:U").format.columnWidth = 18;
sheet.getRange("V:V").format.columnWidth = 24;
sheet.getRange("W:W").format.columnWidth = 12;
sheet.getRange("1:1").format.rowHeight = 26;
sheet.getRange(`2:${lastRow}`).format.rowHeight = 58;
sheet.freezePanes.freezeRows(1);
sheet.freezePanes.freezeColumns(5);
sheet.showGridLines = false;
sheet.tables.add(`A1:W${lastRow}`, true, "Products1688Matches");

const cache = new Map();
let embedded = 0;
for (let i = 0; i < imageUrls.length; i += 1) {
  const dataUrl = await imageDataUrl(imageUrls[i], cache);
  if (!dataUrl) continue;
  sheet.images.add({
    dataUrl,
    anchor: { from: { row: i + 1, col: 1, rowOffsetPx: 3, colOffsetPx: 18 }, extent: { widthPx: 52, heightPx: 52 } },
  });
  embedded += 1;
  if (embedded % 50 === 0) console.log(`embedded ${embedded}`);
}

const preview = await wb.render({ sheetName: "Data", range: "A1:W12", scale: 1, format: "png" });
await fs.writeFile(previewPath, new Uint8Array(await preview.arrayBuffer()));
await fs.mkdir(`${baseDir}/outputs`, { recursive: true });
const xlsx = await SpreadsheetFile.exportXlsx(wb);
await xlsx.save(outputPath);

const check = await wb.inspect({ kind: "region,table,drawing", sheetId: "Data", range: "A1:W8", tableMaxRows: 8, tableMaxCols: 23, maxChars: 12000 });
const errors = await wb.inspect({ kind: "match", searchTerm: "#REF!|#DIV/0!|#VALUE!|#NAME\\?|#N/A", options: { useRegex: true, maxResults: 300 }, maxChars: 4000 });
console.log(JSON.stringify({ outputPath, previewPath, rows: rows.length, embedded, matchesLoaded: Object.keys(matches).length }, null, 2));
console.log("CHECK");
console.log(check.ndjson);
console.log("ERRORS");
console.log(errors.ndjson || "(no formula errors)");
