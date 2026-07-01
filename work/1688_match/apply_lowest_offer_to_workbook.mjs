import fs from "node:fs/promises";
import { FileBlob, SpreadsheetFile } from "@oai/artifact-tool";

const workbookPath = "/Users/katiahuang/Desktop/Seerfar-Product20260628_200_1688_matches.xlsx";
const outputPath = workbookPath;
const offerPricesPath = "/Users/katiahuang/Documents/Codex/2026-06-29/1688-excel-url-5-sku-200/work/1688_match/offer_prices.json";
const selectedPath = "/Users/katiahuang/Documents/Codex/2026-06-29/1688-excel-url-5-sku-200/work/1688_match/selected_offers.json";

function offerIdFromLink(link) {
  return String(link || "").match(/offer\/(\d+)\.html/)?.[1] || "";
}

function round2(value) {
  return Math.round((Number(value) + Number.EPSILON) * 100) / 100;
}

function headerIndexes(headers) {
  const out = {};
  headers.forEach((h, i) => {
    if (h != null && out[String(h)] == null) out[String(h)] = i;
  });
  return out;
}

function normSku(value) {
  if (value == null) return "";
  if (typeof value === "number" && Number.isInteger(value)) return String(value);
  return String(value).trim().replace(/\.0$/, "");
}

function bestCandidate(links, prices) {
  const candidates = links.map((link, index) => {
    const offerId = offerIdFromLink(link);
    const data = prices[offerId];
    if (!data?.ok || data.price == null) return null;
    const price = Number(data.price);
    const freight = data.freight == null ? 0 : Number(data.freight);
    const total = data.total == null ? round2(price + freight) : Number(data.total);
    return {
      link,
      offerId,
      originalLinkRank: index + 1,
      price: round2(price),
      freight: round2(freight),
      total: round2(total),
      freightStatus: data.freightStatus || (freight > 0 ? "需运费" : "包邮"),
      source: data.source || "",
    };
  }).filter(Boolean);
  candidates.sort((a, b) => a.total - b.total || a.originalLinkRank - b.originalLinkRank);
  return { selected: candidates[0] || null, candidates };
}

const prices = JSON.parse(await fs.readFile(offerPricesPath, "utf8"));
const input = await FileBlob.load(workbookPath);
const wb = await SpreadsheetFile.importXlsx(input);
const sheet = wb.worksheets.getItem("Data");
const values = sheet.getUsedRange().values;
const headers = values[0];
const idx = headerIndexes(headers);
const lastRow = values.length;

const newHeaders = [["货号", "运费", "1688价格", "1688总价", "低于售价70%", "筛选依据"]];
sheet.getRange("V1:AA1").values = newHeaders;
sheet.getRange("V1:AA1").format = {
  fill: "#111827",
  font: { bold: true, color: "#FFFFFF", name: "Arial", size: 10 },
  horizontalAlignment: "center",
  verticalAlignment: "center",
};

const selectedBySku = {};
const body = [];
let rowsWithParsedPrice = 0;
let rowsFallbackFirstLink = 0;
let below70 = 0;

for (let r = 2; r <= lastRow; r += 1) {
  const row = values[r - 1];
  const sku = normSku(row[idx.SKU]);
  const salePrice = Number(row[idx["售价"]] || 0);
  const links = row.slice(idx["1688链接1"], idx["1688链接1"] + 5).filter(Boolean);
  const { selected, candidates } = bestCandidate(links, prices);
  const finalLink = selected?.link || links[0] || "";
  const threshold = round2(salePrice * 0.7);
  const isBelow = selected ? selected.total < threshold : false;
  if (selected) rowsWithParsedPrice += 1;
  else rowsFallbackFirstLink += 1;
  if (isBelow) below70 += 1;

  sheet.getRange(`J${r}:N${r}`).values = [[finalLink, "", "", "", ""]];
  sheet.getRange(`O${r}:S${r}`).values = [[selected ? "最低价" : "未抓到价格", "", "", "", ""]];

  const freight = selected?.freight ?? null;
  const price = selected?.price ?? null;
  const total = selected?.total ?? null;
  const productCode = selected
    ? `H--${freight.toFixed(2)}+${price.toFixed(2)}=(${total.toFixed(2)})`
    : "H--价格未抓到";
  const note = selected
    ? `在 ${candidates.length} 个可解析候选中选择总价最低；原第 ${selected.originalLinkRank} 个链接；${selected.freightStatus}。`
    : "5个候选链接价格/运费未能解析，保留原第1个链接。";
  body.push([productCode, freight, price, total, isBelow ? "是" : "否", note]);

  selectedBySku[sku] = {
    sku,
    salePrice,
    threshold70: threshold,
    selected: selected || { link: finalLink, price: null, freight: null, total: null },
    candidates,
  };
}

sheet.getRange(`V2:AA${lastRow}`).values = body;
sheet.getRange(`V2:V${lastRow}`).format = { horizontalAlignment: "center", wrapText: true };
sheet.getRange(`W2:Y${lastRow}`).format = { numberFormat: "0.00", horizontalAlignment: "right" };
sheet.getRange(`Z2:Z${lastRow}`).format = { horizontalAlignment: "center" };
sheet.getRange(`AA2:AA${lastRow}`).format = { wrapText: true };
sheet.getRange("V:V").format.columnWidth = 25;
sheet.getRange("W:Y").format.columnWidth = 12;
sheet.getRange("Z:Z").format.columnWidth = 16;
sheet.getRange("AA:AA").format.columnWidth = 36;

await fs.writeFile(selectedPath, JSON.stringify(selectedBySku, null, 2));

const preview = await wb.render({ sheetName: "Data", range: "J1:AA12", scale: 1, format: "png" });
await fs.writeFile("/Users/katiahuang/Documents/Codex/2026-06-29/1688-excel-url-5-sku-200/work/1688_match/lowest_offer_preview.png", new Uint8Array(await preview.arrayBuffer()));
const exported = await SpreadsheetFile.exportXlsx(wb);
await exported.save(outputPath);

const errors = await wb.inspect({
  kind: "match",
  searchTerm: "#REF!|#DIV/0!|#VALUE!|#NAME\\?|#N/A",
  options: { useRegex: true, maxResults: 300 },
  maxChars: 3000,
});
console.log(JSON.stringify({
  outputPath,
  rows: lastRow - 1,
  rowsWithParsedPrice,
  rowsFallbackFirstLink,
  below70,
  selectedPath,
}, null, 2));
console.log(errors.ndjson || "(no formula errors)");
