import { execFile } from "node:child_process";
import crypto from "node:crypto";
import fs from "node:fs/promises";
import { promisify } from "node:util";
import { FileBlob, SpreadsheetFile } from "@oai/artifact-tool";

const execFileAsync = promisify(execFile);
const desktopWorkbook = "/Users/katiahuang/Desktop/Seerfar-Product20260628_200_1688_matches.xlsx";
const baseDir = "/Users/katiahuang/Documents/Codex/2026-06-29/1688-excel-url-5-sku-200";
const offerPricesPath = `${baseDir}/work/1688_match/offer_prices.json`;
const selectedOffersPath = `${baseDir}/work/1688_match/selected_offers.json`;
const mtopApi = "mtop.1688.wosc.queryOfferSkuSelectorModel";
const mtopAppKey = "12574478";
const mtopVersion = "1.0";

function sleep(ms) {
  return new Promise((resolve) => setTimeout(resolve, ms));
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

function round2(value) {
  return Math.round((Number(value) + Number.EPSILON) * 100) / 100;
}

function offerIdFromLink(link) {
  return String(link || "").match(/offer\/(\d+)\.html/)?.[1] || "";
}

async function readRows() {
  const input = await FileBlob.load(desktopWorkbook);
  const wb = await SpreadsheetFile.importXlsx(input);
  const values = wb.worksheets.getItem("Data").getUsedRange().values;
  const idx = headerIndexes(values[0]);
  return values.slice(1).map((row, offset) => ({
    rank: offset + 1,
    sku: normSku(row[idx.SKU]),
    salePrice: Number(row[idx["售价"]] || 0),
    links: row.slice(idx["1688链接1"], idx["1688链接1"] + 5).filter(Boolean),
  })).filter((row) => row.sku);
}

function parseFirstPrice(html) {
  const patterns = [
    /"currentPrices"\s*:\s*\[\s*\{\s*"price"\s*:\s*"([\d.]+)"\s*,\s*"beginAmount"\s*:/,
    /"currentPrices"\s*:\s*\[\s*\{\s*"beginAmount"\s*:\s*\d+\s*,\s*"price"\s*:\s*"([\d.]+)"/,
    /"offerPriceRanges"\s*:\s*\[\s*\{\s*"price"\s*:\s*"([\d.]+)"/,
    /"disPriceRanges"\s*:\s*\[\s*\{\s*"beginAmount"\s*:\s*\d+\s*,\s*"discountPrice"\s*:\s*"([\d.]+)"/,
    /"maxPrice"\s*:\s*"([\d.]+)"/,
    /"priceDisplay"\s*:\s*"([\d.]+)(?:-[\d.]+)?"/,
  ];
  for (const pattern of patterns) {
    const match = html.match(pattern);
    if (match) return Number(match[1]);
  }
  return null;
}

function parseFreight(html) {
  if (/"freeDeliverFee"\s*:\s*true|\"freePostage\"\s*:\s*true|\"isFreePostage\"\s*:\s*true/.test(html)) {
    return { freight: 0, freightStatus: "包邮" };
  }
  const totalCost = html.match(/"totalCost"\s*:\s*([\d.]+)/);
  if (totalCost) {
    const freight = Number(totalCost[1]);
    return { freight, freightStatus: freight > 0 ? "需运费" : "包邮" };
  }
  if (/"deliveryFee"\s*:\s*"TEMPLATED"|"deliveryFee"\s*:\s*\{\s*"name"\s*:\s*"TEMPLATED"/.test(html)) {
    return { freight: null, freightStatus: "运费模板未返回金额" };
  }
  return { freight: null, freightStatus: "未识别" };
}

function parseTitle(html) {
  return html.match(/<title>(.*?)<\/title>/s)?.[1]?.replace(/\s+/g, " ").replace(/ - 阿里巴巴$/, "").trim() || "";
}

async function fetchOffer(link) {
  const { stdout } = await execFileAsync("/usr/bin/curl", [
    "-L",
    "--compressed",
    "--silent",
    "--show-error",
    "--max-time",
    "20",
    "-A",
    "Mozilla/5.0 (Macintosh; Intel Mac OS X 10_15_7) AppleWebKit/605.1.15 (KHTML, like Gecko) Version/17.0 Safari/605.1.15",
    link,
  ], { maxBuffer: 1024 * 1024 * 4 });
  return stdout;
}

function createCookieJar() {
  let cookie = "";
  function update(headers) {
    const raw = headers.getSetCookie ? headers.getSetCookie() : (headers.get("set-cookie") ? [headers.get("set-cookie")] : []);
    const parts = new Map(cookie.split("; ").filter(Boolean).map((s) => {
      const i = s.indexOf("=");
      return [s.slice(0, i), s.slice(i + 1)];
    }));
    for (const sc of raw) {
      const first = sc.split(";")[0];
      const i = first.indexOf("=");
      if (i > 0) parts.set(first.slice(0, i), first.slice(i + 1));
    }
    cookie = [...parts].map(([k, v]) => `${k}=${v}`).join("; ");
  }
  return {
    get cookie() { return cookie; },
    update,
    token() {
      return (cookie.match(/_m_h5_tk=([^_;]+)/) || [])[1] || "";
    },
  };
}

async function mtopRequest(jar, params, offerId) {
  const url = new URL(`https://h5api.m.1688.com/h5/${mtopApi}/${mtopVersion}/`);
  for (const [key, value] of Object.entries(params)) url.searchParams.set(key, String(value));
  const resp = await fetch(url, {
    headers: {
      "user-agent": "Mozilla/5.0 (Macintosh; Intel Mac OS X 10_15_7) AppleWebKit/605.1.15 (KHTML, like Gecko) Version/17.0 Safari/605.1.15",
      accept: "application/json,text/plain,*/*",
      referer: `https://air.1688.com/app/upkg-solution/od-panel/sku-panel.html?offerId=${offerId}`,
      cookie: jar.cookie,
    },
  });
  jar.update(resp.headers);
  return resp.json();
}

async function querySkuSelector(offerId) {
  const jar = createCookieJar();
  await mtopRequest(jar, {
    jsv: "2.7.2",
    appKey: mtopAppKey,
    t: Date.now(),
    sign: "x",
    api: mtopApi,
    v: mtopVersion,
    data: "{}",
  }, offerId);
  const token = jar.token();
  if (!token) return { ok: false, error: "mtop token missing" };
  const data = JSON.stringify({
    offerId,
    useCase: "1688detail",
    bizScene: "pcod",
    urlParam: "actionType=dxOrder&sk=consign",
  });
  const t = Date.now();
  const sign = crypto.createHash("md5").update(`${token}&${t}&${mtopAppKey}&${data}`).digest("hex");
  const obj = await mtopRequest(jar, {
    jsv: "2.7.2",
    appKey: mtopAppKey,
    t,
    sign,
    api: mtopApi,
    v: mtopVersion,
    type: "originaljson",
    data,
  }, offerId);
  const ret = (obj.ret || []).join(";");
  if (/FAIL_SYS_USER_VALIDATE|RGV587|punish/i.test(ret)) return { ok: false, error: "mtop验证" };
  const biz = obj?.data?.skuSelectorBizModel;
  if (!biz) return { ok: false, error: ret || "mtop无sku数据" };

  const skuValues = Object.values(biz.skuInfoMap || biz.originalSkuInfoMap || {});
  const prices = skuValues.map((sku) => Number(sku.discountPrice || sku.price)).filter(Number.isFinite);
  const tradePrices = biz?.skuSelectorModel?.tradeModel?.offerPriceModel?.currentPrices || [];
  for (const item of tradePrices) {
    const price = Number(item.price || item.discountPrice);
    if (Number.isFinite(price)) prices.push(price);
  }
  const price = prices.length ? Math.min(...prices) : null;
  const freightInfo = biz?.skuSelectorModel?.freightInfo || biz?.extraInfo?.freightInfo || {};
  const freight = freightInfo.freeDeliverFee ? 0 : (freightInfo.totalCost != null ? Number(freightInfo.totalCost) : null);
  const freightStatus = freightInfo.freeDeliverFee ? "包邮" : (freight != null && freight > 0 ? "需运费" : "运费未返回金额");
  const total = price != null && freight != null ? round2(price + freight) : null;
  return {
    ok: price != null,
    price,
    freight,
    total,
    freightStatus,
    title: "",
    source: "mtop sku selector",
  };
}

async function scrapeOffer(link) {
  const offerId = offerIdFromLink(link);
  try {
    const mtop = await querySkuSelector(offerId);
    if (mtop.ok) return { offerId, link, ...mtop };
    if (mtop.error === "mtop验证") return { offerId, link, ok: false, error: "mtop验证" };

    const html = await fetchOffer(link);
    if (/punish|rgv587|bixi\.alicdn\.com/i.test(html)) {
      return { offerId, link, ok: false, error: "1688拦截" };
    }
    const price = parseFirstPrice(html);
    const { freight, freightStatus } = parseFreight(html);
    const title = parseTitle(html);
    const total = price != null && freight != null ? round2(price + freight) : null;
    return { offerId, link, ok: price != null, price, freight, total, freightStatus, title, source: "detail html" };
  } catch (error) {
    return { offerId, link, ok: false, error: error.message };
  }
}

let offerPrices = {};
try {
  offerPrices = JSON.parse(await fs.readFile(offerPricesPath, "utf8"));
} catch {
  offerPrices = {};
}

const rows = await readRows();
const uniqueLinks = [...new Set(rows.flatMap((row) => row.links))].filter(Boolean);
let scraped = 0;
let newlyScraped = 0;

for (const link of uniqueLinks) {
  const offerId = offerIdFromLink(link);
  if (!offerId) continue;
  if (offerPrices[offerId]) continue;
  offerPrices[offerId] = await scrapeOffer(link);
  scraped += 1;
  newlyScraped += 1;
  if (scraped % 20 === 0) {
    await fs.writeFile(offerPricesPath, JSON.stringify(offerPrices, null, 2));
    const ok = Object.values(offerPrices).filter((item) => item.ok).length;
    console.log(JSON.stringify({ scraped, newlyScraped, cached: Object.keys(offerPrices).length, ok }, null, 2));
  }
  if (offerPrices[offerId]?.error === "mtop验证") {
    await fs.writeFile(offerPricesPath, JSON.stringify(offerPrices, null, 2));
    console.log(JSON.stringify({ scraped, newlyScraped, stopped: "mtop验证", offerId }, null, 2));
    break;
  }
  await sleep(Number(process.env.OFFER_DELAY_MS || 120));
}

await fs.writeFile(offerPricesPath, JSON.stringify(offerPrices, null, 2));

const selected = {};
for (const row of rows) {
  const candidates = row.links.map((link, index) => {
    const offerId = offerIdFromLink(link);
    const data = offerPrices[offerId] || { offerId, link, ok: false, error: "未抓取" };
    const comparableTotal = data.total != null ? data.total : (data.price != null ? data.price : Number.POSITIVE_INFINITY);
    return { ...data, index: index + 1, comparableTotal };
  }).filter((item) => item.price != null);
  candidates.sort((a, b) => a.comparableTotal - b.comparableTotal || a.index - b.index);
  const best = candidates[0] || null;
  selected[row.sku] = {
    rank: row.rank,
    sku: row.sku,
    salePrice: row.salePrice,
    threshold70: round2(row.salePrice * 0.7),
    selected: best ? {
      offerId: best.offerId,
      link: best.link,
      originalLinkRank: best.index,
      price: round2(best.price),
      freight: best.freight == null ? null : round2(best.freight),
      freightStatus: best.freightStatus || "",
      total: best.total == null ? round2(best.price) : round2(best.total),
      title: best.title || "",
    } : null,
    candidates: candidates.map((item) => ({
      offerId: item.offerId,
      link: item.link,
      originalLinkRank: item.index,
      price: item.price == null ? null : round2(item.price),
      freight: item.freight == null ? null : round2(item.freight),
      total: item.total == null ? null : round2(item.total),
      freightStatus: item.freightStatus || "",
      ok: item.ok,
      error: item.error || "",
    })),
  };
}

await fs.writeFile(selectedOffersPath, JSON.stringify(selected, null, 2));
const withSelection = Object.values(selected).filter((item) => item.selected).length;
const okOffers = Object.values(offerPrices).filter((item) => item.ok).length;
console.log(JSON.stringify({
  rows: rows.length,
  uniqueLinks: uniqueLinks.length,
  cachedOffers: Object.keys(offerPrices).length,
  okOffers,
  withSelection,
  selectedOffersPath,
}, null, 2));
