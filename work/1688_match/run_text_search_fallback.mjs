import crypto from "node:crypto";
import fs from "node:fs/promises";
import { FileBlob, SpreadsheetFile } from "@oai/artifact-tool";

const baseDir = "/Users/katiahuang/Documents/Codex/2026-06-29/1688-excel-url-5-sku-200";
const originalPath = "/Users/katiahuang/Downloads/Seerfar-Product20260628_200.xlsx";
const matchesPath = `${baseDir}/work/1688_match/matches.json`;
const imageMatchesPath = `${baseDir}/work/1688_match/image_search_matches.json`;

const api = "mtop.relationrecommend.WirelessRecommend.recommend";
const appKey = "12574478";
const apiUrl = `https://h5api.m.1688.com/h5/${api.toLowerCase()}/2.0/`;

function normSku(value) {
  if (value == null) return "";
  if (typeof value === "number" && Number.isInteger(value)) return String(value);
  return String(value).trim().replace(/\.0$/, "");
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

function keywordTokens(category, title) {
  const text = `${category || ""} ${title || ""}`;
  const rules = [
    [/宠物项圈挂件|GPS|定位器|трекер|камера/i, ["宠物", "定位器", "GPS", "项圈", "摄像头"]],
    [/止吠器|训狗|防狗叫|Антилай|Ошейник электронный/i, ["止吠器", "训狗", "防狗叫", "电击项圈"]],
    [/鱼缸潜水泵|潜水泵|水泵|насос|помпа/i, ["潜水泵", "水泵", "鱼缸"]],
    [/鱼缸\/饲养缸灯具|鱼缸灯|灯具|支架|освещ/i, ["鱼缸灯", "水族灯", "支架"]],
    [/宠物汽车座椅|车载|汽车座椅|автокресло|автогамак/i, ["宠物汽车座椅", "狗狗车载垫"]],
    [/自动喂食器|喂食器|饮水|Автокормушка/i, ["宠物", "自动喂食器", "饮水机"]],
    [/胸背带|Шлейка/i, ["宠物胸背带", "牵引", "狗"]],
    [/宠物屋|Домик/i, ["宠物窝", "宠物屋", "狗窝"]],
    [/宠物碗|Миска/i, ["宠物碗", "狗碗", "猫碗"]],
    [/宠物躺床|Лежак/i, ["宠物床", "狗窝", "垫子"]],
  ];
  for (const [regex, tokens] of rules) {
    if (regex.test(text)) return tokens;
  }
  const zh = categoryZh(category);
  return zh ? zh.replace(/[\/\s]+/g, " ").split(" ").filter(Boolean) : [];
}

async function readOriginalRows() {
  const input = await FileBlob.load(originalPath);
  const wb = await SpreadsheetFile.importXlsx(input);
  const values = wb.worksheets.getItem("Data").getUsedRange().values;
  const headers = values[0];
  const idx = headerIndexes(headers);
  return values.slice(1).map((row, offset) => ({
    rank: offset + 1,
    sku: normSku(row[idx.SKU]),
    title: row[idx["标题"]],
    category: row[idx["类目"]],
    detailUrl: row[idx["详情页地址"]],
  })).filter((row) => row.sku && row.detailUrl);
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

async function mtopRequest(jar, params) {
  const url = new URL(apiUrl);
  for (const [key, value] of Object.entries(params)) url.searchParams.set(key, String(value));
  const resp = await fetch(url, {
    headers: {
      "user-agent": "Mozilla/5.0 (Macintosh; Intel Mac OS X 10_15_7) AppleWebKit/605.1.15 (KHTML, like Gecko) Version/17.0 Safari/605.1.15",
      accept: "application/json,text/plain,*/*",
      "accept-language": "zh-CN,zh;q=0.9,en;q=0.8",
      referer: "https://www.1688.com/",
      origin: "https://www.1688.com",
      cookie: jar.cookie,
    },
  });
  jar.update(resp.headers);
  return resp.json();
}

async function searchKeyword(keyword) {
  for (let attempt = 1; attempt <= 3; attempt += 1) {
    const jar = createCookieJar();
    await mtopRequest(jar, {
      jsv: "2.7.2",
      appKey,
      t: Date.now(),
      sign: "x",
      api,
      v: "2.0",
      data: "{}",
    });
    const token = jar.token();
    if (!token) continue;
    const searchParams = {
      keywords: keyword,
      beginPage: 1,
      pageSize: 20,
      method: "getOfferList",
      verticalProductFlag: "pcmarket",
      searchScene: "pcOfferSearch",
      charset: "GBK",
    };
    const payload = { appId: "32517", params: JSON.stringify(searchParams) };
    const data = JSON.stringify(payload);
    const t = Date.now();
    const sign = crypto.createHash("md5").update(`${token}&${t}&${appKey}&${data}`).digest("hex");
    const obj = await mtopRequest(jar, {
      jsv: "2.7.2",
      appKey,
      t,
      sign,
      api,
      v: "2.0",
      type: "originaljson",
      data,
    });
    const ret = (obj.ret || []).join(";");
    if (/FAIL_SYS_USER_VALIDATE|RGV587|punish/i.test(ret)) {
      await new Promise((resolve) => setTimeout(resolve, 800 * attempt));
      continue;
    }
    const items = obj?.data?.data?.OFFER?.items || [];
    return items.map((item) => {
      const offerId = item?.trackInfo?.jumpArgs?.offerId || item?.data?.offerId || item?.data?.id;
      const title = String(item?.data?.title || item?.data?.simpleSubject || item?.data?.subject || "").replace(/<[^>]+>/g, "").trim();
      return offerId ? {
        link: `https://detail.1688.com/offer/${offerId}.html`,
        subject: title,
      } : null;
    }).filter(Boolean);
  }
  return [];
}

const matches = JSON.parse(await fs.readFile(matchesPath, "utf8"));
const rows = await readOriginalRows();
let updated = 0;
let searched = 0;
let noUpdateStreak = 0;
const stopAfterNoUpdate = Number(process.env.STOP_AFTER_NO_UPDATE || 40);

for (const row of rows) {
  const current = matches[row.sku] || {};
  if ((current.links || []).length > 0) continue;

  const tokens = keywordTokens(row.category, row.title);
  const keyword = tokens.slice(0, 5).join(" ") || categoryZh(row.category);
  if (!keyword) continue;

  searched += 1;
  const offers = await searchKeyword(keyword);
  const links = offers.slice(0, 5).map((offer) => offer.link);
  const subjects = offers.slice(0, 5).map((offer) => offer.subject);
  if (links.length) {
    matches[row.sku] = {
      status: links.length >= 5 ? "文本搜索完成" : "文本搜索不足5个",
      reason: `1688 mtop 文本搜索关键词「${keyword}」返回 ${offers.length} 个候选；取前 ${links.length} 个。原状态：${current.status || "无"}`,
      links,
      scores: ["文本" , "文本", "文本", "文本", "文本"].slice(0, links.length),
      subjects,
      search_keyword: keyword,
    };
    updated += 1;
    noUpdateStreak = 0;
  } else {
    matches[row.sku] = {
      ...current,
      status: current.status || "文本搜索无结果",
      reason: `${current.reason || ""}；文本搜索关键词「${keyword}」未返回候选。`.replace(/^；/, ""),
      links: current.links || [],
      scores: current.scores || [],
    };
    noUpdateStreak += 1;
  }
  if (searched % 10 === 0) {
    await fs.writeFile(matchesPath, JSON.stringify(matches, null, 2));
    await fs.writeFile(imageMatchesPath, JSON.stringify(matches, null, 2));
    console.log(JSON.stringify({ searched, updated }, null, 2));
  }
  if (stopAfterNoUpdate > 0 && noUpdateStreak >= stopAfterNoUpdate) {
    console.log(JSON.stringify({ searched, updated, stopped: `no updates for ${noUpdateStreak} rows` }, null, 2));
    break;
  }
  await new Promise((resolve) => setTimeout(resolve, 250));
}

await fs.writeFile(matchesPath, JSON.stringify(matches, null, 2));
await fs.writeFile(imageMatchesPath, JSON.stringify(matches, null, 2));
console.log(JSON.stringify({ searched, updated, total: Object.keys(matches).length }, null, 2));
