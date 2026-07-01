import fs from "node:fs/promises";
import { execFile } from "node:child_process";
import { promisify } from "node:util";
import { FileBlob, SpreadsheetFile } from "@oai/artifact-tool";

const baseDir = "/Users/katiahuang/Documents/Codex/2026-06-29/1688-excel-url-5-sku-200";
const originalPath = "/Users/katiahuang/Downloads/Seerfar-Product20260628_200.xlsx";
const matchesPath = `${baseDir}/work/1688_match/matches.json`;
const imageMatchesPath = `${baseDir}/work/1688_match/image_search_matches.json`;
const execFileAsync = promisify(execFile);

function sleep(ms) {
  return new Promise((resolve) => setTimeout(resolve, ms));
}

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

function categoryKeyword(category) {
  const zh = categoryZh(category);
  const rules = [
    [/宠物便携箱/, "宠物航空箱 宠物便携箱 猫包"],
    [/宠物屋/, "宠物屋 猫窝 狗窝 户外"],
    [/宠物饮水器配件/, "宠物饮水器 配件"],
    [/宠物饮水器/, "宠物饮水器 狗狗水壶"],
    [/宠物碗/, "宠物碗 狗碗 猫碗"],
    [/宠物躺床|宠物垫/, "宠物床 狗窝 垫子"],
    [/宠物牵绳/, "宠物牵引绳 狗链"],
    [/宠物项圈挂件/, "宠物定位器 GPS 项圈 摄像头"],
    [/宠物项圈/, "宠物项圈 狗项圈"],
    [/胸背带/, "宠物胸背带 狗 背带"],
    [/止吠器/, "止吠器 训狗 防狗叫 电击项圈"],
    [/宠物自动喂食器/, "宠物自动喂食器 猫狗"],
    [/宠物汽车座椅/, "宠物汽车座椅 狗狗车载垫"],
    [/宠物汽车吊床/, "宠物汽车吊床 狗狗车载垫"],
    [/宠物笼子/, "宠物笼子 狗笼 猫笼"],
    [/宠物瓶/, "宠物饮水瓶 水壶"],
    [/宠物门/, "宠物门 狗门 猫门"],
    [/宠物帐篷/, "宠物帐篷 猫窝 狗窝"],
    [/宠物零食包/, "宠物零食包 训练腰包"],
    [/宠物训练用品/, "宠物训练用品 训狗"],
    [/鸟类及啮齿动物喂食器/, "鸟类 啮齿动物 喂食器"],
    [/鸟笼站台/, "鸟笼站台 鹦鹉站架"],
    [/笼子配件/, "笼子配件 宠物"],
    [/鱼缸潜水泵/, "鱼缸潜水泵 小型"],
    [/鱼缸打气泵/, "鱼缸打气泵 氧气泵"],
    [/鱼缸\/饲养缸灯具/, "鱼缸灯 水族灯 支架"],
    [/鱼缸\/饲养缸装饰/, "鱼缸装饰 水族造景"],
    [/鱼缸\/饲养缸配件/, "鱼缸配件 水族"],
    [/鱼缸\/饲养缸过滤器/, "鱼缸过滤器 水族过滤"],
    [/鱼缸过滤器填充物/, "鱼缸过滤材料 滤材"],
    [/鱼缸热水器|饲养缸加热器/, "鱼缸加热棒 加热器"],
    [/鱼缸消毒器/, "鱼缸消毒器 水族"],
  ];
  for (const [regex, keyword] of rules) {
    if (regex.test(zh)) return keyword;
  }
  return zh;
}

function modelTokens(title) {
  const tokens = String(title || "")
    .match(/\b[A-ZА-Я]{1,8}[- ]?\d{2,6}[A-ZА-Я]?\b|\b\d{3,6}[A-Z]?\b|\b\d{1,2}\/\d{1,2}\b/gi) || [];
  return [...new Set(tokens.map((t) => t.toUpperCase()).filter((t) => !/^\d{1,2}$/.test(t)))].slice(0, 3);
}

async function readOriginalRows() {
  const input = await FileBlob.load(originalPath);
  const wb = await SpreadsheetFile.importXlsx(input);
  const values = wb.worksheets.getItem("Data").getUsedRange().values;
  const idx = headerIndexes(values[0]);
  return values.slice(1).map((row, offset) => ({
    rank: offset + 1,
    sku: normSku(row[idx.SKU]),
    title: row[idx["标题"]],
    category: row[idx["类目"]],
  })).filter((row) => row.sku);
}

function decodeDuckUrl(url) {
  try {
    const parsed = new URL(url);
    const uddg = parsed.searchParams.get("uddg");
    return uddg ? decodeURIComponent(uddg) : url;
  } catch {
    return url;
  }
}

function parseResults(markdown) {
  const out = [];
  const seen = new Set();
  const headingRegex = /^## \[(.+?)\]\((.+?)\)/gm;
  let match;
  while ((match = headingRegex.exec(markdown))) {
    const title = match[1].replace(/\\\[/g, "[").replace(/\\\]/g, "]").trim();
    const target = decodeDuckUrl(match[2]);
    const offer = target.match(/https?:\/\/detail\.1688\.com\/offer\/(\d+)\.html/i);
    if (!offer || seen.has(offer[1])) continue;
    seen.add(offer[1]);
    out.push({ link: `https://detail.1688.com/offer/${offer[1]}.html`, subject: title });
  }
  const directRegex = /https?:\/\/detail\.1688\.com\/offer\/(\d+)\.html/gi;
  while ((match = directRegex.exec(markdown))) {
    if (seen.has(match[1])) continue;
    seen.add(match[1]);
    out.push({ link: `https://detail.1688.com/offer/${match[1]}.html`, subject: "" });
  }
  return out;
}

const resultCache = new Map();
async function searchDuckDuckGo(keyword) {
  if (resultCache.has(keyword)) return resultCache.get(keyword);
  const q = `site:detail.1688.com/offer/ ${keyword} 1688`;
  const url = `https://r.jina.ai/http://duckduckgo.com/html/?q=${encodeURIComponent(q)}`;
  try {
    const { stdout } = await execFileAsync("/usr/bin/curl", [
      "-L",
      "--compressed",
      "--silent",
      "--show-error",
      "--max-time",
      "25",
      "-A",
      "Mozilla/5.0",
      url,
    ], { maxBuffer: 1024 * 1024 * 3 });
    const text = stdout;
    const parsed = parseResults(text).slice(0, 5);
    resultCache.set(keyword, parsed);
    return parsed;
  } catch (error) {
    console.warn(`duckduckgo failed "${keyword}": ${error.message}`);
    resultCache.set(keyword, []);
    return [];
  }
}

const matches = JSON.parse(await fs.readFile(matchesPath, "utf8"));
const rows = await readOriginalRows();
let searched = 0;
let updated = 0;

for (const row of rows) {
  const current = matches[row.sku] || {};
  if ((current.links || []).length > 0) continue;

  const baseKeyword = categoryKeyword(row.category);
  if (!baseKeyword) continue;
  const models = modelTokens(row.title);
  const queries = models.length ? [`${baseKeyword} ${models.join(" ")}`, baseKeyword] : [baseKeyword];

  let offers = [];
  let usedKeyword = "";
  for (const keyword of queries) {
    searched += 1;
    offers = await searchDuckDuckGo(keyword);
    usedKeyword = keyword;
    if (offers.length) break;
    await sleep(Number(process.env.DDG_DELAY_MS || 700));
  }

  if (offers.length) {
    const links = offers.map((offer) => offer.link);
    matches[row.sku] = {
      status: links.length >= 5 ? "搜索引擎补充完成" : "搜索引擎补充不足5个",
      reason: `DuckDuckGo 搜索关键词「${usedKeyword}」找到 ${offers.length} 个 1688 候选；取前 ${links.length} 个。原状态：${current.status || "无"}`,
      links,
      scores: Array.from({ length: links.length }, () => "搜索引擎"),
      subjects: offers.map((offer) => offer.subject),
      search_keyword: usedKeyword,
    };
    updated += 1;
  } else {
    matches[row.sku] = {
      ...current,
      status: current.status || "搜索引擎无结果",
      reason: `${current.reason || ""}；DuckDuckGo 搜索关键词「${queries.join(" / ")}」未返回 1688 候选。`.replace(/^；/, ""),
      links: current.links || [],
      scores: current.scores || [],
    };
  }

  if ((updated + searched) % 10 === 0) {
    await fs.writeFile(matchesPath, JSON.stringify(matches, null, 2));
    await fs.writeFile(imageMatchesPath, JSON.stringify(matches, null, 2));
    console.log(JSON.stringify({ searched, updated }, null, 2));
  }
  await sleep(Number(process.env.DDG_DELAY_MS || 700));
}

await fs.writeFile(matchesPath, JSON.stringify(matches, null, 2));
await fs.writeFile(imageMatchesPath, JSON.stringify(matches, null, 2));
console.log(JSON.stringify({ searched, updated, total: Object.keys(matches).length }, null, 2));
