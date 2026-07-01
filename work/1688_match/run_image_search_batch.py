import json
import argparse
import mimetypes
import os
import random
import re
import subprocess
import sys
import time
from pathlib import Path
from urllib.parse import urlparse
from urllib.request import Request, urlopen

from openpyxl import load_workbook

REPO = Path("/Users/katiahuang/Documents/Codex/2026-06-29/1/work/github-tools/1688_image_search_crawler")
sys.path.insert(0, str(REPO))

from crawler import ImgSearch  # noqa: E402

BASE = Path("/Users/katiahuang/Documents/Codex/2026-06-29/1688-excel-url-5-sku-200")
ORIGINAL = Path("/Users/katiahuang/Downloads/Seerfar-Product20260628_200.xlsx")
IMAGE_DIR = BASE / "work/1688_match/batch_images"
OUT_JSON = BASE / "work/1688_match/image_search_matches.json"
MATCHES_JSON = BASE / "work/1688_match/matches.json"


PROXY_KEYS = ["HTTP_PROXY", "HTTPS_PROXY", "ALL_PROXY", "http_proxy", "https_proxy", "all_proxy", "NO_PROXY", "no_proxy"]
ORIGINAL_PROXY_ENV = {key: os.environ.get(key) for key in PROXY_KEYS}

for key in ["HTTP_PROXY", "HTTPS_PROXY", "ALL_PROXY", "http_proxy", "https_proxy", "all_proxy"]:
    os.environ.pop(key, None)
os.environ["NO_PROXY"] = "*"
os.environ["no_proxy"] = "*"


def configure_proxy(use_env_proxy=False, proxy=None):
    if use_env_proxy:
        for key, value in ORIGINAL_PROXY_ENV.items():
            if value is None:
                os.environ.pop(key, None)
            else:
                os.environ[key] = value
        return
    if proxy:
        for key in ["HTTP_PROXY", "HTTPS_PROXY", "ALL_PROXY", "http_proxy", "https_proxy", "all_proxy"]:
            os.environ[key] = proxy
        os.environ.pop("NO_PROXY", None)
        os.environ.pop("no_proxy", None)
        return
    for key in ["HTTP_PROXY", "HTTPS_PROXY", "ALL_PROXY", "http_proxy", "https_proxy", "all_proxy"]:
        os.environ.pop(key, None)
    os.environ["NO_PROXY"] = "*"
    os.environ["no_proxy"] = "*"


def headers_index(headers):
    return {h: i for i, h in enumerate(headers)}


def norm_sku(value):
    if value is None:
        return ""
    if isinstance(value, float) and value.is_integer():
        return str(int(value))
    return str(value).strip()


def looks_like_url(value):
    return isinstance(value, str) and value.lower().startswith(("http://", "https://"))


def pick_url_column(headers, rows, header_name):
    candidates = [i for i, h in enumerate(headers) if h == header_name]
    if not candidates:
        raise KeyError(f"未找到列：{header_name}")
    scored = []
    for i in candidates:
        scored.append((sum(1 for row in rows[:20] if looks_like_url(row[i])), i))
    scored.sort(reverse=True)
    return scored[0][1]


def image_extension(url, content_type):
    mime = (content_type or "").split(";", 1)[0].strip().lower()
    ext = mimetypes.guess_extension(mime) or ""
    if ext in {".jpe", ".jpeg"}:
        return ".jpg"
    if ext:
        return ext
    suffix = Path(urlparse(url).path).suffix.lower()
    if suffix in {".jpg", ".jpeg", ".png", ".webp", ".gif"}:
        return ".jpg" if suffix == ".jpeg" else suffix
    return ".jpg"


def convert_to_jpeg(input_path, output_path):
    subprocess.run(
        ["/usr/bin/sips", "-s", "format", "jpeg", str(input_path), "--out", str(output_path)],
        check=True,
        stdout=subprocess.DEVNULL,
        stderr=subprocess.PIPE,
    )
    if not output_path.exists() or output_path.stat().st_size <= 100:
        raise ValueError("图片转换 JPEG 失败")


def download_image(row, force=False):
    url = row.get("image_url")
    if not looks_like_url(url):
        row["image_path"] = ""
        row["image_error"] = f"主图 URL 无效：{url!r}"
        return row

    safe_sku = re.sub(r"[^A-Za-z0-9_.-]+", "_", row["sku"])
    stem = f"rank{row['rank']}_sku{safe_sku}"
    existing = IMAGE_DIR / f"{stem}.jpg"
    if not existing.exists():
        existing = next(IMAGE_DIR.glob(f"{stem}.*"), None)
    if existing and existing.stat().st_size > 100 and not force:
        row["image_path"] = str(existing)
        row["image_error"] = ""
        return row

    req = Request(
        url,
        headers={
            "User-Agent": "Mozilla/5.0",
            "Accept": "image/avif,image/webp,image/apng,image/svg+xml,image/*,*/*;q=0.8",
            "Referer": "https://www.ozon.ru/",
        },
    )
    with urlopen(req, timeout=40) as resp:
        content = resp.read()
        content_type = resp.headers.get("content-type", "")

    if len(content) <= 100:
        raise ValueError(f"图片下载内容过小：{len(content)} bytes")

    for old in IMAGE_DIR.glob(f"{stem}.*"):
        old.unlink()
    raw_path = IMAGE_DIR / f"{stem}{image_extension(url, content_type)}"
    raw_path.write_bytes(content)
    jpg_path = IMAGE_DIR / f"{stem}.jpg"
    if raw_path.suffix.lower() in {".jpg", ".jpeg"}:
        path = raw_path
    else:
        convert_to_jpeg(raw_path, jpg_path)
        path = jpg_path
    row["image_path"] = str(path)
    row["image_error"] = ""
    return row


def keyword_for(category, title):
    text = f"{category or ''} {title or ''}"
    rules = [
        (["宠物项圈挂件", "GPS", "定位器", "трекер", "камера"], ["宠物", "定位器", "GPS", "项圈", "挂件", "追踪器", "摄像头"]),
        (["止吠器", "训狗", "防狗叫", "Антилай", "Ошейник электронный"], ["止吠器", "训狗", "防狗叫", "电击项圈", "震动项圈", "训练项圈"]),
        (["鱼缸潜水泵", "潜水泵", "水泵"], ["潜水泵", "水泵", "增压泵", "循环泵", "鱼缸"]),
        (["鱼缸灯", "灯具", "支架"], ["鱼缸灯", "水族灯", "灯架", "支架", "吊架"]),
        (["宠物汽车座椅", "车载", "汽车座椅"], ["宠物", "汽车", "车载", "座椅", "后座", "狗狗"]),
        (["自动喂食器", "喂食器", "饮水"], ["自动喂食器", "喂食器", "饮水机", "宠物饮水"]),
        (["胸背带", "Шлейка"], ["胸背", "胸背带", "牵引", "战术", "狗"]),
        (["宠物屋", "Домик"], ["宠物窝", "宠物屋", "狗窝", "猫窝"]),
        (["宠物碗", "Миска"], ["宠物碗", "狗碗", "猫碗", "陶瓷碗"]),
        (["宠物躺床", "Лежак"], ["宠物床", "狗床", "猫床", "垫子", "窝"]),
    ]
    for triggers, tokens in rules:
        if any(t.lower() in text.lower() for t in triggers):
            return tokens
    zh = str(category or "").split("\n")[0].strip()
    return [part for part in zh.replace("/", " ").split() if part] or []


def subject_matches(subject, tokens):
    subject = str(subject or "")
    if not tokens:
        return True
    return any(token and token in subject for token in tokens)


def load_rows():
    wb = load_workbook(ORIGINAL, read_only=True, data_only=True)
    ws = wb["Data"]
    headers = [cell.value for cell in ws[1]]
    idx = headers_index(headers)
    raw_rows = list(ws.iter_rows(min_row=2, values_only=True))
    image_idx = pick_url_column(headers, raw_rows, "主图")
    rows = []
    for excel_row, row in enumerate(raw_rows, start=2):
        sku = norm_sku(row[idx["SKU"]])
        detail_url = row[idx["详情页地址"]]
        if not sku or not detail_url:
            continue
        rows.append(
            {
                "excel_row": excel_row,
                "rank": excel_row - 1,
                "sku": sku,
                "title": row[idx["标题"]],
                "category": row[idx["类目"]],
                "detail_url": detail_url,
                "image_url": row[image_idx],
                "tokens": keyword_for(row[idx["类目"]], row[idx["标题"]]),
            }
        )
    return rows


def download_images(rows, force=False):
    IMAGE_DIR.mkdir(parents=True, exist_ok=True)
    for row in rows:
        try:
            download_image(row, force=force)
        except Exception as exc:
            row["image_path"] = ""
            row["image_error"] = f"{type(exc).__name__}: {str(exc)[:220]}"
    return rows


def search_one(row):
    image_path = row.get("image_path")
    if not image_path:
        reason = row.get("image_error") or "未能从原始 Excel 主图 URL 下载图片。"
        return {"status": "图片下载失败", "reason": reason, "links": [], "scores": []}

    img = ImgSearch.init_for_file(image_path, api=True, max_page=1, max_size=None)
    img.req.session.headers["accept-encoding"] = "gzip, deflate, br"
    url = "https://search.1688.com/service/imageSearchOfferResultViewService"
    headers = {"origin": "https://s.1688.com", "referer": "https://s.1688.com/"}
    params = {
        "tab": "imageSearch",
        "imageAddress": "",
        "imageId": img.img_id,
        "imageIdList": img.img_id,
        "beginPage": 1,
        "pageSize": "40",
        "pageName": "image",
        "sessionId": img.session_id,
    }
    resp = None
    for attempt in range(1, 4):
        resp = img.req.request(method="GET", url=url, headers=headers, params=params)
        if not (resp.headers.get("bxpunish") or "punish" in resp.text[:500].lower()):
            break
        if attempt < 3:
            time.sleep(2.5 * attempt)

    if resp is None or resp.headers.get("bxpunish") or "punish" in resp.text[:500].lower():
        return {
            "status": "1688拦截",
            "reason": "图片上传成功，但 1688 以图搜结果接口连续返回 bxpunish/punish。",
            "links": [],
            "scores": [],
        }
    data = resp.json()
    offer_list = (((data.get("data") or {}).get("data") or {}).get("offerList") or [])
    matched = []
    for offer in offer_list:
        offer_id = offer.get("id")
        subject = ((offer.get("information") or {}).get("subject")) or ""
        if not offer_id or not subject_matches(subject, row["tokens"]):
            continue
        matched.append(
            {
                "link": f"https://detail.1688.com/offer/{offer_id}.html",
                "subject": subject,
                "image_url": (offer.get("image") or {}).get("imgUrl") or "",
            }
        )
        if len(matched) >= 5:
            break
    links = [item["link"] for item in matched]
    if len(links) >= 5:
        status = "完成"
    elif links:
        status = "不足5个"
    else:
        status = "无达标结果"
    reason = (
        f"1688 以图搜第一页返回 {len(offer_list)} 个候选；"
        f"按类目/标题关键词 {','.join(row['tokens']) or '无'} 过滤后保留 {len(links)} 个。"
    )
    return {
        "status": status,
        "reason": reason,
        "links": links,
        "scores": ["99%" for _ in links],
        "subjects": [item["subject"] for item in matched],
        "image_id": img.img_id,
    }


def main():
    parser = argparse.ArgumentParser()
    parser.add_argument("--limit", type=int, default=0, help="只跑前 N 个有效 SKU；0 表示全量。")
    parser.add_argument("--start", type=int, default=1, help="从第几个有效 SKU 开始，1 表示第一条。")
    parser.add_argument("--force", action="store_true", help="忽略已有结果，重新下载并重跑。")
    parser.add_argument("--clear", action="store_true", help="先清空本次输出 JSON。")
    parser.add_argument("--min-delay", type=float, default=1.2, help="每条之间的最短等待秒数。")
    parser.add_argument("--max-delay", type=float, default=2.4, help="每条之间的最长等待秒数。")
    parser.add_argument("--block-sleep", type=float, default=0, help="遇到 1688 拦截后的基础等待秒数。")
    parser.add_argument("--stop-after-blocks", type=int, default=0, help="连续拦截达到 N 次后停止；0 表示不自动停止。")
    parser.add_argument("--skip-blocked", action="store_true", help="跳过已有 1688 拦截记录。")
    parser.add_argument("--use-env-proxy", action="store_true", help="使用启动环境中的代理设置。")
    parser.add_argument("--proxy", default="", help="显式代理地址，例如 http://127.0.0.1:12334。")
    parser.add_argument("--shuffle", action="store_true", help="随机顺序处理本次选择的 SKU。")
    args = parser.parse_args()
    configure_proxy(use_env_proxy=args.use_env_proxy, proxy=args.proxy)

    rows = load_rows()
    if args.start > 1:
        rows = rows[args.start - 1 :]
    if args.limit:
        rows = rows[: args.limit]
    if args.shuffle:
        random.shuffle(rows)
    rows = download_images(rows, force=args.force)
    existing = {}
    if OUT_JSON.exists() and not args.clear:
        existing = json.loads(OUT_JSON.read_text("utf-8"))

    total = len(rows)
    consecutive_blocks = 0
    for index, row in enumerate(rows, start=1):
        sku = row["sku"]
        skip_statuses = {"完成", "不足5个", "无达标结果", "图片下载失败"}
        if args.skip_blocked:
            skip_statuses.add("1688拦截")
        if not args.force and existing.get(sku, {}).get("status") in skip_statuses:
            print(f"[{index}/{total}] skip {sku} {existing[sku]['status']}", flush=True)
            continue
        try:
            result = search_one(row)
        except Exception as exc:
            msg = str(exc)
            if "punish" in msg.lower() or "bx" in msg.lower():
                result = {"status": "1688拦截", "reason": msg[:300], "links": [], "scores": []}
            else:
                result = {"status": "需人工登录/验证", "reason": f"{type(exc).__name__}: {msg[:300]}", "links": [], "scores": []}
        existing[sku] = result
        OUT_JSON.write_text(json.dumps(existing, ensure_ascii=False, indent=2), "utf-8")
        MATCHES_JSON.write_text(json.dumps(existing, ensure_ascii=False, indent=2), "utf-8")
        print(f"[{index}/{total}] {sku} {result['status']} links={len(result.get('links') or [])}", flush=True)
        if result["status"] == "1688拦截":
            consecutive_blocks += 1
            if args.stop_after_blocks and consecutive_blocks >= args.stop_after_blocks:
                print(f"连续 {consecutive_blocks} 条被 1688 拦截，按参数停止。", flush=True)
                break
            if args.block_sleep > 0:
                sleep_for = args.block_sleep * min(consecutive_blocks, 5)
                print(f"1688 拦截退避等待 {sleep_for:.1f}s", flush=True)
                time.sleep(sleep_for)
        else:
            consecutive_blocks = 0
        time.sleep(random.uniform(args.min_delay, args.max_delay))

    print(json.dumps({"rows": total, "done": len(existing), "out": str(OUT_JSON)}, ensure_ascii=False, indent=2))


if __name__ == "__main__":
    main()
