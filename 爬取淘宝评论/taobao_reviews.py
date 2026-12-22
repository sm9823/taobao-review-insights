#!/usr/bin/env python3
# -*- coding: utf-8 -*-
"""
淘宝/天猫商品评论采集器（真实 Chrome + 手动登录 + 监听 mtop 接口）

用法：
  1) 安装依赖：pip install playwright
  2) 关闭所有 Chrome，然后用独立目录+调试端口启动一个 Chrome：
     "C:\\Program Files\\Google\\Chrome\\Application\\chrome.exe" ^
       --remote-debugging-port=9222 ^
       --user-data-dir="C:\\chrome-taobao"
     在这个窗口里登录淘宝。
  3) 运行：
     - PyCharm 直接点运行，在底部 Run 窗口输入商品链接，再输入商品品类；
     - 或在终端运行：python taobao_reviews.py "商品链接" --max-pages 30
  4) 结果输出到 taobao_reviews.csv / taobao_reviews.json（同名文件已存在时会保留旧数据并合并追加）

说明：
  - 不自己计算签名，完全由页面自己发请求，脚本只监听并收集响应。
  - 兼容新版天猫详情页：先点“查看全部评价”，再在评价面板里滚动加载更多。

脚本目录与调试端口：
  - 本脚本位于：C:\\Users\\夏紫轩\\Desktop\\Python\\基于真实淘宝评论的不同品牌充电宝用户关注点对比分析 - 副本\\爬取淘宝评论
  - 终端运行时先进入该目录：cd "C:\\Users\\夏紫轩\\Desktop\\Python\\基于真实淘宝评论的不同品牌充电宝用户关注点对比分析 - 副本\\爬取淘宝评论"
  - 脚本通过 CDP 地址 http://127.0.0.1:9222 连接本机 Chrome。
  - Chrome 必须带 --remote-debugging-port=9222 和独立配置目录启动：
      "C:\\Program Files\\Google\\Chrome\\Application\\chrome.exe" ^
        --remote-debugging-port=9222 --user-data-dir="C:\\chrome-taobao" --no-first-run
  - 需要查看更详细的安装、端口检查、运行参数和常见问题，请打开同目录下的
    taobao_reviews_使用说明.md。
"""
from __future__ import annotations

import argparse
import csv
import json
import time
from pathlib import Path

from playwright.sync_api import sync_playwright

CDP_URL = "http://127.0.0.1:9222"
API_KEY = "rate.detaillist.get"

records: dict[str, dict] = {}
meta = {"total": None, "has_next": True}
api_hits = 0

REVIEW_FIELDS = [
    "cat", "rateId", "rateDate", "rateContent", "skuInfo", "userNick", "userStar",
    "appendContent", "rateType", "sellerReply", "rateTags", "images", "appendImages",
]


def unwrap_json(text: str):
    text = (text or "").strip()
    if not text:
        return None
    if text[0] not in "{[":
        i = text.find("(")
        j = text.rfind(")")
        if i != -1 and j != -1:
            text = text[i + 1:j]
    return json.loads(text)


def normalize(r: dict) -> dict:
    """新版 6.0 接口字段 (feedback/id/feedbackDate) 与老字段做兼容。"""
    images = r.get("images") or r.get("feedPicPathList") or []
    if isinstance(images, str):
        try:
            images = json.loads(images)
        except Exception:
            images = [images]
    row = {
        "rateId": r.get("rateId") or r.get("id") or "",
        "rateDate": r.get("rateDate") or r.get("feedbackDate") or r.get("createTime") or "",
        "rateContent": r.get("rateContent") or r.get("feedback") or "",
        "skuInfo": r.get("skuInfo") or r.get("skuValueStr") or "",
        "userNick": r.get("userNick") or "",
        "userStar": r.get("userStar") or "",
        "appendContent": r.get("appendContent") or "",
        "appendImages": r.get("appendImages") or [],
        "rateType": r.get("rateType") or "",
        "sellerReply": r.get("sellerReply") or r.get("reply") or "",
        "rateTags": r.get("rateTags") or r.get("rateTagList") or [],
        "images": images,
        "raw": r,
    }
    return row


def record_key(row: dict) -> str:
    rid = row.get("rateId")
    if rid:
        return str(rid)
    return "|".join(str(row.get(k, "")) for k in ("rateDate", "rateContent", "userNick"))[:160]


def on_response(resp):
    global api_hits
    if API_KEY not in resp.url:
        return
    try:
        data = unwrap_json(resp.text()) or {}
    except Exception:
        return
    api_hits += 1
    payload = data.get("data") or {}
    rate_list = payload.get("rateList") or []
    if isinstance(rate_list, str):
        try:
            rate_list = json.loads(rate_list)
        except Exception:
            rate_list = []
    total = payload.get("total") or payload.get("feedAllCount")
    if total is not None:
        meta["total"] = total
    if payload.get("hasNext") is not None:
        meta["has_next"] = bool(payload.get("hasNext"))
    new = 0
    for r in rate_list:
        if not isinstance(r, dict):
            continue
        row = normalize(r)
        k = record_key(row)
        if k and k not in records:
            records[k] = row
            new += 1
    print(f"[接口#{api_hits}] 返回 {len(rate_list)} 条，新增 {new} 条，累计 {len(records)} 条，"
          f"hasNext={meta['has_next']}", flush=True)


def wait_until(predicate, timeout=20.0, interval=0.4, page=None):
    """等待条件成立；传入 page 用 Playwright 的等待来驱动事件循环（响应回调才会执行）。"""
    end = time.time() + timeout
    while time.time() < end:
        if predicate():
            return True
        if page is not None:
            page.wait_for_timeout(int(interval * 1000))
        else:
            time.sleep(interval)
    return predicate()


def scroll_page(page, fractions=(0.35, 0.55, 0.75, 1.0)):
    for f in fractions:
        try:
            page.evaluate("window.scrollTo(0, document.body.scrollHeight * %s)" % f)
        except Exception:
            pass
        page.wait_for_timeout(700)


def open_all_reviews(page, timeout=15.0) -> bool:
    end = time.time() + timeout
    while time.time() < end:
        for label in ("查看全部评价", "查看全部评论", "全部评价"):
            try:
                loc = page.get_by_text(label, exact=False).first
                if loc.count() and loc.is_visible():
                    loc.click(timeout=5000)
                    return True
            except Exception:
                continue
        page.wait_for_timeout(500)
    return False


def find_review_scroller(page):
    """在页面里找到可滚动的评价容器，并挂到 window.__reviewScroller。"""
    return page.evaluate(
        """() => {
          const els = [...document.querySelectorAll('*')].filter(e => {
            const cs = getComputedStyle(e);
            return (cs.overflowY === 'auto' || cs.overflowY === 'scroll')
              && e.scrollHeight > e.clientHeight + 50 && e.clientHeight > 100;
          });
          els.sort((a, b) => b.scrollHeight - a.scrollHeight);
          const el = els.find(e => /评价|追评/.test(e.innerText || '')) || els[0];
          if (!el) return null;
          window.__reviewScroller = el;
          return {
            cls: String(el.className).slice(0, 100),
            scrollHeight: el.scrollHeight,
            clientHeight: el.clientHeight,
            scrollTop: el.scrollTop
          };
        }"""
    )


def scroll_review_panel(page, attempt=0) -> bool:
    """分两步滚到底：先回退一点再拉到底，确保触发 scroll 监听。"""
    ok = page.evaluate(
        """() => {
          const el = window.__reviewScroller;
          if (!el) return false;
          el.scrollTop = Math.max(0, el.scrollHeight - el.clientHeight - 600);
          return true;
        }"""
    )
    page.wait_for_timeout(300)
    ok = page.evaluate(
        """() => {
          const el = window.__reviewScroller;
          if (!el) return false;
          el.scrollTop = el.scrollHeight;
          el.dispatchEvent(new Event('scroll', { bubbles: true }));
          return true;
        }"""
    )
    return ok


def challenge_visible(page) -> bool:
    try:
        return page.locator(".J_MIDDLEWARE_FRAME_WIDGET").count() > 0
    except Exception:
        return False


def flatten_value(v):
    if isinstance(v, (list, dict)):
        try:
            return json.dumps(v, ensure_ascii=False)
        except Exception:
            return str(v)
    return v


def export(prefix: str, category: str = ""):
    rows = []
    for record in records.values():
        row = dict(record)
        row["cat"] = category
        rows.append(row)

    out_json = Path(prefix + ".json")
    out_csv = Path(prefix + ".csv")

    existing_rows = []
    if out_json.exists() and out_json.stat().st_size > 0:
        try:
            loaded = json.loads(out_json.read_text(encoding="utf-8"))
            if isinstance(loaded, list):
                existing_rows = [r for r in loaded if isinstance(r, dict)]
        except Exception as problem:
            print(f"[警告] 读取已有 JSON 失败，将尝试从 CSV 读取旧数据：{problem}")
    if not existing_rows and out_csv.exists() and out_csv.stat().st_size > 0:
        with out_csv.open("r", encoding="utf-8-sig", newline="") as f:
            existing_rows = list(csv.DictReader(f))

    merged: dict[str, dict] = {}
    for old in existing_rows:
        key = record_key(old)
        if key:
            merged[key] = old
    existing_count = len(merged)

    added = 0
    for row in rows:
        key = record_key(row)
        if key in merged:
            old = merged[key]
            for field, value in row.items():
                if field == "raw":
                    continue
                if not str(old.get(field, "") or "").strip() and str(value or "").strip():
                    old[field] = value
        else:
            merged[key] = row
            added += 1

    merged_rows = list(merged.values())

    existing_header = []
    if out_csv.exists() and out_csv.stat().st_size > 0:
        with out_csv.open("r", encoding="utf-8-sig", newline="") as f:
            existing_header = list(csv.DictReader(f).fieldnames or [])

    if existing_header:
        cols = list(existing_header)
        if "cat" not in cols:
            cols.insert(0, "cat")
        for field in REVIEW_FIELDS:
            if field not in cols and any(
                r.get(field) not in (None, "", [], {}) for r in merged_rows
            ):
                cols.append(field)
    else:
        cols = [c for c in REVIEW_FIELDS if any(
            r.get(c) not in (None, "", [], {}) for r in merged_rows
        )] or list(REVIEW_FIELDS)

    out_json.write_text(json.dumps(merged_rows, ensure_ascii=False, indent=2), encoding="utf-8")
    with out_csv.open("w", encoding="utf-8-sig", newline="") as f:
        w = csv.DictWriter(f, fieldnames=cols, extrasaction="ignore")
        w.writeheader()
        for r in merged_rows:
            w.writerow({c: flatten_value(r.get(c, "")) for c in cols})

    print(f"\n本次采集 {len(rows)} 条，已有 {existing_count} 条，新增 {added} 条，"
          f"当前总计 {len(merged_rows)} 条")
    print(f"已保存 CSV：{out_csv}")
    print(f"已保存 JSON：{out_json}")


def main():
    ap = argparse.ArgumentParser(description="淘宝商品评论采集（真实 Chrome 登录态）")
    ap.add_argument("url", nargs="?", default=None,
                    help="商品详情页 URL；不传时会在运行窗口里提示手动输入")
    ap.add_argument("--category", default=None,
                    help="商品品类，例如：充电宝；不传时会在输入链接后提示输入")
    ap.add_argument("--max-pages", type=int, default=30, help="最多加载多少个评论响应页（每页约20条，默认30）")
    ap.add_argument("--out", default="taobao_reviews", help="输出文件名前缀")
    ap.add_argument("--per-page-wait", type=float, default=6.0, help="每次滚动后等待接口响应的秒数")
    args = ap.parse_args()

    if not args.url:
        args.url = input("请输入淘宝商品链接：").strip().strip('"').strip("'")
        if not args.url:
            print("未输入链接，程序结束。")
            return
    if not args.url.startswith(("http://", "https://")):
        print("链接需要以 http:// 或 https:// 开头，程序结束。")
        return
    if not args.category:
        args.category = input("请输入当前商品所属品类（例如：充电宝）：").strip()
        if not args.category:
            print("未输入品类，程序结束。")
            return

    with sync_playwright() as p:
        try:
            browser = p.chromium.connect_over_cdp(CDP_URL)
        except Exception as e:
            raise SystemExit(
                f"连不上 Chrome（{CDP_URL}）。请先按说明用 --remote-debugging-port=9222 "
                f"--user-data-dir 独立目录启动 Chrome。原始错误：{e}"
            )
        ctx = browser.contexts[0]
        page = ctx.pages[0] if ctx.pages else ctx.new_page()
        page.on("response", on_response)

        print("打开商品页 …", flush=True)
        page.goto(args.url, wait_until="domcontentloaded", timeout=60000)
        page.wait_for_timeout(2500)

        if challenge_visible(page):
            print("检测到淘宝验证浮层，请在弹出的 Chrome 窗口里手动完成验证（最多等待 120 秒）…", flush=True)
            wait_until(lambda: not challenge_visible(page), timeout=120, page=page)

        print("滚动到评价区 …", flush=True)
        scroll_page(page)

        opened = open_all_reviews(page)
        print("点击‘查看全部评价’：" + ("成功" if opened else "未找到/未能点击，直接等待接口"), flush=True)

        if not wait_until(lambda: api_hits > 0, timeout=25, page=page):
            print("未捕获到评论接口。可能是未登录 / 弹了登录框或滑块 / 页面结构变化。")
            print("请在 Chrome 窗口里处理后，脚本会继续等 60 秒 …")
            wait_until(lambda: api_hits > 0, timeout=60, page=page)

        if api_hits == 0:
            print("仍未捕获到评论数据，停止。")
            return

        scroller = None
        for _ in range(20):
            scroller = find_review_scroller(page)
            if scroller:
                break
            page.wait_for_timeout(500)
        print("评价滚动容器：", scroller, flush=True)

        pages = 1
        idle = 0
        while pages < args.max_pages and meta["has_next"]:
            if not scroller:
                print("找不到评价滚动容器，结束。")
                break
            before = api_hits
            got_new = False
            deadline = time.time() + args.per_page_wait + 14
            while time.time() < deadline:
                scroll_review_panel(page, attempt=pages)
                if wait_until(lambda: api_hits > before, timeout=3.0, page=page):
                    got_new = True
                    break
                if challenge_visible(page):
                    print("触发风控验证浮层，请在该 Chrome 窗口手动完成验证 …", flush=True)
                    wait_until(lambda: not challenge_visible(page), timeout=120, page=page)
                page.wait_for_timeout(1000)
            if not got_new:
                idle += 1
                if idle >= 2:
                    print("连续两次滚动没有新响应，结束翻页。")
                    break
                page.wait_for_timeout(1200)
                continue
            idle = 0
            pages += 1
            print(f"—— 已加载第 {pages} 个评论响应页 ——", flush=True)
            page.wait_for_timeout(500)

        export(args.out, args.category)


if __name__ == "__main__":
    main()
