"""不同品牌充电宝用户关注点对比分析：本地 Flask 网页入口。

运行 python app.py，然后打开 http://127.0.0.1:5051。
"""
from __future__ import annotations

import os
import re
import secrets
import threading
import webbrowser
from functools import lru_cache
from io import BytesIO
from pathlib import Path

from flask import Flask, jsonify, render_template, request, send_file, session

from analysis import TOPICS, filter_rows, load_data, make_cloud, summarize
from reports import (
    PROJECT_TITLE,
    build_word,
    excel_bytes,
    generate_analysis,
    offline_analysis_text,
)

BASE = Path(__file__).resolve().parent
PAGE_SIZE = 12
OUTPUT_DIR = Path(os.environ.get("REVIEW_OUTPUT_DIR", "") or (BASE / "输出"))

# 数据文件可以放在项目根目录、爬取子目录或项目上一级目录。
# 同时存在多份时，优先使用最近修改的一份，避免移动文件后读到旧数据。
DATA_CANDIDATES = (
    BASE / "taobao_reviews.csv",
    BASE / "爬取淘宝评论" / "taobao_reviews.csv",
    BASE.parent / "taobao_reviews.csv",
)
ENV_DATA = os.environ.get("REVIEW_DATA", "").strip()

app = Flask(__name__)
app.secret_key = secrets.token_hex(32)
app.config.update(
    MAX_CONTENT_LENGTH=16384,
    SESSION_COOKIE_HTTPONLY=True,
    SESSION_COOKIE_SAMESITE="Strict",
)


def save_output_file(filename: str, data) -> Path:
    """把下载文件同时复制到项目的 输出 文件夹。"""
    safe_name = re.sub(r'[<>:"/\\|?*\x00-\x1f]+', "_", filename).strip(" .") or "output"
    OUTPUT_DIR.mkdir(parents=True, exist_ok=True)
    path = OUTPUT_DIR / safe_name
    if hasattr(data, "getvalue"):
        data = data.getvalue()
    if isinstance(data, bytearray):
        data = bytes(data)
    path.write_bytes(data)
    return path


def data_path():
    """返回当前应读取的 CSV 路径。"""
    if ENV_DATA:
        return Path(ENV_DATA)
    existing = [path for path in DATA_CANDIDATES if path.exists()]
    if existing:
        return max(existing, key=lambda path: path.stat().st_mtime_ns)
    return DATA_CANDIDATES[-1]


def dataset():
    path = data_path()
    if not path.exists():
        searched = "、".join(str(item) for item in DATA_CANDIDATES)
        raise ValueError(
            f"找不到评论 CSV：{path.name}。已查找：{searched}。"
            "请把 taobao_reviews.csv 放在项目目录、爬取淘宝评论子目录或项目上一级目录。"
        )
    return load_data(str(path), path.stat().st_mtime_ns)


@lru_cache(maxsize=16)
def dashboard(path, modified, brand):
    rows, cleaning = load_data(path, modified)
    summary = summarize(rows, cleaning, brand)
    frequencies = tuple((item["word"], item["count"]) for item in summary["keywords"])
    cloud = make_cloud(frequencies, brand)
    return summary, cloud


def current_dashboard(brand):
    path = data_path()
    return dashboard(str(path), path.stat().st_mtime_ns, brand)


def _capacity_sort_key(value):
    if value == "未标注":
        return (1, 0)
    match = re.search(r"\d+", value or "")
    return (0, -int(match.group()) if match else 0)


def selected_filters(values, rows):
    brands = {row["brand"] for row in rows}
    brand = (values.get("brand") or "全部").strip()
    if brand not in brands and brand != "全部":
        raise ValueError("这个品牌不存在，请重新选择。")

    topic = (values.get("topic") or "").strip()
    if topic and topic not in TOPICS:
        raise ValueError("关注点话题不存在，请重新选择。")

    keyword = (values.get("keyword") or "").strip()[:80]
    capacity_values = {row["capacity"] for row in rows}
    capacity = (values.get("capacity") or "").strip()
    if capacity and capacity not in capacity_values:
        raise ValueError("购买规格不存在，请重新选择。")

    return {"brand": brand, "keyword": keyword, "topic": topic, "capacity": capacity}


@app.after_request
def add_safety_headers(response):
    response.headers["Cache-Control"] = "no-store"
    response.headers["X-Content-Type-Options"] = "nosniff"
    response.headers["Referrer-Policy"] = "same-origin"
    return response


@app.get("/")
def index():
    error = ""
    try:
        rows, _ = dataset()
    except (ValueError, OSError, UnicodeError) as problem:
        return "无法读取数据：" + str(problem), 400, {"Content-Type": "text/plain; charset=utf-8"}

    try:
        filters = selected_filters(request.args, rows)
    except ValueError as problem:
        error = str(problem)
        filters = {"brand": "全部", "keyword": "", "topic": "", "capacity": ""}

    summary, (svg, _, cloud_error) = current_dashboard(filters["brand"])
    matches = filter_rows(rows, **filters)
    pages = max(1, (len(matches) + PAGE_SIZE - 1) // PAGE_SIZE)
    try:
        page = min(max(1, int(request.args.get("page", 1))), pages)
    except ValueError:
        page = 1

    evidence = {
        "rows": matches[(page - 1) * PAGE_SIZE: page * PAGE_SIZE],
        "total": len(matches),
        "page": page,
        "pages": pages,
    }
    session.setdefault("csrf_token", secrets.token_urlsafe(32))
    brands = sorted({row["brand"] for row in rows})
    capacities = sorted({row["capacity"] for row in rows}, key=_capacity_sort_key)

    return render_template(
        "index.html",
        project_title=PROJECT_TITLE,
        brand=filters["brand"],
        keyword=filters["keyword"],
        topic=filters["topic"],
        capacity=filters["capacity"],
        brands=brands,
        capacities=capacities,
        summary=summary,
        cloud_svg=svg,
        cloud_error=cloud_error,
        evidence=evidence,
        csrf_token=session["csrf_token"],
        error=error,
    )


@app.get("/export.xlsx")
def export_excel():
    try:
        rows, _ = dataset()
        filters = selected_filters(request.args, rows)
        matches = filter_rows(rows, **filters)
        output = excel_bytes(matches, {**filters, "total": len(matches)})
        scope = filters["brand"] if filters["brand"] != "全部" else "全部品牌"
        name = f"{scope}_关注点评论.xlsx"
        save_output_file(name, output)
        output.seek(0)
        return send_file(
            output,
            as_attachment=True,
            download_name=name,
            mimetype="application/vnd.openxmlformats-officedocument.spreadsheetml.sheet",
        )
    except (ValueError, OSError) as problem:
        return jsonify(error=str(problem)), 400


@app.get("/cloud.png")
def cloud_image():
    try:
        rows, _ = dataset()
        brand = selected_filters(request.args, rows)["brand"]
        _, (_, png, error) = current_dashboard(brand)
        if not png:
            return jsonify(error=error), 400
        scope = brand if brand != "全部" else "全部品牌"
        name = f"{scope}_词云.png"
        save_output_file(name, png)
        return send_file(
            BytesIO(png), as_attachment=True,
            download_name=name, mimetype="image/png",
        )
    except (ValueError, OSError) as problem:
        return jsonify(error=str(problem)), 400


@app.post("/report")
def report():
    """生成 Word 报告；API Key 只在本次请求中使用，不写入文件或日志。"""
    token = request.form.get("csrf_token", "")
    if not token or not secrets.compare_digest(token, session.get("csrf_token", "")):
        return jsonify(error="页面已过期，请刷新页面后重新生成。"), 400
    try:
        rows, _ = dataset()
        brand = selected_filters(request.form, rows)["brand"]
        summary, (_, png, _) = current_dashboard(brand)
        mode = request.form.get("mode", "ai")
        if mode not in ("ai", "offline"):
            raise ValueError("请选择 AI 分析或本地统计报告。")
        if mode == "ai":
            key = (request.form.get("api_key") or "").strip()
            model = (request.form.get("model") or "deepseek-chat").strip() or "deepseek-chat"
            analysis_text = generate_analysis(summary, key, model)
        else:
            analysis_text = offline_analysis_text(summary)
        output = build_word(
            summary, analysis_text, cloud_png=png or None,
            ai_generated=(mode == "ai"),
        )
        scope = brand if brand != "全部" else "全部品牌"
        name = f"充电宝品牌关注点_{scope}_{'AI分析' if mode == 'ai' else '统计报告'}.docx"
        save_output_file(name, output)
        output.seek(0)
        return send_file(
            output,
            as_attachment=True,
            download_name=name,
            mimetype="application/vnd.openxmlformats-officedocument.wordprocessingml.document",
        )
    except (ValueError, OSError) as problem:
        return jsonify(error=str(problem)), 400


if __name__ == "__main__":
    print("正在读取和统计充电宝评论，首次启动需要一些时间……", flush=True)
    dataset()
    current_dashboard("全部")
    address = "http://127.0.0.1:5051"
    print("分析系统已准备就绪：" + address, flush=True)
    if os.environ.get("REVIEW_NO_BROWSER") != "1":
        threading.Timer(1.5, lambda: webbrowser.open(address)).start()
    app.run(host="127.0.0.1", port=5051, debug=False)
