"""淘宝评论数据处理：读取 → 清洗 → 分词 → 品牌关注点统计 → 词云。"""
from __future__ import annotations

import ast
import csv
import json
import logging
import re
import xml.etree.ElementTree as ET
from collections import Counter, defaultdict
from datetime import date
from functools import lru_cache
from io import BytesIO
from pathlib import Path
from urllib.parse import urlencode

import jieba
from wordcloud import WordCloud

jieba.setLogLevel(logging.WARNING)

# 在领域内补一些词，避免“自带线”“数显”等被切碎。
for _word in ("自带线", "快充", "数显", "新国标", "充电宝", "充电速度", "充电器",
              "数据线", "兼容性", "发热", "发烫", "续航", "容量", "轻便", "便携",
              "充电功率", "安全认证", "3C认证", "充电协议"):
    jieba.add_word(_word)

STOPWORDS = set("""
的 了 是 我 你 他 她 它 我们 你们 他们 这个 那个 这些 那些 一个 一些 而且 但是 因为 所以
就 都 也 很 比较 特别 非常 真的 感觉 觉得 还有 可以 已经 如果 然后 什么 怎么 这样 那样
时候 东西 商品 产品 买了 购买 里面 外面 起来 一下 有点 这种 以及 对于 通过 进行 可能
需要 看到 这里 那里 现在 以前 以后 就是 只是 一直 还是 不错 没有 不是 这次 上次 自己
知道 今天 觉得 使用 用起来 这款 这一款 挺 更 太 还 又 个 吧 啊 呢 呀 嘛 哦 嗯 非常
挺好 很好 好用 推荐 值得 宝贝 卖家 老板 客服回复 你好 尊敬 用户 您好 一下 一下子
东西 样子 总体 整体 感觉 到手 物流 速度 非常 挺快 真的 确实 一次 复购 很多 比较
""".split())

# 话题规则只表示“评论有没有提到这个话题”，不表示评价是褒义还是贬义。
TOPICS = {
    "充电速度": ("充电快", "充电速度", "快充", "慢充", "充电慢", "快不快", "回血",
                 "半小时", "分钟", "功率", "W快充", "充电效率"),
    "容量续航": ("容量", "续航", "毫安", "mAh", "电量", "耐用", "掉电", "充几次",
                 "充满", "电量显示", "储电", "不耐用"),
    "重量体积": ("重量", "轻便", "很轻", "轻巧", "小巧", "便携", "体积", "尺寸",
                 "轻薄", "口袋", "放包里", "不占地方", "偏重", "有点重", "太重", "很重"),
    "发热安全": ("发热", "发烫", "温度", "散热", "安全", "3C", "新国标", "电芯",
                 "起火", "爆炸", "烫手", "不烫"),
    "兼容协议": ("兼容", "协议", "苹果", "华为", "安卓", "笔记本", "电脑", "PD", "QC",
                 "vivo", "oppo", "荣耀", "iPhone", "Type-C", "C口"),
    "自带线接口": ("自带线", "自带", "数据线", "充电线", "接口", "双口", "三口",
                   "短线", "线材", "不用带线"),
    "外观做工": ("外观", "颜值", "质感", "做工", "材质", "手感", "颜色", "数显",
                 "显示", "漂亮", "好看", "精致", "高级感", "外壳"),
    "价格性价比": ("价格", "性价比", "划算", "便宜", "有点贵", "太贵", "偏贵", "优惠",
                   "活动", "值得", "不值"),
    "物流包装": ("物流", "快递", "发货", "送货", "到货", "包装", "箱子", "配送", "收货"),
    "客服售后": ("客服", "售后", "服务", "退货", "退款", "换货", "态度", "维修", "保修"),
}

LIMITATION = (
    "本报告基于每个品牌单个商品链接的公开评论样本，不能代表品牌全部产品，也不能推断市场整体或销量。"
    "话题由关键词规则识别，一条评论可能涉及多个话题；话题提及不等于满意或负面评价。"
    "原始数据没有情感标签，本报告不计算好评率、差评率，也不做品牌质量排名。"
)


# ---------------------------------------------------------------------------
# 清洗与解析
# ---------------------------------------------------------------------------

def clean_text(value) -> str:
    """删除 BOM、不可见控制符，保留中文、标点和换行。"""
    text = str(value if value is not None else "")
    return re.sub(r"[\x00-\x08\x0b\x0c\x0e-\x1f]", "", text).replace("\ufeff", "").strip()


def brand_from_cat(value) -> str:
    """把“小米充电宝”“酷态科充电宝”转换为品牌名“小米”“酷态科”。"""
    cat = clean_text(value)
    for suffix in ("充电宝", "移动电源"):
        if cat.endswith(suffix) and len(cat) > len(suffix):
            return cat[:-len(suffix)].strip()
    return cat


def parse_date(value):
    """返回展示日期、可排序日期键和月份键。"""
    text = clean_text(value)
    match = re.search(r"(\d{4})\s*年\s*(\d{1,2})\s*月\s*(\d{1,2})\s*日", text)
    if not match:
        match = re.search(r"(\d{4})[-/.](\d{1,2})[-/.](\d{1,2})", text)
    if match:
        try:
            year, month, day = map(int, match.groups())
            d = date(year, month, day)
            return f"{year}年{month}月{day}日", d.strftime("%Y%m%d"), f"{year}-{month:02d}"
        except ValueError:
            pass
    return text, "", ""


def parse_images(value):
    """接口的图片字段可能是列表、JSON 字符串或 Python 风格字符串。"""
    if isinstance(value, list):
        return [str(item) for item in value if str(item).strip()]
    text = clean_text(value)
    if not text or text in ("[]", "null", "None"):
        return []
    try:
        loaded = json.loads(text)
    except Exception:
        try:
            loaded = ast.literal_eval(text)
        except Exception:
            return [text]
    if isinstance(loaded, list):
        return [str(item) for item in loaded if str(item).strip()]
    if loaded in (None, "", []):
        return []
    return [str(loaded)]


CAPACITY_RE = re.compile(r"(?<!\d)(5000|10000|20000|30000|40000|50000)(?!\d)")
POWER_RE = re.compile(r"(\d+(?:\.\d+)?)\s*W\b", re.IGNORECASE)


def parse_capacity(sku: str) -> str:
    match = CAPACITY_RE.search(sku or "")
    return f"{match.group(1)}mAh" if match else "未标注"


def parse_power(sku: str) -> str:
    match = POWER_RE.search(sku or "")
    if not match:
        return ""
    return f"{match.group(1)}W"


def _tokenize(text: str, extra_stopwords: set[str]) -> frozenset[str]:
    words = set()
    for word in jieba.cut(text):
        token = word.strip().lower()
        if (len(token) >= 2 and token not in STOPWORDS
                and token not in extra_stopwords
                and re.search(r"[\u4e00-\u9fffA-Za-z]", token)):
            words.add(token)
    return frozenset(words)


@lru_cache(maxsize=4)
def load_data(path: str, modified: int = 0):
    """读取 CSV，清洗并返回评论列表和清洗统计。

    modified 参与缓存键：CSV 更新后会自动重新读取。
    """
    path_obj = Path(path)
    if not path_obj.exists():
        raise ValueError(f"找不到评论数据文件：{path_obj}")

    raw_items = None
    last_error = None
    for encoding in ("utf-8-sig", "gb18030", "utf-16"):
        try:
            with path_obj.open("r", encoding=encoding, newline="") as source:
                reader = csv.DictReader(source)
                fieldnames = reader.fieldnames or []
                required = {"cat", "rateContent"}
                if not required.issubset(fieldnames):
                    raise ValueError("CSV 必须包含 cat、rateContent 等评论数据字段。")
                raw_items = list(reader)
            break
        except UnicodeDecodeError as error:
            last_error = error
    if raw_items is None:
        raise ValueError(f"无法识别 CSV 编码（已尝试 UTF-8、GB18030、UTF-16）：{last_error}")

    brand_names = {
        brand_from_cat(item.get("cat"))
        for item in raw_items
        if brand_from_cat(item.get("cat"))
    }
    extra_stopwords = brand_names | {"充电宝", "移动电源"}

    rows = []
    seen: set[str] = set()
    info = {"raw": len(raw_items), "total": 0, "invalid": 0, "duplicates": 0}
    invalid_contents = {"该用户未填写评价内容", "此用户没有填写评价"}

    for number, item in enumerate(raw_items, 1):
        brand = brand_from_cat(item.get("cat"))
        content = clean_text(item.get("rateContent"))
        rate_id = clean_text(item.get("rateId"))

        if not brand or len(content) < 2 or content in invalid_contents:
            info["invalid"] += 1
            continue

        key = rate_id or "|".join((brand, clean_text(item.get("rateDate")), content[:120]))
        if key in seen:
            info["duplicates"] += 1
            continue
        seen.add(key)

        date_text, date_order, month = parse_date(item.get("rateDate"))
        sku = clean_text(item.get("skuInfo"))
        seller_reply = clean_text(item.get("sellerReply"))
        images = parse_images(item.get("images"))
        topics = [name for name, terms in TOPICS.items() if any(term in content for term in terms)]
        words = _tokenize(content, extra_stopwords)

        rows.append({
            "id": number,
            "rate_id": rate_id,
            "brand": brand,
            "cat": clean_text(item.get("cat")),
            "date": date_text,
            "date_order": date_order,
            "month": month,
            "review": content,
            "length": len(content),
            "sku": sku,
            "capacity": parse_capacity(sku),
            "power": parse_power(sku),
            "user_nick": clean_text(item.get("userNick")),
            "user_star": clean_text(item.get("userStar")),
            "rate_type": clean_text(item.get("rateType")),
            "seller_reply": seller_reply,
            "has_reply": bool(seller_reply),
            "images": images,
            "image_count": len(images),
            "has_image": bool(images),
            "topics": topics,
            "words": words,
        })

    info["total"] = len(rows)
    if not rows:
        raise ValueError("清洗后没有有效评论，请检查 taobao_reviews.csv 的内容。")
    return rows, info


# ---------------------------------------------------------------------------
# 筛选与统计
# ---------------------------------------------------------------------------

def filter_rows(rows, brand: str = "全部", keyword: str = "", topic: str = "",
                capacity: str = ""):
    """词云、话题统计与评论检索共用同一套筛选口径。"""
    keyword = (keyword or "").strip().lower()
    return [
        row for row in rows
        if (brand == "全部" or row["brand"] == brand)
        and (not keyword or keyword in row["words"])
        and (not topic or topic in row["topics"])
        and (not capacity or row["capacity"] == capacity)
    ]


def percent(count: int, total: int):
    return round(count / total * 100, 2) if total else None


def _date_display(order: str) -> str:
    if len(order) == 8 and order.isdigit():
        return f"{order[:4]}-{order[4:6]}-{order[6:8]}"
    return order or "未标注"


def _brand_stats(rows, brand):
    part = filter_rows(rows, brand=brand)
    total = len(part)
    topic_counts = {
        name: sum(name in row["topics"] for row in part)
        for name in TOPICS
    }
    orders = sorted(row["date_order"] for row in part if row["date_order"])
    return {
        "name": brand,
        "total": total,
        "avg_length": round(sum(row["length"] for row in part) / total, 1) if total else 0,
        "image_count": sum(row["has_image"] for row in part),
        "image_rate": percent(sum(row["has_image"] for row in part), total),
        "reply_count": sum(row["has_reply"] for row in part),
        "reply_rate": percent(sum(row["has_reply"] for row in part), total),
        "topic_counts": topic_counts,
        "topics": {name: percent(count, total) for name, count in topic_counts.items()},
        "date_start": _date_display(orders[0]) if orders else "未标注",
        "date_end": _date_display(orders[-1]) if orders else "未标注",
    }


def summarize(rows, cleaning, brand: str = "全部"):
    """计算当前品牌范围的关注点统计，以及全量品牌对比。"""
    selected = filter_rows(rows, brand=brand)
    total = len(selected)

    keywords = Counter(
        word for row in selected for word in row["words"]
    )
    topic_list = []
    for name in TOPICS:
        count = sum(name in row["topics"] for row in selected)
        topic_list.append({
            "name": name,
            "total": count,
            "rate": percent(count, total),
        })

    all_brands = sorted({row["brand"] for row in rows})
    brand_stats = [_brand_stats(rows, name) for name in all_brands]
    brand_stats.sort(key=lambda item: (-item["total"], item["name"]))

    orders = sorted(row["date_order"] for row in selected if row["date_order"])
    capacities = Counter(row["capacity"] for row in selected)
    sku_stats = []
    for capacity, count in capacities.items():
        part = [row for row in selected if row["capacity"] == capacity]
        sku_stats.append({
            "name": capacity,
            "total": count,
            "topics": {
                name: percent(sum(name in row["topics"] for row in part), count)
                for name in TOPICS
            },
        })

    def capacity_key(item):
        if item["name"] == "未标注":
            return (1, 0)
        digits = re.search(r"\d+", item["name"])
        return (0, -int(digits.group()) if digits else 0)

    sku_stats.sort(key=capacity_key)

    return {
        "scope": brand,
        "total": total,
        "brands": brand_stats,
        "topics": topic_list,
        "keywords": [
            {"word": word, "count": count}
            for word, count in sorted(keywords.items(), key=lambda pair: (-pair[1], pair[0]))[:80]
        ],
        "avg_length": round(sum(row["length"] for row in selected) / total, 1) if total else 0,
        "image_count": sum(row["has_image"] for row in selected),
        "image_rate": percent(sum(row["has_image"] for row in selected), total),
        "reply_count": sum(row["has_reply"] for row in selected),
        "reply_rate": percent(sum(row["has_reply"] for row in selected), total),
        "date_start": _date_display(orders[0]) if orders else "未标注",
        "date_end": _date_display(orders[-1]) if orders else "未标注",
        "sku_stats": sku_stats,
        "cleaning": cleaning,
        "limitation": LIMITATION,
    }


# ---------------------------------------------------------------------------
# 词云
# ---------------------------------------------------------------------------

def font_path():
    candidates = [
        "C:/Windows/Fonts/msyh.ttc",
        "C:/Windows/Fonts/simhei.ttf",
        "C:/Windows/Fonts/msyhbd.ttc",
        "/System/Library/Fonts/PingFang.ttc",
        "/usr/share/fonts/opentype/noto/NotoSansCJK-Regular.ttc",
    ]
    return next((path for path in candidates if Path(path).exists()), None)


@lru_cache(maxsize=16)
def make_cloud(frequencies, scope: str):
    """生成可点击的 SVG 词云和可下载的 PNG。"""
    if not frequencies:
        return "", b"", "当前范围没有可绘制的关键词。"
    font = font_path()
    if not font:
        return "", b"", "未找到中文字体，请使用右侧关键词列表，或安装微软雅黑后重启。"
    palette = ["#183c43", "#257c79", "#508f89", "#bb8c4a", "#42606e"]
    cloud = WordCloud(
        font_path=font,
        width=1100,
        height=490,
        background_color="#fcfbf8",
        max_words=65,
        min_font_size=14,
        max_font_size=105,
        prefer_horizontal=1,
        random_state=42,
        color_func=lambda *args, **kwargs: palette[kwargs["random_state"].randint(0, len(palette) - 1)],
    )
    frequencies_dict = dict(frequencies)
    cloud.generate_from_frequencies(frequencies_dict)

    ET.register_namespace("", "http://www.w3.org/2000/svg")
    root = ET.fromstring(cloud.to_svg())
    root.set("viewBox", "0 0 1100 490")
    root.set("role", "img")
    root.set("aria-label", "可点击的淘宝评论关键词词云")
    ns = "{http://www.w3.org/2000/svg}"
    for parent in list(root.iter()):
        for child in list(parent):
            if child.tag != ns + "text":
                continue
            word = child.text or ""
            link = ET.Element(ns + "a", {
                "href": "/export.xlsx?" + urlencode({"brand": scope, "keyword": word}),
                "aria-label": f"下载{word}相关评论 Excel",
                "tabindex": "0",
            })
            ET.SubElement(link, ns + "title").text = (
                f"{word} · {frequencies_dict.get(word, 0)} 条评论 · 点击下载 Excel"
            )
            index = list(parent).index(child)
            parent.remove(child)
            link.append(child)
            parent.insert(index, link)

    image = BytesIO()
    cloud.to_image().save(image, format="PNG")
    return ET.tostring(root, encoding="unicode"), image.getvalue(), ""
