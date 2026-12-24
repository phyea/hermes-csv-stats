#!/usr/bin/env python3
"""设备型号与类型核对（CSV -> Markdown 报告）。

流程：
  1. 读取 CSV（设备型号 + 设备类型），按型号去重
  2. 联网检索每个型号，判断它实际属于哪个类别
  3. 与 CSV 里标注的类型比对，输出「疑似不一致 / 表内矛盾 / 无法核对 / 一致」
  4. 只生成报告，不改 CSV

只用 Python 标准库；引擎默认 360 桌面版 -> 360 手机版 -> Bing，失败自动切换。
"""

import argparse
import csv
import html
import io
import json
import os
import re
import ssl
import sys
import time
import unicodedata
import urllib.error
import urllib.parse
import urllib.request
import xml.etree.ElementTree as ET
from collections import Counter, OrderedDict
from datetime import datetime, timedelta, timezone
from pathlib import Path
from urllib.parse import urlparse

CATEGORIES = [
    ("server", "服务器", ["服务器", "应用服务器", "计算服务器", "存储服务器", "网数服务器",
                          "机架服务器", "刀片服务器", "x86服务器", "server"]),
    ("switch", "交换机", ["交换机", "接入交换机", "核心交换机", "汇聚交换机", "光纤交换机",
                          "数据中心交换机", "switch"]),
    ("bastion", "堡垒机", ["堡垒机", "运维审计", "运维审计系统", "bastion"]),
    ("firewall", "防火墙", ["防火墙", "下一代防火墙", "安全网关", "waf", "ips", "utm", "firewall"]),
    ("gateway", "网关", ["网关", "无线网关", "vpn网关", "负载均衡", "路由器", "gateway", "router"]),
    ("database", "数据库", ["数据库", "数据库服务器", "db", "database"]),
    ("other", "其他", []),
]
LABEL_BY_ID = {cid: label for cid, label, _ in CATEGORIES}
KEYWORD_ORDER = ["bastion", "firewall", "database", "gateway", "switch", "server"]

SOURCE_ALIASES = OrderedDict([
    ("model", ["设备型号", "型号"]),
    ("type", ["设备类型", "类型", "设备类别"]),
])

VENDOR_STOP = {
    "HUAWEI", "DELL", "H3C", "HP", "HPE", "IBM", "LENOVO", "INSPUR", "SUPERMICRO",
    "CISCO", "JUNIPER", "FORTINET", "ZTE", "RUIJIE", "MAIPU", "SANGFOR", "TOPSEC",
    "HILLSTONE", "QIANXIN", "UNIS", "XFUSION", "ORACLE", "NETAPP", "EMC", "FUJITSU",
    "NEC", "SYNOLOGY", "QNAP", "ASUS", "ACER",
}
GENERIC_STOP = {"SERVER", "SWITCH", "ROUTER", "STORAGE", "FIREWALL", "GATEWAY",
                "SYSTEM", "SERIES", "GEN", "PRO", "V5"}

UA = ("Mozilla/5.0 (Macintosh; Intel Mac OS X 10_15_7) AppleWebKit/537.36 "
      "(KHTML, like Gecko) Chrome/124.0 Safari/537.36")
HEADERS = {
    "User-Agent": UA,
    "Accept": "text/html,application/xhtml+xml,application/xml",
    "Accept-Language": "zh-CN,zh;q=0.9,en;q=0.6",
    "Accept-Encoding": "identity",
}
_LAST_REQUEST = [0.0]
_CA_CANDIDATES = (
    "/etc/ssl/cert.pem",
    "/etc/ssl/certs/ca-certificates.crt",
    "/usr/local/etc/openssl/cert.pem",
    "/opt/homebrew/etc/openssl/cert.pem",
)


class InputError(Exception):
    pass


class SearchError(Exception):
    pass


def _ssl_context():
    for path in _CA_CANDIDATES:
        if os.path.exists(path):
            try:
                return ssl.create_default_context(cafile=path)
            except ssl.SSLError:
                continue
    return ssl.create_default_context()


SSL_CONTEXT = _ssl_context()


# ---------------------------------------------------------------- 文本与类型


def norm_text(value):
    if value is None:
        return ""
    text = unicodedata.normalize("NFKC", str(value))
    text = text.replace("\u200b", "").replace("\ufeff", "")
    return re.sub(r"\s+", " ", text).strip()


def strip_parens(text):
    for pattern in (r"（[^（）]*）", r"\([^()]*\)", r"【[^【】]*】", r"\[[^\[\]]*\]"):
        text = re.sub(pattern, "", text)
    return re.sub(r"\s+", " ", text).strip()


def type_key(value):
    return strip_parens(norm_text(value)).upper()


def match_type(raw):
    key = type_key(raw)
    if not key:
        return "other", True
    for cid, label, aliases in CATEGORIES:
        keys = {type_key(item) for item in [cid, label] + aliases}
        if key in keys:
            return cid, False
    hits = []
    for cid, label, aliases in CATEGORIES:
        if cid == "other":
            continue
        for alias in [cid, label] + aliases:
            token = type_key(alias)
            if len(token) >= 2 and token in key:
                hits.append(cid)
                break
    ordered = [cid for cid in KEYWORD_ORDER if cid in hits]
    if not ordered:
        return "other", True
    return ordered[0], len(ordered) > 1


def score_categories(text):
    normalized = type_key(text or "")
    scores = {}
    for cid, label, aliases in CATEGORIES:
        if cid == "other":
            continue
        score = 0
        for alias in [cid, label] + aliases:
            token = type_key(alias)
            if len(token) >= 2 and token in normalized:
                score += 1
        if score:
            scores[cid] = score
    return scores


def model_tokens(model):
    tokens = [t for t in re.split(r"[^0-9A-Z]+", norm_text(model).upper()) if len(t) >= 3]
    return [t for t in tokens if t not in VENDOR_STOP and t not in GENERIC_STOP]


# ---------------------------------------------------------------- CSV 读取


def decode_bytes(data, encoding=None):
    for item in ([encoding] if encoding else ["utf-8-sig", "utf-8", "gb18030", "big5"]):
        try:
            return data.decode(item)
        except (UnicodeDecodeError, LookupError):
            continue
    raise InputError("无法识别 CSV 编码，请用 --encoding 指定（如 utf-8 / gb18030）")


def detect_delimiter(text):
    sample = "\n".join(text.splitlines()[:20])
    try:
        return csv.Sniffer().sniff(sample, delimiters=",;\t|").delimiter
    except csv.Error:
        return ","


def read_raw_rows(path, encoding=None, delimiter=None):
    if path == "-":
        text = sys.stdin.read()
        name = "标准输入"
    else:
        file_path = Path(path)
        if not file_path.exists():
            raise InputError(f"文件不存在：{path}")
        data = file_path.read_bytes()
        if not data.strip():
            raise InputError(f"文件为空：{path}")
        text = decode_bytes(data, encoding)
        name = file_path.name
    sep = delimiter or detect_delimiter(text)
    rows = list(csv.reader(io.StringIO(text), delimiter=sep))
    rows = [[cell.strip() for cell in row] for row in rows]
    return name, rows


def find_header(rows):
    wanted = {type_key(item) for aliases in SOURCE_ALIASES.values() for item in aliases}
    for index, row in enumerate(rows[:15]):
        if {type_key(cell) for cell in row if cell} & wanted:
            return index
    raise InputError("找不到表头：前 15 行里没有「设备型号」或「设备类型」")


def resolve_columns(header):
    lookup = {type_key(cell): index for index, cell in enumerate(header) if cell}
    mapping = {}
    for field, aliases in SOURCE_ALIASES.items():
        for alias in [field] + aliases:
            key = type_key(alias)
            if key in lookup:
                mapping[field] = lookup[key]
                break
    return mapping


def load_tables(paths, encoding=None, delimiter=None):
    sources, records = [], []
    for path in paths:
        name, rows = read_raw_rows(path, encoding, delimiter)
        if not rows:
            continue
        header_index = find_header(rows)
        header = rows[header_index]
        columns = resolve_columns(header)
        if "model" not in columns:
            raise InputError(f"{name} 缺少「设备型号」列；识别到的表头：{header}")
        if "type" not in columns:
            raise InputError(f"{name} 缺少「设备类型」列；识别到的表头：{header}")
        count = 0
        for offset, row in enumerate(rows[header_index + 1:], start=header_index + 2):
            if not any(cell.strip() for cell in row):
                continue
            record = {
                "model": row[columns["model"]] if columns["model"] < len(row) else "",
                "type": row[columns["type"]] if columns["type"] < len(row) else "",
                "file": name,
                "line": offset,
            }
            if record["model"] or record["type"]:
                records.append(record)
                count += 1
        sources.append(name)
    if not records:
        raise InputError("没有可核对的数据行")
    return sources, records


# ---------------------------------------------------------------- HTTP 与搜索


def _throttle(interval):
    elapsed = time.time() - _LAST_REQUEST[0]
    if elapsed < interval:
        time.sleep(interval - elapsed)
    _LAST_REQUEST[0] = time.time()


def fetch(url, timeout=8, retries=2, interval=1.0):
    last_error = None
    for attempt in range(retries + 1):
        _throttle(interval)
        request = urllib.request.Request(url, headers=HEADERS)
        try:
            with urllib.request.urlopen(request, timeout=timeout, context=SSL_CONTEXT) as response:
                raw = response.read(2_000_000)
                charset = response.headers.get_content_charset() or "utf-8"
                return response.geturl(), raw.decode(charset, errors="replace")
        except urllib.error.HTTPError as exc:
            last_error = f"HTTP {exc.code}"
            if exc.code == 429 or exc.code >= 500:
                time.sleep(2 ** attempt)
                continue
            raise SearchError(last_error)
        except (urllib.error.URLError, TimeoutError, OSError) as exc:
            last_error = str(exc)
            time.sleep(2 ** attempt)
    raise SearchError(last_error or "request failed")


def _clean_html(text):
    text = html.unescape(re.sub(r"<[^>]+>", "", text or ""))
    return re.sub(r"\s+", " ", text).strip()


def _reject_blocked(page):
    head = page[:6000]
    markers = ("百度安全验证", "安全验证", "验证码", "请输入验证码", "captcha")
    if len(page) < 8000 and any(marker.lower() in head.lower() for marker in markers):
        raise SearchError("blocked_by_engine")


def bing_search(query, limit=5, timeout=8, retries=2, interval=1.0):
    url = "https://www.bing.com/search?" + urllib.parse.urlencode({"q": query, "format": "rss"})
    _, page = fetch(url, timeout, retries, interval)
    try:
        root = ET.fromstring(page)
    except ET.ParseError as exc:
        raise SearchError(f"搜索结果不是有效 RSS：{exc}")
    results = []
    for item in root.iter("item"):
        link = (item.findtext("link") or "").strip()
        if link:
            results.append({"title": _clean_html(item.findtext("title") or ""),
                            "url": link, "snippet": _clean_html(item.findtext("description") or "")})
        if len(results) >= limit:
            break
    return results


def so_search(query, limit=5, timeout=8, retries=2, interval=1.0):
    url = "https://www.so.com/s?" + urllib.parse.urlencode({"q": query})
    base, page = fetch(url, timeout, retries, interval)
    _reject_blocked(page)
    results = []
    for chunk in re.split(r'<li class="res-list', page)[1:]:
        title = re.search(r'<h3 class="res-title[^"]*"[^>]*>.*?<a([^>]*)>(.*?)</a>', chunk, re.S)
        if not title:
            continue
        attrs = title.group(1)
        href = re.search(r'href="([^"]+)"', attrs)
        real = re.search(r'data-mdurl="([^"]+)"', attrs)
        if not href:
            continue
        desc = re.search(r'<p class="res-desc[^"]*"[^>]*>(.*?)</p>', chunk, re.S) or re.search(
            r'<div class="res-desc[^"]*"[^>]*>(.*?)</div>', chunk, re.S
        )
        url_value = real.group(1) if real else urllib.parse.urljoin(base, href.group(1))
        results.append({"title": _clean_html(title.group(2)), "url": url_value,
                        "snippet": _clean_html(desc.group(1)) if desc else ""})
        if len(results) >= limit:
            break
    return results


def so_mobile_search(query, limit=5, timeout=8, retries=2, interval=1.0):
    url = "https://m.so.com/s?" + urllib.parse.urlencode({"q": query})
    _, page = fetch(url, timeout, retries, interval)
    _reject_blocked(page)
    results = []
    for chunk in re.split(r'<div class="g-card res-list', page)[1:]:
        real = re.search(r'data-pcurl="([^"]+)"', chunk) or re.search(r'data-mdurl="([^"]+)"', chunk)
        title = re.search(r'<h3[^>]*class="res-title[^"]*"[^>]*>(.*?)</h3>', chunk, re.S)
        if not real or not title:
            continue
        desc = re.search(r'<p[^>]*class="[^"]*(?:g-main|summary)[^"]*"[^>]*>(.*?)</p>', chunk, re.S)
        results.append({
            "title": _clean_html(title.group(1)),
            "url": html.unescape(real.group(1)),
            "snippet": _clean_html(desc.group(1)) if desc else "",
        })
        if len(results) >= limit:
            break
    return results


ENGINES = {"bing": bing_search, "so": so_search, "som": so_mobile_search}


def verify_url(url, tokens, timeout=8):
    """返回 True / False / None（None = 无法判断，例如反爬或超时）。"""
    if not url.lower().startswith(("http://", "https://")):
        return False
    try:
        request = urllib.request.Request(url, headers={**HEADERS, "Range": "bytes=0-300000"})
        with urllib.request.urlopen(request, timeout=timeout, context=SSL_CONTEXT) as response:
            if not (200 <= response.status < 400):
                return False
            raw = response.read(300000)
            charset = response.headers.get_content_charset() or "utf-8"
            text = raw.decode(charset, errors="ignore").upper()
            return any(token in text for token in tokens)
    except urllib.error.HTTPError:
        return False
    except Exception:  # noqa: BLE001
        return None


def _relevant(result, tokens):
    text = f"{result.get('title', '')} {result.get('snippet', '')}".upper()
    return any(token in text for token in tokens)


def pick_category(results):
    totals = {}
    for result in results:
        text = f"{result.get('title', '')} {result.get('snippet', '')}".upper()
        title_scores = score_categories(result.get("title", ""))
        text_scores = score_categories(text)
        for cid in text_scores:
            totals[cid] = totals.get(cid, 0) + text_scores[cid] + title_scores.get(cid, 0) * 2
    if not totals:
        return None, 0.0
    ranked = sorted(totals.items(), key=lambda item: item[1], reverse=True)
    top_id, top_score = ranked[0]
    return top_id, round(top_score / sum(score for _, score in ranked), 2)


def build_sources(results, category_id, tokens, timeout, verify=True):
    category = next(c for c in CATEGORIES if c[0] == category_id)
    keywords = [type_key(item) for item in [category[1]] + category[2] if item]
    chosen = []
    for result in results:
        text = f"{result.get('title', '')} {result.get('snippet', '')}".upper()
        if any(keyword and keyword in text for keyword in keywords):
            chosen.append(result)
        if len(chosen) >= 2:
            break
    sources = []
    for result in chosen:
        verified = verify_url(result["url"], tokens, timeout=timeout) if verify else None
        sources.append({"url": result["url"], "title": result.get("title", ""),
                        "snippet": result.get("snippet", ""), "verified": verified})
    return sources


def search_model(model, engines, timeout=8, retries=2, interval=1.0, verify=True, limit=5):
    tokens = model_tokens(model)
    if not tokens:
        return {"status": "not_found", "error": "型号过于笼统，无法检索", "sources": []}
    errors = []
    weak = None
    for engine in list(engines):
        engine = engine.strip().lower()
        if engine not in ENGINES:
            errors.append(f"未知引擎 {engine}")
            continue
        try:
            results = ENGINES[engine](f"{model} 参数", limit=limit, timeout=timeout,
                                      retries=retries, interval=interval)
        except SearchError as exc:
            errors.append(f"{engine}: {exc}")
            if "blocked_by_engine" in str(exc) and engine in engines:
                engines.remove(engine)
            continue
        relevant = [item for item in results if _relevant(item, tokens)]
        if not relevant:
            continue
        category_id, confidence = pick_category(relevant)
        if not category_id or confidence < 0.5:
            continue
        sources = build_sources(relevant, category_id, tokens, timeout, verify=verify)
        candidate = {"status": "ok", "category_id": category_id, "type": LABEL_BY_ID[category_id],
                     "confidence": confidence, "sources": sources, "engine": engine}
        if any(source.get("verified") is True for source in sources):
            return candidate
        weak = weak or candidate
    if weak:
        return weak
    if errors:
        return {"status": "failed", "error": "；".join(errors[:2]), "sources": []}
    return {"status": "not_found", "error": "未找到公开资料", "sources": []}


# ---------------------------------------------------------------- 分组与评估


def group_models(records):
    groups = OrderedDict()
    empty_models = 0
    multi_file = len({record["file"] for record in records}) > 1

    def row_label(record):
        return f"{record['file']}:{record['line']}" if multi_file else str(record["line"])

    for record in records:
        model = norm_text(record["model"])
        if not model:
            empty_models += 1
            continue
        key = model.upper()
        group = groups.setdefault(
            key, {"model": model, "rows": [], "declared": Counter(), "raw_types": Counter()}
        )
        group["rows"].append(row_label(record))
        category, _review = match_type(record["type"])
        group["declared"][category] += 1
        group["raw_types"][norm_text(record["type"]) or "（空）"] += 1
    return groups, empty_models


def evaluate(group, result, offline):
    declared = sorted(group["declared"])
    labels = "、".join(LABEL_BY_ID[cid] for cid in declared)
    raw_types = "、".join(group["raw_types"].keys())
    item = {
        "model": group["model"], "rows": group["rows"], "declared": labels,
        "declared_ids": declared, "raw_types": raw_types,
        "suggestion": "—", "confidence": None, "sources": [], "evidence": "—",
        "status": "未核对", "reason": "",
    }
    if offline:
        item["reason"] = "离线模式"
        if len(declared) > 1:
            item["status"] = "表内矛盾"
        return item
    if result is None:
        item["reason"] = "超出本次 --limit"
        return item
    if len(declared) > 1:
        item["status"] = "表内矛盾"
    if result.get("status") == "ok":
        suggested = result["category_id"]
        item["suggestion"] = LABEL_BY_ID[suggested]
        item["confidence"] = result.get("confidence")
        item["sources"] = result.get("sources", [])
        strong = any(source.get("verified") is True for source in item["sources"])
        item["evidence"] = "已核验" if strong else "未核验"
        if len(declared) > 1:
            return item
        if suggested in declared:
            item["status"] = "一致"
        else:
            item["status"] = "疑似不一致"
        return item
    if len(declared) > 1:
        return item
    item["status"] = "无法核对"
    if result.get("status") == "not_found":
        item["reason"] = result.get("error") or "未找到公开资料"
    else:
        reason = result.get("error") or "检索失败"
        if "blocked_by_engine" in reason:
            reason = "搜索站点暂时限制访问（反爬），请稍后重试"
        item["reason"] = reason
    return item


# ---------------------------------------------------------------- 缓存


def _now():
    return datetime.now(timezone.utc).astimezone().isoformat(timespec="seconds")


def load_cache(path):
    if not path or not Path(path).exists():
        return {}
    try:
        with open(path, "r", encoding="utf-8") as handle:
            return json.load(handle)
    except Exception:  # noqa: BLE001
        return {}


def save_cache(path, cache):
    if not path:
        return
    target = Path(path)
    target.parent.mkdir(parents=True, exist_ok=True)
    temp = target.with_suffix(target.suffix + ".tmp")
    with open(temp, "w", encoding="utf-8") as handle:
        json.dump(cache, handle, ensure_ascii=False, indent=2)
    os.replace(temp, target)


def _cache_fresh(entry, ttl_days=30):
    try:
        fetched = datetime.fromisoformat(entry["fetched_at"])
    except Exception:  # noqa: BLE001
        return False
    return datetime.now(timezone.utc) - fetched < timedelta(days=ttl_days)


def cache_key(chain, model):
    return f"{chain}|{model.upper()}"


# ---------------------------------------------------------------- 报告


def _esc(text):
    return str(text).replace("|", "\\|").replace("\n", " ")


def _row_list(rows, limit=8):
    if len(rows) <= limit:
        return "、".join(rows)
    return "、".join(rows[:limit]) + f" 等 {len(rows)} 行"


def _source_links(sources):
    parts = []
    for source in sources[:2]:
        host = urlparse(source["url"]).netloc or source["url"]
        mark = {True: "已核验", False: "未核验", None: "无法判断"}.get(source.get("verified"), "—")
        parts.append(f"[{_esc(host)}](<{source['url']}>)（{mark}）")
    return "<br>".join(parts) or "—"


STATUS_ORDER = {"疑似不一致": 0, "表内矛盾": 1, "无法核对": 2, "未核对": 3, "一致": 4}


def build_markdown(sources, groups, items, empty_models, generated, offline):
    counts = Counter(item["status"] for item in items)
    total_rows = sum(len(item["rows"]) for item in items) + empty_models
    lines = ["# 设备型号与类型核对报告", ""]
    lines.append(f"- 数据来源：{'、'.join(f'`{name}`' for name in sources)}")
    lines.append(f"- 生成时间：{generated}")
    lines.append(f"- 数据行：{total_rows} 行；不同型号：{len(groups)} 个；空型号：{empty_models} 行")
    lines.append(
        "- 结论：一致 {一致} ｜ 疑似不一致 {疑似不一致} ｜ 表内矛盾 {表内矛盾} ｜ "
        "无法核对 {无法核对} ｜ 未核对 {未核对}".format(
            **{key: counts.get(key, 0) for key in ["一致", "疑似不一致", "表内矛盾", "无法核对", "未核对"]}
        )
    )
    lines.append("")
    lines.append("> 本报告只给核对建议，不修改 CSV。标为「疑似不一致」「表内矛盾」的条目请人工确认；"
                 "「证据」列为「未核验」时请点开来源自行判断。")
    lines.append("")

    suspected = [item for item in items if item["status"] == "疑似不一致"]
    lines.append("## 一、疑似不一致（需人工确认）")
    lines.append("")
    if suspected:
        lines.append("| 型号 | 标注类别 | 原始类型 | 检索建议 | 置信度 | 证据 | 来源 | 涉及行 |")
        lines.append("| --- | --- | --- | --- | ---: | --- | --- | --- |")
        for item in sorted(suspected, key=lambda x: (-(x["confidence"] or 0), x["model"])):
            lines.append(
                f"| {_esc(item['model'])} | {_esc(item['declared'])} | {_esc(item['raw_types'])} | "
                f"{_esc(item['suggestion'])} | {item['confidence'] if item['confidence'] is not None else '—'} | "
                f"{item['evidence']} | {_source_links(item['sources'])} | {_row_list(item['rows'])} |"
            )
    else:
        lines.append("（无）")
    lines.append("")

    conflicts = [item for item in items if item["status"] == "表内矛盾"]
    lines.append("## 二、同一型号出现多种类型（表内矛盾）")
    lines.append("")
    if conflicts:
        lines.append("| 型号 | 出现的类别 | 原始类型 | 涉及行 |")
        lines.append("| --- | --- | --- | --- |")
        for item in conflicts:
            lines.append(
                f"| {_esc(item['model'])} | {_esc(item['declared'])} | {_esc(item['raw_types'])} | "
                f"{_row_list(item['rows'])} |"
            )
    else:
        lines.append("（无）")
    lines.append("")

    unresolved = [item for item in items if item["status"] == "无法核对"]
    lines.append("## 三、无法核对（不猜测）")
    lines.append("")
    if unresolved:
        lines.append("| 型号 | 原因 | 涉及行 |")
        lines.append("| --- | --- | --- |")
        for item in unresolved:
            lines.append(f"| {_esc(item['model'])} | {_esc(item['reason'])} | {_row_list(item['rows'])} |")
    else:
        lines.append("（无）")
    lines.append("")

    pending = [item for item in items if item["status"] == "未核对"]
    if pending:
        lines.append("## 四、未核对")
        lines.append("")
        lines.append("| 型号 | 原因 | 涉及行 |")
        lines.append("| --- | --- | --- |")
        for item in pending:
            lines.append(f"| {_esc(item['model'])} | {_esc(item['reason'])} | {_row_list(item['rows'])} |")
        lines.append("")

    lines.append("## 全部型号核对结果")
    lines.append("")
    lines.append("| 型号 | 行数 | 标注类别 | 检索建议 | 结论 | 证据 |")
    lines.append("| --- | ---: | --- | --- | --- | --- |")
    for item in sorted(items, key=lambda x: (STATUS_ORDER.get(x["status"], 9), x["model"])):
        lines.append(
            f"| {_esc(item['model'])} | {len(item['rows'])} | {_esc(item['declared'])} | "
            f"{_esc(item['suggestion'])} | {item['status']} | {item['evidence']} |"
        )
    lines.append("")
    if offline:
        lines.append("> 本次为离线模式，只检查了同一型号的不同标注，未联网。")
        lines.append("")
    return "\n".join(lines) + "\n", counts


# ---------------------------------------------------------------- 主流程


def run(inputs, output, engines, fixture, cache_path, limit, verify, offline, encoding, delimiter, logger=print):
    sources, records = load_tables(inputs, encoding, delimiter)
    groups, empty_models = group_models(records)
    models = list(groups.keys())
    if limit and limit > 0:
        search_keys = models[:limit]
    else:
        search_keys = models

    fixtures = {}
    if fixture:
        with open(fixture, "r", encoding="utf-8") as handle:
            fixtures = {model.upper(): value for model, value in json.load(handle).items()}

    chain = [] if offline else [engine.strip().lower() for engine in engines if engine.strip()]
    cache = load_cache(cache_path)
    results = {}
    for index, key in enumerate(search_keys, start=1):
        if offline:
            results[key] = None
            continue
        if fixture:
            data = fixtures.get(key)
            if data:
                category, _review = match_type(data.get("type", ""))
                results[key] = {
                    "status": "ok", "category_id": category, "type": LABEL_BY_ID[category],
                    "confidence": data.get("confidence", 1.0),
                    "sources": [{"url": s.get("url"), "title": s.get("title", ""),
                                 "snippet": s.get("snippet", ""), "verified": True}
                                for s in data.get("sources", [])],
                    "engine": "fixture",
                }
            else:
                results[key] = {"status": "not_found", "error": "未找到公开资料", "sources": []}
            continue
        cache_key_value = cache_key("+".join(chain), key)
        cached = cache.get(cache_key_value)
        if cached and _cache_fresh(cached):
            results[key] = cached["result"]
            continue
        logger(f"[{index}/{len(search_keys)}] 检索 {groups[key]['model']} ...")
        result = search_model(groups[key]["model"], chain, verify=verify)
        results[key] = result
        cache[cache_key_value] = {"fetched_at": _now(), "result": result}
    if cache_path:
        save_cache(cache_path, cache)

    items = []
    for key in groups:
        result = results.get(key)
        if key not in results:
            item = evaluate(groups[key], None, offline=False)
        else:
            item = evaluate(groups[key], result, offline=offline)
        items.append(item)

    generated = datetime.now().strftime("%Y-%m-%d %H:%M:%S")
    markdown, counts = build_markdown(sources, groups, items, empty_models, generated, offline)
    target = Path(output)
    target.parent.mkdir(parents=True, exist_ok=True)
    target.write_text(markdown, encoding="utf-8")
    return {
        "output": str(target.resolve()),
        "counts": dict(counts),
        "models": len(groups),
        "rows": sum(len(item["rows"]) for item in items) + empty_models,
        "statuses": {item["model"]: item["status"] for item in items},
    }


def probe(engines):
    ok = 0
    for engine in [name.strip().lower() for name in engines if name.strip()]:
        if engine not in ENGINES:
            print(f"{engine}: 不支持的引擎")
            continue
        try:
            results = ENGINES[engine]("test", limit=1, retries=0)
            print(f"{engine}: 可达（返回 {len(results)} 条）")
            ok += 1
        except Exception as exc:  # noqa: BLE001
            print(f"{engine}: 不可达（{exc}）")
    return 0 if ok else 6


def selftest():
    directory = Path(__file__).resolve().parent.parent / "examples"
    sample_csv = directory / "sample.csv"
    fixture = directory / "sample_fixture.json"
    if not sample_csv.exists() or not fixture.exists():
        print("SELFTEST FAIL: 缺少 examples/sample.csv 或 examples/sample_fixture.json")
        return 1
    import tempfile

    try:
        with tempfile.TemporaryDirectory() as tmp:
            summary = run([str(sample_csv)], str(Path(tmp) / "report.md"), ["fixture"], str(fixture),
                          None, 0, False, False, None, None, logger=lambda *a, **k: None)
            expected = {
                "Demo Server X1": "表内矛盾",
                "Demo Switch S1": "疑似不一致",
                "Demo Firewall F1": "一致",
                "Unknown Model Z9": "无法核对",
            }
            for model, status in expected.items():
                if summary["statuses"].get(model) != status:
                    raise AssertionError(f"{model} 期望 {status}，实际 {summary['statuses'].get(model)}")
            text = Path(summary["output"]).read_text(encoding="utf-8")
            for marker in ("疑似不一致", "表内矛盾", "无法核对", "一致"):
                if marker not in text:
                    raise AssertionError(f"报告缺少章节：{marker}")
        print("SELFTEST PASS")
        return 0
    except Exception as exc:  # noqa: BLE001
        print(f"SELFTEST FAIL: {exc}")
        return 1


def main(argv=None):
    parser = argparse.ArgumentParser(description="逐个检索设备型号，核对 CSV 中标注的类型是否正确（只出报告）")
    parser.add_argument("--input", nargs="*", help="CSV 文件；可多个；用 - 从标准输入读")
    parser.add_argument("--output", help="输出 Markdown，默认 类型核对报告_YYYYMMDD.md")
    parser.add_argument("--engine", default="so,som,bing", help="搜索引擎链，默认 so,som,bing")
    parser.add_argument("--fixture", help="本地固定结果（测试/离线用）")
    parser.add_argument("--cache", default="type_check_cache.json", help="检索缓存文件，设为空字符串可关闭")
    parser.add_argument("--limit", type=int, default=0, help="最多检索多少个不同型号，0=全部")
    parser.add_argument("--no-verify", action="store_true", help="不打开来源页核验，只信任搜索结果")
    parser.add_argument("--offline", action="store_true", help="完全不联网，只检查表内矛盾")
    parser.add_argument("--encoding", help="强制 CSV 编码")
    parser.add_argument("--delimiter", help="强制 CSV 分隔符")
    parser.add_argument("--probe", action="store_true", help="只检测搜索引擎是否可达")
    parser.add_argument("--selftest", action="store_true", help="用内置样例自检")
    args = parser.parse_args(argv)

    if args.selftest:
        return selftest()
    if args.probe:
        return probe(args.engine.split(","))

    if not args.input:
        parser.error("需要 --input，或使用 --selftest / --probe")
    output = args.output or f"类型核对报告_{datetime.now().strftime('%Y%m%d')}.md"
    try:
        summary = run(
            args.input, output, args.engine.split(","), args.fixture,
            args.cache or None, args.limit, not args.no_verify, args.offline,
            args.encoding, args.delimiter,
        )
        print(f"已生成：{summary['output']}")
        print(f"数据行 {summary['rows']}，不同型号 {summary['models']}；"
              f"疑似不一致 {summary['counts'].get('疑似不一致', 0)}，表内矛盾 {summary['counts'].get('表内矛盾', 0)}，"
              f"无法核对 {summary['counts'].get('无法核对', 0)}，一致 {summary['counts'].get('一致', 0)}")
        print("提示：报告只给建议，不修改 CSV；请人工确认标『疑似不一致』的条目。")
        return 0
    except InputError as exc:
        print(f"[错误] {exc}", file=sys.stderr)
        return 3


if __name__ == "__main__":
    sys.exit(main())
