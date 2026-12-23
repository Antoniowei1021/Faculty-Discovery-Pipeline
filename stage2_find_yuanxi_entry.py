#!/usr/bin/env python3
"""stage2 find yuanxi entry. See README.md for usage."""


from __future__ import annotations

import argparse
import asyncio
import json
import re
import shutil
from dataclasses import asdict, dataclass
from datetime import datetime
from pathlib import Path
from typing import Dict, List, Optional, Tuple
from urllib.parse import urljoin, urlparse

import aiohttp
import openpyxl
from bs4 import BeautifulSoup

DEFAULT_EXCEL = "schools.xlsx"
DEFAULT_CACHE = "stage2_yuanxi_entry_cache.json"

HEADERS = {
    "User-Agent": (
        "Mozilla/5.0 (Macintosh; Intel Mac OS X 10_15_7) "
        "AppleWebKit/537.36 (KHTML, like Gecko) "
        "Chrome/124.0.0.0 Safari/537.36"
    ),
    "Accept": "text/html,application/xhtml+xml,application/xml;q=0.9,*/*;q=0.8",
    "Accept-Language": "zh-CN,zh;q=0.9,en;q=0.8",
}

 # 第二阶段先只查“院系/机构/教学单位入口”，不查具体学院。
# 这些词在高校官网中常见，作用基本都是指向学院、院部、教学科研单位列表。
# 后续如果误匹配较多，可以降低某些弱关键词的分数，而不是直接删除整套逻辑。
ENTRY_KEYWORDS = [
    # 最强：通常就是schools入口
    ("院系设置", 120),
    ("院系机构", 115),
    ("院系导航", 110),
    ("院系部门", 105),
    ("院部设置", 105),
    ("学院设置", 105),
    ("学院导航", 100),
    ("二级学院", 105),

    # 很常见：很多学校把学院放在“教学单位”里
    ("教学单位", 110),
    ("教学机构", 95),
    ("教学科研单位", 105),
    ("教学科研机构", 95),

    # 中等强度：需要结合上下文和 URL 判断
    ("机构设置", 90),
    ("组织机构", 85),
    ("学校机构", 85),
    ("机构概况", 70),
    ("单位设置", 80),
    ("部门设置", 75),
    ("机构部门", 75),

    # 英文站或双语站可能出现
    ("Schools", 85),
    ("Colleges", 85),
    ("Departments", 80),
    ("Faculties", 75),
    ("Academic Units", 90),
]

# 弱入口词容易误伤，所以只作为辅助加分，不能单独高置信。
WEAK_ENTRY_KEYWORDS = [
    ("学院", 35),
    ("院部", 35),
    ("单位", 25),
    ("机构", 25),
]
BLOCK_MARKERS = [
    "your request has been blocked",
    "access denied",
    "captcha",
    "验证码",
    "访问过于频繁",
    "安全验证",
]


@dataclass
class YuanxiResult:
    school: str
    school_url: str = ""
    yuanxi_url: str = ""
    status: str = "not_found"  # found / not_found / no_school_url / blocked / timeout / error
    matched_text: str = ""
    source_page: str = ""
    note: str = ""
    checked_at: str = ""


def now_str() -> str:
    return datetime.now().strftime("%Y-%m-%d %H:%M:%S")


def normalize_text(x: object) -> str:
    if x is None:
        return ""
    s = str(x).strip()
    s = re.sub(r"\s+", "", s)
    return s


def normalize_url(url: object) -> str:
    if url is None:
        return ""
    s = str(url).strip()
    if not s or s.lower() in {"nan", "none", "暂无", "无"}:
        return ""
    if s.startswith("//"):
        return "https:" + s
    if s.startswith("www."):
        return "https://" + s
    if re.match(r"^[A-Za-z0-9.-]+\.(edu\.cn|edu|cn|com|org)(/.*)?$", s):
        return "https://" + s
    return s


def is_probably_url(url: str) -> bool:
    return url.startswith("http://") or url.startswith("https://")


def is_block_page(html: str) -> bool:
    low = (html or "").lower()
    return any(m.lower() in low for m in BLOCK_MARKERS)


def load_cache(path: Path) -> Dict[str, dict]:
    if path.exists():
        try:
            return json.loads(path.read_text(encoding="utf-8"))
        except Exception:
            return {}
    return {}


def save_cache(path: Path, cache: Dict[str, dict]) -> None:
    path.parent.mkdir(parents=True, exist_ok=True)
    tmp = path.with_suffix(path.suffix + ".tmp")
    tmp.write_text(json.dumps(cache, ensure_ascii=False, indent=2), encoding="utf-8")
    tmp.replace(path)


def backup_excel(path: Path) -> Path:
    ts = datetime.now().strftime("%Y%m%d_%H%M%S")
    backup = path.with_name(f"{path.stem}.backup_stage2_{ts}{path.suffix}")
    shutil.copy2(path, backup)
    return backup


def read_school_homepages(path: Path, school_col: int, homepage_col: int) -> Tuple[List[Tuple[str, str]], openpyxl.Workbook, openpyxl.worksheet.worksheet.Worksheet]:
    wb = openpyxl.load_workbook(path)
    ws = wb["学校官网临时表"] if "学校官网临时表" in wb else wb.active
    rows: List[Tuple[str, str]] = []
    seen = set()
    for row in range(2, ws.max_row + 1):
        school = normalize_text(ws.cell(row=row, column=school_col).value)
        homepage = normalize_url(ws.cell(row=row, column=homepage_col).value)
        if not school:
            continue
        key = (school, homepage)
        if key not in seen:
            seen.add(key)
            rows.append((school, homepage))
    return rows, wb, ws


def get_or_create_output_columns(ws, start_col: Optional[int] = None) -> Dict[str, int]:
    """在最右侧追加输出列；如果已经存在同名列，则复用。"""
    headers = {}
    for col in range(1, ws.max_column + 1):
        name = str(ws.cell(row=1, column=col).value or "").strip()
        if name:
            headers[name] = col

    wanted = ["院系设置链接", "院系设置状态", "院系设置匹配文本", "院系设置来源页", "院系设置备注"]
    cols: Dict[str, int] = {}
    next_col = start_col or (ws.max_column + 1)
    for name in wanted:
        if name in headers:
            cols[name] = headers[name]
        else:
            cols[name] = next_col
            ws.cell(row=1, column=next_col).value = name
            next_col += 1
    return cols


def write_results(path: Path, wb, ws, result_map: Dict[str, YuanxiResult], school_col: int, output_cols: Dict[str, int]) -> None:
    for row in range(2, ws.max_row + 1):
        school = normalize_text(ws.cell(row=row, column=school_col).value)
        if not school:
            continue
        res = result_map.get(school)
        if not res:
            continue
        ws.cell(row=row, column=output_cols["院系设置链接"]).value = res.yuanxi_url
        ws.cell(row=row, column=output_cols["院系设置状态"]).value = res.status
        ws.cell(row=row, column=output_cols["院系设置匹配文本"]).value = res.matched_text
        ws.cell(row=row, column=output_cols["院系设置来源页"]).value = res.source_page
        ws.cell(row=row, column=output_cols["院系设置备注"]).value = res.note

    # 稍微设置一下列宽，方便打开查看。
    for name, col in output_cols.items():
        ws.column_dimensions[openpyxl.utils.get_column_letter(col)].width = 28 if "链接" in name or "来源" in name else 18
    wb.save(path)


async def fetch_html(session: aiohttp.ClientSession, url: str, timeout_sec: int = 20) -> Tuple[str, str, str]:
    """返回 html, final_url, error_kind。error_kind 为空表示成功。"""
    try:
        async with session.get(url, timeout=aiohttp.ClientTimeout(total=timeout_sec), allow_redirects=True) as resp:
            final_url = str(resp.url)
            if resp.status in {403, 412, 429}:
                return "", final_url, f"blocked_http_{resp.status}"
            if resp.status >= 400:
                return "", final_url, f"http_{resp.status}"
            ctype = resp.headers.get("content-type", "").lower()
            raw = await resp.read()
            # aiohttp 的 resp.text() 有时会被错误编码绊住，这里手动兜底。
            try:
                html = raw.decode(resp.charset or "utf-8", errors="ignore")
            except Exception:
                html = raw.decode("utf-8", errors="ignore")
            if "text/html" not in ctype and "html" not in html[:500].lower():
                return "", final_url, "non_html"
            if is_block_page(html):
                return "", final_url, "blocked_page"
            return html, final_url, ""
    except asyncio.TimeoutError:
        return "", url, "timeout"
    except Exception as e:
        return "", url, f"error:{repr(e)}"



def extract_yuanxi_link(html: str, base_url: str) -> Tuple[str, str, str]:
    """查找学校官网首页中的院系/教学单位/机构入口链接。

    当前仍然只解析首页 HTML，不递归进入二级页面。
    但关键词从单一“院系设置”扩展为多个常见入口词，并用打分选择最可信链接。
    """
    soup = BeautifulSoup(html, "lxml")
    candidates: List[Tuple[int, str, str, str]] = []
    base_netloc = urlparse(base_url).netloc

    for a in soup.select("a[href]"):
        href = (a.get("href") or "").strip()
        if not href or href.startswith("javascript:") or href.startswith("#"):
            continue
        if href.lower().endswith((".pdf", ".doc", ".docx", ".xls", ".xlsx", ".zip", ".rar")):
            continue

        text = " ".join([
            a.get_text(" ", strip=True) or "",
            a.get("title") or "",
            a.get("aria-label") or "",
        ]).strip()
        text_norm = normalize_text(text)
        text_low = text.strip().lower()
        if not text_norm and not text_low:
            continue

        full = urljoin(base_url, href)
        parsed = urlparse(full)
        if parsed.scheme not in {"http", "https"}:
            continue

        score = 0
        matched_keywords: List[str] = []

        for kw, pts in ENTRY_KEYWORDS:
            if re.search(r"[A-Za-z]", kw):
                if kw.lower() in text_low:
                    score += pts
                    matched_keywords.append(kw)
            else:
                if kw in text_norm:
                    score += pts
                    matched_keywords.append(kw)
                    # 文本基本等于入口词，比“某某学院设置通知”更可信。
                    if text_norm == kw:
                        score += 25

        for kw, pts in WEAK_ENTRY_KEYWORDS:
            if kw in text_norm:
                score += pts
                matched_keywords.append(kw)

        if score <= 0:
            continue

        url_low = full.lower()
        path_low = parsed.path.lower()

        # 同域或子域通常更可信。
        if parsed.netloc == base_netloc:
            score += 25
        elif base_netloc and parsed.netloc.endswith("." + base_netloc):
            score += 20

        # URL 路径中常见的院系/机构缩写。
        strong_path_markers = [
            "yxsz", "yxjg", "yx", "xy", "jxdw", "jgsz", "zzjg", "jg", "dw", "department", "college", "school"
        ]
        if any(m in path_low for m in strong_path_markers):
            score += 20

        # 明显不像入口页的路径降权。
        bad_markers = ["news", "info", "article", "content", "notice", "tzgg", "xw", "xinwen", "zhaosheng", "zs"]
        if any(bad in url_low for bad in bad_markers):
            score -= 45

        # 文本过长往往是新闻标题，不像导航入口。
        if len(text_norm) > 18:
            score -= 20
        if len(text_norm) > 35:
            score -= 35

        # “学院”这种弱词单独命中时不够可信，需要过滤掉。
        strong_hit = any(kw in matched_keywords for kw, _ in ENTRY_KEYWORDS)
        if not strong_hit and score < 70:
            continue

        candidates.append((score, full, text.strip() or "/".join(matched_keywords), ",".join(matched_keywords)))

    if not candidates:
        return "", "", "not_found_in_homepage_html"

    candidates.sort(key=lambda x: x[0], reverse=True)
    score, url, text, kws = candidates[0]
    top_preview = " | ".join([f"{c[2]}=>{c[0]}" for c in candidates[:5]])
    return url, text, f"score={score}; matched={kws}; candidates={len(candidates)}; top={top_preview}"


async def find_one(session: aiohttp.ClientSession, sem: asyncio.Semaphore, school: str, homepage: str) -> YuanxiResult:
    homepage = normalize_url(homepage)
    res = YuanxiResult(school=school, school_url=homepage, checked_at=now_str())
    if not homepage or not is_probably_url(homepage):
        res.status = "no_school_url"
        res.note = "学校官网为空或不是有效 URL"
        return res

    async with sem:
        html, final_url, err = await fetch_html(session, homepage)
    res.source_page = final_url or homepage
    if err:
        res.status = "blocked" if "blocked" in err else ("timeout" if err == "timeout" else "error")
        res.note = err
        return res

    yuanxi_url, matched_text, note = extract_yuanxi_link(html, final_url or homepage)
    if yuanxi_url:
        res.yuanxi_url = yuanxi_url
        res.status = "found"
        res.matched_text = matched_text
        res.note = note
    else:
        res.status = "not_found"
        res.note = note
    return res


async def main_async(args) -> None:
    excel_path = Path(args.excel)
    cache_path = Path(args.cache)
    if not excel_path.exists():
        raise FileNotFoundError(f"找不到 Excel: {excel_path}")

    backup = backup_excel(excel_path)
    print(f"已备份原文件: {backup}")

    school_rows, wb, ws = read_school_homepages(excel_path, args.school_col, args.homepage_col)
    if args.limit:
        school_rows = school_rows[: args.limit]
    output_cols = get_or_create_output_columns(ws)
    print(f"需要处理学校数: {len(school_rows)}")

    raw_cache = load_cache(cache_path)
    result_map: Dict[str, YuanxiResult] = {}
    pending: List[Tuple[str, str]] = []
    for school, homepage in school_rows:
        cached = raw_cache.get(school)
        if cached and not args.overwrite:
            result_map[school] = YuanxiResult(**cached)
        else:
            pending.append((school, homepage))
    print(f"缓存命中: {len(result_map)}；本次查询: {len(pending)}")

    connector = aiohttp.TCPConnector(limit=args.concurrency * 2)
    sem = asyncio.Semaphore(args.concurrency)
    async with aiohttp.ClientSession(headers=HEADERS, connector=connector) as session:
        processed = 0

        async def worker(school: str, homepage: str):
            nonlocal processed
            res = await find_one(session, sem, school, homepage)
            result_map[school] = res
            raw_cache[school] = asdict(res)
            save_cache(cache_path, raw_cache)
            processed += 1
            if processed % args.progress_every == 0:
                found = sum(1 for r in result_map.values() if r.status == "found")
                print(f"进度 {len(result_map)}/{len(school_rows)} found={found}")
            if processed % args.save_every == 0:
                write_results(excel_path, wb, ws, result_map, args.school_col, output_cols)
                print(f"已阶段性保存 Excel: {excel_path}")

        tasks = [asyncio.create_task(worker(s, u)) for s, u in pending]
        if tasks:
            try:
                await asyncio.gather(*tasks)
            except KeyboardInterrupt:
                print("用户中断，正在保存已完成结果...")
                for t in tasks:
                    t.cancel()
                await asyncio.gather(*tasks, return_exceptions=True)

    write_results(excel_path, wb, ws, result_map, args.school_col, output_cols)
    found = sum(1 for r in result_map.values() if r.status == "found")
    print(f"完成并写回: {excel_path}")
    print(f"found={found}/{len(school_rows)}")


def parse_args():
    ap = argparse.ArgumentParser(description="Stage2 基础版：从学校官网首页 HTML 查找院系/教学单位/机构入口链接")
    ap.add_argument("--excel", default=DEFAULT_EXCEL, help="输入/输出 Excel，默认 schools.xlsx")
    ap.add_argument("--school-col", type=int, default=1, help="学校名列序号，默认第 1 列")
    ap.add_argument("--homepage-col", type=int, default=2, help="学校官网列序号，默认第 2 列")
    ap.add_argument("--cache", default=DEFAULT_CACHE, help="JSON 缓存路径")
    ap.add_argument("--limit", type=int, default=0, help="只处理前 N 所学校，测试用")
    ap.add_argument("--overwrite", action="store_true", help="忽略缓存，强制重查")
    ap.add_argument("--concurrency", type=int, default=8, help="并发数，默认 8")
    ap.add_argument("--save-every", type=int, default=10, help="每处理多少学校保存一次 Excel")
    ap.add_argument("--progress-every", type=int, default=10, help="每处理多少学校打印一次进度")
    return ap.parse_args()


def main():
    args = parse_args()
    try:
        asyncio.run(main_async(args))
    except KeyboardInterrupt:
        print("用户中断。已完成结果会保存在缓存和阶段性 Excel 中。")


if __name__ == "__main__":
    main()
