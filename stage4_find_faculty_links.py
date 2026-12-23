#!/usr/bin/env python3
"""stage4 find faculty links. See README.md for usage."""


from __future__ import annotations

import argparse
import asyncio
import json
import re
from dataclasses import asdict, dataclass
from datetime import datetime
from pathlib import Path
from typing import Dict, Iterable, List, Optional, Tuple
from urllib.parse import urljoin, urlparse, urlunparse

import aiohttp
import openpyxl
from bs4 import BeautifulSoup
from openpyxl.styles import Font, PatternFill, Alignment, Border, Side


DEFAULT_INPUT = "departments.xlsx"
DEFAULT_OUTPUT = "faculty.xlsx"
DEFAULT_CACHE = "stage4_faculty_links_cache.json"

HEADERS = {
    "User-Agent": (
        "Mozilla/5.0 (Macintosh; Intel Mac OS X 10_15_7) "
        "AppleWebKit/537.36 (KHTML, like Gecko) "
        "Chrome/124.0.0.0 Safari/537.36"
    ),
    "Accept": "text/html,application/xhtml+xml,application/xml;q=0.9,*/*;q=0.8",
    "Accept-Language": "zh-CN,zh;q=0.9,en;q=0.8",
}

BLOCK_MARKERS = [
    "your request has been blocked", "access denied", "captcha", "验证码", "访问过于频繁", "安全验证",
]

FILE_EXTENSIONS = (".pdf", ".doc", ".docx", ".xls", ".xlsx", ".zip", ".rar", ".jpg", ".jpeg", ".png")

STRONG_FACULTY_KEYWORDS = [
    "师资队伍", "教师队伍", "师资力量", "师资概况", "师资介绍", "师资信息",
    "专任教师", "教师名录", "教师风采", "教师简介", "教师介绍", "教师信息",
    "导师队伍", "导师介绍", "导师简介", "导师名录", "研究生导师", "博士生导师", "硕士生导师",
    "人才队伍", "人才师资", "人才梯队", "高层次人才", "师资人才",
    "教学团队", "科研团队", "学术团队", "教学科研团队", "团队建设", "队伍建设",
    "教职工", "教职员工", "人员队伍", "人员构成", "人员介绍", "人员信息",
    "专家队伍", "专家团队", "专家介绍", "专家名录",
    "教授名录", "教授风采", "教授团队", "名师风采", "名师团队",
    "Faculty", "People", "Staff", "Teachers", "Faculty Members", "Academic Staff",
    "Faculty & Staff", "Faculty and Staff", "Our Faculty", "Our People", "Team Members",
    "书院团队", "书院导师"
]

WEAK_FACULTY_KEYWORDS = [
    "师资", "教师", "导师", "人才", "团队", "队伍", "人员", "专家", "教授", "副教授",
    "讲师", "助教", "研究员", "副研究员", "高级工程师", "工程师",
    "faculty", "people", "staff", "teacher", "teachers", "professor", "professors", "team", "member", "members",
]

FACULTY_URL_MARKERS = [
    "szdw","szdw1","szll", "szgk", "szjs", "sztd", "szjsdw", "sz",
    "jsdw", "jsml", "jsfc", "jsjj", "jsjs", "jsxx", "jzyg", "jzg", "jstd", "jxtd",
    "dsdw", "dsjs", "dsml", "yjsds", "bssds", "sssds", "daoshi", "tutor","yjsjy","duiwu",
    "rcdw", "rencai", "talent", "tdjs", "tdfc", "tddw", "team",
    "teacher", "teachers", "faculty", "people", "staff", "professor", "professors", "member", "members",
    "expert", "experts", "zjtd", "zjdw", "zjjs","msfc", "xyld","jiaoshou", "shiziduiwu1", "dstx", "yrtx", "xsdw",
    "szzr", "js", "fjs", "kz_jzjs", "gccrc", "js1", "jsby", "xrld", "news-list-shiziduiwu", "yjdw", "list", "jxsjzzx", "dqgcx",
]

# URL 里常见的师资入口模式。很多高校会生成类似 szdw1.htm、szdw2.htm、jsdw01.htm、teacherlist.htm。
FACULTY_URL_PATTERNS = [
    r"/(?:szdw|szll|szgk|szjs|sztd|jsdw|jsml|col|byll|jsfc|rczp|jzyg|jzg|asp?lm=|dsdw|bygk|dsjs|dsml|jyjx|rcdw|xyjs|xygk|tdjs|tdfc)\d{0,3}(?:/|\.|$)",
    r"/(?:xb202)\d{0,5}(?:/|\.|$)",
    r"/(?:teacher|teachers|faculty|people|category|staff|professor|professors|list|team|member|members|expert|experts)\d{0,3}(?:/|\.|$)",
    r"/(?:teacherlist|facultylist|peoplelist|stafflist|tutorlist|professorlist)(?:/|\.|$)",
    r"/(?:sz|js|ds|rc|td|zj)\d{1,4}(?:/|\.|$)",
]

# 当前页本身可能就是师资页：例如 /szdw/sljys.htm 这种“师资队伍/声乐教研室”页面。
# 这类页面不一定有一个文字为“师资队伍”的链接，而是正文直接列教师。
FACULTY_DIR_PATTERNS = [
    r"/szdw(?:/|\.|$)",
    r"/jsdw(?:/|\.|$)",
    r"/szll(?:/|\.|$)",
    r"/szjs(?:/|\.|$)",
    r"/teacher(?:s)?(?:/|\.|$)",
    r"/faculty(?:/|\.|$)",
    r"/people(?:/|\.|$)",
    r"/staff(?:/|\.|$)",
]

BAD_TEXT_KEYWORDS = [
    "人才招聘", "招聘", "诚聘", "博士后", "招生", "就业", "通知", "公告", "新闻",
    "下载", "规章制度", "办事指南", "联系我们", "English", "EN", "更多", "查看详情",
    "学生", "校友", "党建", "党政", "工会", "团委", "管理服务", "实验室安全", "人才培养", "人才招聘",
]

BAD_URL_MARKERS = [
    "news", "notice", "tzgg", "xw", "xinwen", "info", "article", "content",
    "zhaosheng", "zs", "job", "jy", "recruit", "employment", "download", "login",
    "student", "party", "dangjian",
]


@dataclass
class CollegeInput:
    source_sheet: str
    school: str
    college_name: str
    college_url: str


@dataclass
class FacultyRow:
    source_sheet: str
    school: str
    college_name: str
    college_url: str
    faculty_url: str = ""
    status: str = "not_found"
    hit_text: str = ""
    note: str = ""


def now_str() -> str:
    return datetime.now().strftime("%Y-%m-%d %H:%M:%S")


def normalize_text(x: object) -> str:
    if x is None:
        return ""
    s = str(x).strip()
    s = re.sub(r"\s+", "", s)
    return s


def normalize_display_text(x: object) -> str:
    if x is None:
        return ""
    s = str(x).strip()
    s = re.sub(r"\s+", " ", s)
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


def canonical_url(url: str) -> str:
    try:
        p = urlparse(url)
        netloc = p.netloc.lower()
        path = p.path.rstrip("/") or "/"
        return urlunparse(("https", netloc, path, p.params, p.query, ""))
    except Exception:
        return url


def build_url_candidates(url: str) -> List[str]:
    out: List[str] = []

    def add(u: str):
        if u and u not in out:
            out.append(u)

    add(url)
    try:
        p = urlparse(url)
        if p.scheme == "https":
            add(urlunparse(("http", p.netloc, p.path, p.params, p.query, p.fragment)))
        elif p.scheme == "http":
            add(urlunparse(("https", p.netloc, p.path, p.params, p.query, p.fragment)))

        host = p.netloc
        if host.startswith("www."):
            no_www = host[4:]
            add(urlunparse((p.scheme, no_www, p.path, p.params, p.query, p.fragment)))
            if p.scheme == "https":
                add(urlunparse(("http", no_www, p.path, p.params, p.query, p.fragment)))
            elif p.scheme == "http":
                add(urlunparse(("https", no_www, p.path, p.params, p.query, p.fragment)))
    except Exception:
        pass
    return out


def is_block_page(html: str) -> bool:
    low = (html or "").lower()
    return any(m.lower() in low for m in BLOCK_MARKERS)


async def fetch_html(session: aiohttp.ClientSession, url: str, timeout_sec: int = 25, retries: int = 2) -> Tuple[str, str, str]:
    candidates = build_url_candidates(url)
    last_final = url
    last_err = ""
    for candidate_url in candidates:
        for attempt in range(retries + 1):
            try:
                async with session.get(
                    candidate_url,
                    timeout=aiohttp.ClientTimeout(total=timeout_sec),
                    allow_redirects=True,
                ) as resp:
                    final_url = str(resp.url)
                    last_final = final_url
                    if resp.status in {403, 412, 429}:
                        last_err = f"blocked_http_{resp.status}"
                        break
                    if resp.status >= 500:
                        last_err = f"http_{resp.status}"
                        if attempt < retries:
                            await asyncio.sleep(0.8 + attempt)
                            continue
                        return "", final_url, last_err
                    if resp.status >= 400:
                        return "", final_url, f"http_{resp.status}"

                    raw = await resp.read()
                    try:
                        html = raw.decode(resp.charset or "utf-8", errors="ignore")
                    except LookupError:
                        # 有些老站点会声明 Python 不认识的 charset；依次用常见中文编码兜底。
                        html = None
                        for enc in ("utf-8", "gb18030", "gbk"):
                            try:
                                html = raw.decode(enc, errors="ignore")
                                break
                            except Exception:
                                continue
                        if html is None:
                            html = raw.decode("utf-8", errors="ignore")
                    ctype = resp.headers.get("content-type", "").lower()
                    if "text/html" not in ctype and "html" not in html[:600].lower():
                        return "", final_url, "non_html"
                    if is_block_page(html):
                        return "", final_url, "blocked_page"
                    return html, final_url, ""
            except (aiohttp.ClientConnectorSSLError, aiohttp.ClientConnectorCertificateError) as e:
                last_err = f"ssl_error:{type(e).__name__}"
                break
            except asyncio.TimeoutError:
                last_err = "timeout"
                if attempt < retries:
                    await asyncio.sleep(0.8 + attempt)
                    continue
            except Exception as e:
                last_err = f"error:{type(e).__name__}"
                if attempt < retries:
                    await asyncio.sleep(0.8 + attempt)
                    continue
    return "", last_final, last_err or "error"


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


def find_header(ws, aliases: Iterable[str]) -> Optional[int]:
    alias_set = {normalize_text(a) for a in aliases}
    for col in range(1, ws.max_column + 1):
        value = normalize_text(ws.cell(row=1, column=col).value)
        if value in alias_set:
            return col
    return None


def pick_data_sheets(wb, requested_sheet: Optional[str]):
    """返回需要处理的数据 sheets。

    如果指定 --sheet，只处理该 sheet。
    否则处理所有同时包含“学院名称”和“学院链接”的 sheet，并自动跳过“汇总”。
    """
    if requested_sheet:
        return [wb[requested_sheet]]
    sheets = []
    for ws in wb.worksheets:
        if ws.title == "汇总":
            continue
        if find_header(ws, ["学院链接", "college_url"]) and find_header(ws, ["学院名称", "college_name"]):
            sheets.append(ws)
    return sheets or [wb.active]


def read_inputs(path: Path, sheet_name: Optional[str], limit: int = 0) -> Tuple[List[str], List[CollegeInput]]:
    wb = openpyxl.load_workbook(path, read_only=True, data_only=True)
    sheets = pick_data_sheets(wb, sheet_name)

    rows: List[CollegeInput] = []
    seen = set()
    used_sheet_titles: List[str] = []

    for ws in sheets:
        school_col = find_header(ws, ["学校", "school"])
        college_col = find_header(ws, ["学院名称", "college_name"])
        college_url_col = find_header(ws, ["学院链接", "college_url"])
        status_col = find_header(ws, ["状态", "status"])

        if not school_col or not college_col or not college_url_col:
            headers = [ws.cell(row=1, column=c).value for c in range(1, ws.max_column + 1)]
            raise ValueError(f"找不到必要列。需要：学校/学院名称/学院链接。当前 sheet={ws.title}, 表头={headers}")

        used_sheet_titles.append(ws.title)
        for r in range(2, ws.max_row + 1):
            status = normalize_text(ws.cell(row=r, column=status_col).value) if status_col else ""
            if status and status != "found":
                continue
            school = normalize_text(ws.cell(row=r, column=school_col).value)
            college_name = normalize_display_text(ws.cell(row=r, column=college_col).value)
            college_url = normalize_url(ws.cell(row=r, column=college_url_col).value)
            if not school or not college_name or not is_probably_url(college_url):
                continue
            key = (ws.title, school, normalize_text(college_name), canonical_url(college_url))
            if key in seen:
                continue
            seen.add(key)
            rows.append(CollegeInput(ws.title, school, college_name, college_url))
            if limit and len(rows) >= limit:
                return used_sheet_titles, rows
    return used_sheet_titles, rows


def is_bad_candidate_text(text: str, url: str) -> bool:
    t = normalize_text(text)
    low_url = url.lower()
    if t and any(bad in t for bad in BAD_TEXT_KEYWORDS):
        if t in {"人才队伍", "人才师资"}:
            return False
        return True
    if any(bad in low_url for bad in BAD_URL_MARKERS):
        return True
    return False


def page_looks_like_faculty_list(html: str, url: str) -> bool:
    """判断当前页面是否本身就是师资/教师列表页。

    典型例子：/szdw/sljys.htm，页面属于师资队伍目录，正文列出多名教师及职称。
    """
    low_url = (url or "").lower()
    if not any(re.search(pat, low_url) for pat in FACULTY_DIR_PATTERNS):
        return False

    soup = BeautifulSoup(html, "lxml")
    text = normalize_text(soup.get_text(" ", strip=True))
    if not text:
        return False

    title_markers = [
        "教授", "副教授", "讲师", "助教", "博士", "硕士", "导师",
        "研究员", "副研究员", "高级工程师", "工程师", "主任医师", "副主任医师",
    ]
    hit_count = sum(text.count(x) for x in title_markers)

    faculty_context_markers = [
        "师资队伍", "教师队伍", "师资力量", "人才队伍", "导师队伍",
        "教研室", "研究室", "教学团队", "教师简介", "教师介绍",
    ]
    has_faculty_context = any(x in text for x in faculty_context_markers)

    # 至少出现多个职称/教师身份词，并且页面处在师资相关上下文中。
    return hit_count >= 3 and has_faculty_context


def faculty_anchor_score(text: str, url: str, base_url: str) -> int:
    text_display = normalize_display_text(text)
    text_norm = normalize_text(text_display)
    low_text = text_display.lower()
    low_url = url.lower()
    score = 0

    if is_bad_candidate_text(text_display, url):
        return -999

    for kw in STRONG_FACULTY_KEYWORDS:
        if kw in text_norm or kw.lower() in low_text:
            score += 100
            if text_norm == normalize_text(kw):
                score += 20

    for kw in WEAK_FACULTY_KEYWORDS:
        if kw in text_norm or kw.lower() in low_text:
            score += 40

    if any(m in low_url for m in FACULTY_URL_MARKERS):
        score += 35
    if any(re.search(pat, low_url) for pat in FACULTY_URL_PATTERNS):
        score += 55

    p = urlparse(url)
    base = urlparse(base_url)
    if p.netloc == base.netloc:
        score += 20
    elif base.netloc and p.netloc.endswith("." + base.netloc):
        score += 15
    elif p.netloc:
        score -= 10

    # 页面标题太长往往是新闻标题，不是入口；但“教学科研人员/师资队伍”等短语允许。
    if len(text_norm) > 20:
        score -= 20
    if len(text_norm) > 35:
        score -= 40

    # a 标签文字为空但 URL 特征很强，也可以作为候选。
    if not text_norm and any(re.search(pat, low_url) for pat in FACULTY_URL_PATTERNS):
        score += 35

    return score


def extract_faculty_candidates(html: str, base_url: str, min_score: int = 70) -> List[Tuple[int, str, str]]:
    soup = BeautifulSoup(html, "lxml")
    items: List[Tuple[int, str, str]] = []
    seen = set()

    for a in soup.select("a[href]"):
        href = (a.get("href") or "").strip()
        if not href or href.startswith("javascript:") or href.startswith("#"):
            continue
        if href.lower().endswith(FILE_EXTENSIONS):
            continue

        text = normalize_display_text(a.get_text(" ", strip=True) or a.get("title") or a.get("aria-label") or "")
        full = canonical_url(urljoin(base_url, href))
        p = urlparse(full)
        if p.scheme not in {"http", "https"}:
            continue

        score = faculty_anchor_score(text, full, base_url)
        if score < min_score:
            continue

        key = full
        if key in seen:
            continue
        seen.add(key)
        items.append((score, text, full))

    common_paths = [
        "szdw.htm", "szdw.html", "szdw/index.htm", "szdw/index.html",
        "szdw1.htm", "szdw2.htm", "szdw3.htm", "szdw01.htm", "szdw02.htm",
        "jsdw.htm", "jsdw.html", "jsdw/index.htm", "jsdw/index.html",
        "jsdw1.htm", "jsdw2.htm", "jsdw3.htm", "jsdw01.htm", "jsdw02.htm",
        "szll.htm", "szll.html", "szll/index.htm", "szll/index.html",
        "szjs.htm", "szjs.html", "szjs/index.htm", "szjs/index.html",
        "jsml.htm", "jsml.html", "jsfc.htm", "jsfc.html", "jzyg.htm", "jzyg.html",
        "dsdw.htm", "dsdw.html", "dsjs.htm", "dsjs.html", "dsml.htm", "dsml.html",
        "yjsds.htm", "yjsds.html", "bssds.htm", "sssds.htm", "daoshi.htm", "daoshi.html",
        "rcdw.htm", "rcdw.html", "rcdw/index.htm", "rcdw/index.html",
        "tdjs.htm", "tdjs.html", "tdfc.htm", "tdfc.html", "jxtd.htm", "jxtd.html",
        "teacher.htm", "teacher.html", "teachers.htm", "teachers.html",
        "faculty.htm", "faculty.html", "people.htm", "people.html", "staff.htm", "staff.html",
        "teacher/index.htm", "teachers/index.htm", "faculty/index.htm", "people/index.htm", "staff/index.htm",
        "teacherlist.htm", "teacherlist.html", "facultylist.htm", "facultylist.html", "peoplelist.htm", "stafflist.htm",
        "sytd.htm", "syds.htm", "zjtd.htm", "zjtd.html", "zjdw.htm", "zjdw.html",
    ]
    for path in common_paths:
        full = canonical_url(urljoin(base_url.rstrip("/") + "/", path))
        if full not in seen:
            items.append((62, "常见路径候选", full))
            seen.add(full)

    items.sort(key=lambda x: (-x[0], len(x[1]), x[2]))
    return items


async def find_faculty_for_one(session: aiohttp.ClientSession, item: CollegeInput, min_score: int, verify_common_paths: bool) -> FacultyRow:
    if not is_probably_url(item.college_url):
        return FacultyRow(item.source_sheet, item.school, item.college_name, item.college_url, "", "bad_college_url", "", "")

    html, final_url, err = await fetch_html(session, item.college_url)
    if err:
        return FacultyRow(item.source_sheet, item.school, item.college_name, item.college_url, "", err[:80], "", "")

    base = final_url or item.college_url

    # 有些输入的“学院链接”已经是师资队伍下的具体页面，当前页本身就是师资页。
    if page_looks_like_faculty_list(html, base):
        return FacultyRow(
            item.source_sheet,
            item.school,
            item.college_name,
            item.college_url,
            base,
            "found_current_faculty_page",
            "当前页为师资列表",
            "url_dir_match+teacher_titles",
        )

    candidates = extract_faculty_candidates(html, base, min_score=min_score)
    if not candidates:
        return FacultyRow(item.source_sheet, item.school, item.college_name, item.college_url, "", "not_found", "", "")

    explicit = [x for x in candidates if x[1] != "常见路径候选"]
    if explicit:
        score, hit_text, faculty_url = explicit[0]
        return FacultyRow(item.source_sheet, item.school, item.college_name, item.college_url, faculty_url, "found", hit_text, f"score={score}")

    if verify_common_paths:
        for score, hit_text, candidate_url in candidates[:8]:
            sub_html, sub_final, sub_err = await fetch_html(session, candidate_url, timeout_sec=12, retries=0)
            if sub_err or not sub_html:
                continue
            page_text = normalize_text(BeautifulSoup(sub_html, "lxml").get_text(" ", strip=True))[:2000]
            if any(k in page_text for k in ["师资", "教师", "导师", "教授", "副教授", "讲师", "人才队伍", "教师队伍", "专任教师", "教职工", "研究员"]) or any(k.lower() in page_text.lower() for k in ["faculty", "teacher", "professor", "staff", "people", "member"]):
                return FacultyRow(item.source_sheet, item.school, item.college_name, item.college_url, sub_final or candidate_url, "found_common_path", hit_text, f"score={score}")
    return FacultyRow(item.source_sheet, item.school, item.college_name, item.college_url, "", "not_found", "", "only_unverified_common_paths")


def write_output(path: Path, rows: List[FacultyRow], source_sheets: List[str]) -> None:
    wb = openpyxl.Workbook()
    ws = wb.active
    ws.title = "师资链接全量"
    headers = ["来源sheet", "学校", "学院名称", "学院链接", "师资页面", "师资状态", "命中文本", "备注"]
    ws.append(headers)

    header_fill = PatternFill("solid", fgColor="7030A0")
    header_font = Font(color="FFFFFF", bold=True)
    thin = Side(style="thin", color="E4DFEC")
    border = Border(left=thin, right=thin, top=thin, bottom=thin)

    for cell in ws[1]:
        cell.fill = header_fill
        cell.font = header_font
        cell.alignment = Alignment(horizontal="center", vertical="center")
        cell.border = border

    for r in rows:
        ws.append([r.source_sheet, r.school, r.college_name, r.college_url, r.faculty_url, r.status, r.hit_text, r.note])

    widths = {"A": 18, "B": 20, "C": 28, "D": 44, "E": 44, "F": 18, "G": 24, "H": 30}
    for col, width in widths.items():
        ws.column_dimensions[col].width = width
    ws.freeze_panes = "A2"
    for row in ws.iter_rows(min_row=2):
        for cell in row:
            cell.alignment = Alignment(vertical="top", wrap_text=True)
            cell.border = border

    summary = wb.create_sheet("汇总")
    total = len(rows)
    found = sum(1 for r in rows if r.status.startswith("found"))
    summary.append(["来源sheet数量", len(source_sheets)])
    summary.append(["来源sheet", "、".join(source_sheets)])
    summary.append(["学院总数", total])
    summary.append(["找到师资页", found])
    summary.append(["找到率", f"{found / total:.2%}" if total else "0.00%"])
    summary.append(["生成时间", now_str()])

    path.parent.mkdir(parents=True, exist_ok=True)
    wb.save(path)


async def main_async(args) -> None:
    input_path = Path(args.input)
    output_path = Path(args.output)
    cache_path = Path(args.cache)
    if not input_path.exists():
        raise FileNotFoundError(f"找不到输入 Excel: {input_path}")

    source_sheets, inputs = read_inputs(input_path, args.sheet, args.limit)
    print(f"读取 sheets: {', '.join(source_sheets)}")
    print(f"需要处理学院数: {len(inputs)}")

    raw_cache = load_cache(cache_path)
    result_rows: List[FacultyRow] = []
    pending: List[CollegeInput] = []

    for item in inputs:
        key = f"{item.source_sheet}||{item.school}||{normalize_text(item.college_name)}||{canonical_url(item.college_url)}"
        cached = raw_cache.get(key)
        if cached and not args.overwrite:
            result_rows.append(FacultyRow(**cached["row"]))
        else:
            pending.append(item)

    print(f"缓存命中: {len(result_rows)}；本次查询: {len(pending)}")

    connector = aiohttp.TCPConnector(limit=args.concurrency * 2)
    sem = asyncio.Semaphore(args.concurrency)

    async with aiohttp.ClientSession(headers=HEADERS, connector=connector) as session:
        processed = 0

        async def worker(item: CollegeInput):
            nonlocal processed
            key = f"{item.source_sheet}||{item.school}||{normalize_text(item.college_name)}||{canonical_url(item.college_url)}"
            try:
                async with sem:
                    row = await asyncio.wait_for(
                        find_faculty_for_one(session, item, args.min_score, args.verify_common_paths),
                        timeout=args.college_timeout,
                    )
            except asyncio.TimeoutError:
                row = FacultyRow(item.source_sheet, item.school, item.college_name, item.college_url, "", "college_timeout", "", "")
            except Exception as e:
                row = FacultyRow(item.source_sheet, item.school, item.college_name, item.college_url, "", f"worker_error:{type(e).__name__}", "", "")

            raw_cache[key] = {"row": asdict(row), "checked_at": now_str()}
            save_cache(cache_path, raw_cache)
            result_rows.append(row)
            processed += 1

            if processed % args.progress_every == 0 or processed == len(pending):
                found = sum(1 for r in result_rows if r.status.startswith("found"))
                print(f"进度 {len(result_rows)}/{len(inputs)} found={found}")

            if processed % args.save_every == 0 or processed == len(pending):
                write_output(output_path, result_rows, source_sheets)
                print(f"已保存: {output_path}")

        tasks = [asyncio.create_task(worker(x)) for x in pending]
        if tasks:
            await asyncio.gather(*tasks, return_exceptions=True)

    row_by_key = {
        f"{r.source_sheet}||{r.school}||{normalize_text(r.college_name)}||{canonical_url(r.college_url)}": r
        for r in result_rows
    }
    ordered = []
    for item in inputs:
        key = f"{item.source_sheet}||{item.school}||{normalize_text(item.college_name)}||{canonical_url(item.college_url)}"
        if key in row_by_key:
            ordered.append(row_by_key[key])

    write_output(output_path, ordered, source_sheets)
    found = sum(1 for r in ordered if r.status.startswith("found"))
    print(f"完成: {output_path}")
    if ordered:
        print(f"source_sheets={len(source_sheets)} found={found}/{len(ordered)} rate={found / len(ordered):.2%}")
    else:
        print("found=0/0")


def parse_args():
    ap = argparse.ArgumentParser(description="Stage4: 从学院链接查找师资/教师页面链接，默认处理所有数据 sheet")
    ap.add_argument("--input", default=DEFAULT_INPUT, help="输入 Excel，上一步的院系链接结果")
    ap.add_argument("--output", default=DEFAULT_OUTPUT, help="输出 Excel")
    ap.add_argument("--sheet", default=None, help="指定输入 sheet；默认处理所有含“学院链接”的数据 sheet")
    ap.add_argument("--cache", default=DEFAULT_CACHE, help="JSON 缓存路径")
    ap.add_argument("--limit", type=int, default=0, help="只处理前 N 个学院，测试用")
    ap.add_argument("--overwrite", action="store_true", help="忽略缓存，强制重查")
    ap.add_argument("--concurrency", type=int, default=6, help="并发数，默认 6")
    ap.add_argument("--min-score", type=int, default=70, help="师资链接最低得分，默认 70；降低可增加召回")
    ap.add_argument("--verify-common-paths", action="store_true", help="验证常见路径候选；更慢但可增加召回")
    ap.add_argument("--college-timeout", type=int, default=60, help="单个学院最大处理秒数，默认 60 秒")
    ap.add_argument("--save-every", type=int, default=20, help="每处理多少学院保存一次")
    ap.add_argument("--progress-every", type=int, default=20, help="每处理多少学院打印进度")
    return ap.parse_args()


def main():
    args = parse_args()
    try:
        asyncio.run(main_async(args))
    except KeyboardInterrupt:
        print("用户中断。已完成结果会保存在缓存和阶段性 Excel 中。")


if __name__ == "__main__":
    main()
