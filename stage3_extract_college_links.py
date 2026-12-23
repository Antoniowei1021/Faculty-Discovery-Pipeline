#!/usr/bin/env python3
"""stage3 extract college links. See README.md for usage."""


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
from openpyxl.utils import get_column_letter

DEFAULT_INPUT = "schools.xlsx"
DEFAULT_OUTPUT = "departments.xlsx"
DEFAULT_CACHE = "stage3_college_links_cache.json"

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
    "your request has been blocked",
    "access denied",
    "captcha",
    "验证码",
    "访问过于频繁",
    "安全验证",
]

# 强特征：这些词更像院系实体。
COLLEGE_KEYWORDS = [
    "学院", "学部", "系", "书院", "研究院", "研究所", "中心", "教学部", "直属系", "部系",
    "School", "college", "Department", "Faculty", "Institute", "Center", "Centre",
    "部", "学系","xueyuan", "yuanxi", "jxdw", "jgsz", "zzjg"
]

# 院系列表页里常见的“继续进入下一层”的入口词。
# 当当前页面直接抽取不到足够学院链接时，进入这些二级页再抽一次。
SUBPAGE_KEYWORDS = [
    "教学单位", "院系设置", "院系机构", "院系导航", "学院设置", "学院导航", "学院一览",
    "院部设置", "教学机构", "教学科研单位", "教学科研机构", "教学科研", "组织机构",
    "机构设置", "学校机构", "单位设置", "部门设置", "学部院系", "院系部门",
    "Schools", "Colleges", "Departments", "Academic Units", "Faculties",
    "college", "xueyuan"
]

MAX_SUBPAGES = 8

# 明显不是院系实体的文本，过滤掉。
BAD_TEXT_KEYWORDS = [
    "院系设置", "院系机构", "教学单位", "机构设置", "组织机构", "学校机构", "学院设置", "院系导航",
    "首页", "更多", "返回", "进入", "了解更多", "查看详情", "详细", "English", "EN", "旧版",
    "新闻", "通知", "公告", "动态", "招生", "就业", "招聘", "下载", "登录", "注册",
    "党委", "行政", "机关", "部门", "处", "办公室", "工会", "团委", "图书馆", "档案馆",
"组织部", "宣传部", "统战部", "保卫部", "财务部", "人事部", "后勤部", "学生工作部", "武装部", "监察部", "审计部",
    "友情链接", "快速链接", "信息公开", "校友", "邮箱", "导航", "专题", "媒体", "服务","教学系", "教学系部", "教务系", "科研系", "教学部"
]

# 这些词虽然包含“学院”，但只是栏目名或统称，不是具体院系名称。
# 例如“学院简介”“学院领导”“二级学院”不能当作一个学院。
BAD_EXACT_COLLEGE_NAMES = {
    "学院简介", "学院概况", "学院介绍", "学院视频", "学院领导", "学院风光", "学院新闻",
    "学院动态", "学院公告", "学院通知", "学院设置", "学院导航", "学院一览", "schools",
    "学院网站", "学院主页", "学院首页", "学院文化", "学院历史", "学院沿革", "学院章程",
    "二级学院", "二级院系", "二级单位", "各学院", "相关学院", "所属学院", "全部学院",
    "教学院系", "学部院系", "院系部门", "院系设置", "院系机构", "院系导航", "教学单位", "教学机构",
    "联系"
}

BAD_COLLEGE_NAME_PATTERNS = [
    r"^学院(简介|概况|介绍|视频|领导|风光|新闻|动态|公告|通知|设置|导航|一览|列表|网站|主页|首页|文化|历史|沿革|章程)$",
    r"^(二级|各|相关|所属|全部)(学院|院系|单位|联系)$",
    r"^(教学院系|学部院系|院系部门|院系设置|院系机构|院系导航|教学单位|教学机构)$",
]

def extract_college_name_candidates_from_text(text: str) -> List[str]:
    """从一段文本中抽取具体院系名。父节点里如果有多个院系名，后续不能直接套用。"""
    text = normalize_display_text(text)
    if not text:
        return []

    parts = re.split(r"[\s|｜/、,，;；:：>]+", text)
    candidates: List[str] = []

    for part in parts:
        part = normalize_display_text(part)
        if part and looks_like_college_name(part):
            candidates.append(part)

    patterns = [
    # 允许“医学院”“药学院”这种三字院系名：学院前可以只有 1 个字。
    r"[\u4e00-\u9fa5A-Za-z0-9（）()·\-]{1,18}?(?:学院|学部|书院|研究院|研究所|教学部|直属系)",
    # 允许“数学系”“中文系”等短系名。
    # 避免从“办公系统/视觉形象识别系统”等词里误切出“办公系/视觉形象识别系”。
    r"[\u4e00-\u9fa5A-Za-z0-9（）()·\-]{1,10}?系(?!统)",
    # 允许“体育部”“基础部”“公共教学部”“思政部”等教学单位。
    r"[\u4e00-\u9fa5A-Za-z0-9（）()·\-]{1,12}?部",
]
    for pat in patterns:
        for m in re.findall(pat, text):
            m = normalize_display_text(m)
            if looks_like_college_name(m):
                candidates.append(m)

    seen = set()
    out: List[str] = []
    for c in candidates:
        key = normalize_text(c)
        if key and key not in seen:
            seen.add(key)
            out.append(c)
    return out

GENERIC_COLLEGE_PREFIXES = {"学院", "院系", "二级学院", "教学院系", "学部院系", "院系部门", "教学单位", "教学机构", "联系"}
BAD_DEPARTMENT_XI_MARKERS = [
    # 常见来自“系统/识别系统/办公系统/管理系统”的误切结果。
    "办公", "系统", "识别", "视觉形象", "形象识别", "统一身份", "认证", "登录",

    # 栏目/事务类，不是教学院系。
    "服务", "导航", "查询", "检索", "下载", "通知", "公告", "动态",
    "招生", "就业", "招聘", "报名", "缴费", "办事", "邮箱", "校友", "信息公开",
]

GOOD_DEPARTMENT_XI_MARKERS = [
    # 常见真实教学系关键词，避免把“X系”规则收得过死。
    "中文", "外文", "外语", "英语", "日语", "俄语", "法语", "德语",
    "数学", "物理", "化学", "生物", "地理", "历史", "哲学", "经济",
    "法律", "法学", "社会", "政治", "汉语", "文学",
    "计算机", "软件", "电子", "通信", "自动化", "机械", "材料", "土木", "建筑",
    "医学", "临床", "口腔", "护理", "药学", "艺术", "音乐", "美术", "体育", "教育",
]
BAD_URL_MARKERS = [
    "news", "notice", "tzgg", "xw", "xinwen", "info", "article", "content", "zhaosheng", "zs", "job", "jy", "login",
]

FILE_EXTENSIONS = (".pdf", ".doc", ".docx", ".xls", ".xlsx", ".zip", ".rar", ".jpg", ".jpeg", ".png")


@dataclass
class SchoolInput:
    school: str
    homepage: str
    yuanxi_url: str


@dataclass
class CollegeRow:
    school: str
    homepage: str
    yuanxi_url: str
    college_name: str = ""
    college_url: str = ""
    status: str = "not_found"  # found / not_found / no_yuanxi_url / blocked / timeout / error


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


# 为高校老站点生成备用访问地址。
def anchor_score(text: str, url: str, base_url: str) -> int:
    """给一个候选院系链接打分。

    分数只用于过滤明显错误项。真正的院系名称判断已经由 looks_like_college_name 完成。
    """
    text_clean = normalize_text(text)
    if is_bad_college_name(text_clean):
        return -999

    p = urlparse(url)
    base_netloc = urlparse(base_url).netloc.lower()
    score = 0

    # 名称后缀越像具体院系，分数越高。
    if text_clean.endswith(("学院", "学部", "书院")):
        score += 90
    if text_clean.endswith(("研究院", "研究所")):
        score += 75
    if looks_like_academic_department_xi(text_clean):
        score += 70
    elif text_clean.endswith("系"):
        score -= 80
    if looks_like_academic_department_bu(text_clean):
        score += 65
    if text_clean.endswith("中心"):
        score += 45

    low_text = text.lower()
    if any(word in low_text for word in ["school of", "college of", "department of", "faculty of", "institute of"]):
        score += 80

    # 同域或学校子域更可信。
    netloc = p.netloc.lower()
    if netloc == base_netloc:
        score += 20
    elif base_netloc and netloc.endswith("." + base_netloc):
        score += 18
    elif netloc:
        score -= 15

    low_url = url.lower()
    if any(m in low_url for m in ["xy", "college", "school", "dept", "department", "faculty", "institute", "xueyuan", "yx"]):
        score += 12
    if any(bad in low_url for bad in BAD_URL_MARKERS):
        score -= 45

    # 名称过长通常是父节点整段文本或新闻标题。
    if len(text_clean) > 18:
        score -= 12
    if len(text_clean) > 24:
        score -= 30

    return score
def build_url_candidates(url: str) -> List[str]:
    """为高校老站点生成备用访问地址。

    常见问题：
    1. https 证书过期或握手失败；
    2. www 子域名证书错误，但裸域名可访问；
    3. http 可访问，但 https 不可访问。

    所以按顺序尝试：原 URL、http/https 互换、www/裸域名互换。
    """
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
        elif host:
            www_host = "www." + host
            add(urlunparse((p.scheme, www_host, p.path, p.params, p.query, p.fragment)))
            if p.scheme == "https":
                add(urlunparse(("http", www_host, p.path, p.params, p.query, p.fragment)))
            elif p.scheme == "http":
                add(urlunparse(("https", www_host, p.path, p.params, p.query, p.fragment)))
    except Exception:
        pass

    return out


def is_probably_url(url: str) -> bool:
    return url.startswith("http://") or url.startswith("https://")


def canonical_url(url: str) -> str:
    """去掉 URL fragment，减少重复。"""
    try:
        p = urlparse(url)
        netloc = p.netloc.lower()
        path = p.path.rstrip("/") or "/"
        return urlunparse(("https", netloc, path, p.params, p.query, ""))
    except Exception:
        return url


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


def find_header(ws, aliases: Iterable[str]) -> Optional[int]:
    alias_set = {normalize_text(a) for a in aliases}
    for col in range(1, ws.max_column + 1):
        value = normalize_text(ws.cell(row=1, column=col).value)
        if value in alias_set:
            return col
    return None


def read_inputs(path: Path, sheet_name: Optional[str]) -> List[SchoolInput]:
    wb = openpyxl.load_workbook(path, read_only=True, data_only=True)
    ws = wb[sheet_name] if sheet_name else (wb["学校官网临时表"] if "学校官网临时表" in wb else wb.active)

    school_col = find_header(ws, ["学校", "school"])
    homepage_col = find_header(ws, ["官网链接", "学校官网", "homepage", "school_url"])
    yuanxi_col = find_header(ws, ["院系设置链接", "院系入口链接", "院系链接", "yuanxi_url"])

    if not school_col or not homepage_col or not yuanxi_col:
        headers = [ws.cell(row=1, column=c).value for c in range(1, ws.max_column + 1)]
        raise ValueError(f"找不到必要列。需要：学校/官网链接/院系设置链接。当前表头: {headers}")

    rows: List[SchoolInput] = []
    seen = set()
    for r in range(2, ws.max_row + 1):
        school = normalize_text(ws.cell(row=r, column=school_col).value)
        homepage = normalize_url(ws.cell(row=r, column=homepage_col).value)
        yuanxi_url = normalize_url(ws.cell(row=r, column=yuanxi_col).value)
        if not school:
            continue
        if school in seen:
            continue
        seen.add(school)
        rows.append(SchoolInput(school=school, homepage=homepage, yuanxi_url=yuanxi_url))
    return rows


async def fetch_html(session: aiohttp.ClientSession, url: str, timeout_sec: int = 35, retries: int = 2) -> Tuple[str, str, str]:
    """返回 html, final_url, error_kind。error_kind 为空表示成功。

    增强点：
    1. timeout 从 25 秒提高到 35 秒；
    2. 对 timeout / 5xx / 连接异常重试；
    3. 如果 https 失败且原 URL 是 https，最后尝试 http；
    4. 兼容部分高校站点错误的 content-type。
    """
    candidates = build_url_candidates(url)

    last_final = url
    last_err = ""
    for candidate_url in candidates:
        for attempt in range(retries + 1):
            try:
                async with session.get(candidate_url, timeout=aiohttp.ClientTimeout(total=timeout_sec), allow_redirects=True) as resp:
                    final_url = str(resp.url)
                    last_final = final_url
                    if resp.status in {403, 412, 429}:
                        last_err = f"blocked_http_{resp.status}"
                        break
                    if resp.status >= 500:
                        last_err = f"http_{resp.status}"
                        if attempt < retries:
                            await asyncio.sleep(1.0 + attempt)
                            continue
                        return "", final_url, last_err
                    if resp.status >= 400:
                        return "", final_url, f"http_{resp.status}"

                    ctype = resp.headers.get("content-type", "").lower()
                    raw = await resp.read()
                    try:
                        html = raw.decode(resp.charset or "utf-8", errors="ignore")
                    except Exception:
                        html = raw.decode("utf-8", errors="ignore")
                    if "text/html" not in ctype and "html" not in html[:500].lower():
                        return "", final_url, "non_html"
                    if is_block_page(html):
                        return "", final_url, "blocked_page"
                    return html, final_url, ""
            except (aiohttp.ClientConnectorSSLError, aiohttp.ClientConnectorCertificateError) as e:
                # 证书错误/SSL 握手错误。不要一直重试同一个 https，直接换下一个候选 URL。
                last_err = f"ssl_error:{type(e).__name__}"
                break
            except asyncio.TimeoutError:
                last_err = "timeout"
                if attempt < retries:
                    await asyncio.sleep(1.0 + attempt)
                    continue
            except Exception as e:
                last_err = f"error:{repr(e)}"
                if attempt < retries:
                    await asyncio.sleep(1.0 + attempt)
                    continue
    return "", last_final, last_err or "error"



def is_bad_college_name(text: str) -> bool:
    """判断文本是否是栏目名/统称，而不是具体院系名称。"""
    text_clean = normalize_text(text)
    if not text_clean:
        return True
    if text_clean in BAD_EXACT_COLLEGE_NAMES:
        return True
    if any(re.match(pat, text_clean) for pat in BAD_COLLEGE_NAME_PATTERNS):
        return True
    if any(bad in text_clean for bad in BAD_TEXT_KEYWORDS):
        return True
    # “学院”单独作为泛称，或者“学院+栏目词”，都不算具体学院。
    if text_clean in GENERIC_COLLEGE_PREFIXES:
        return True
    return False

def looks_like_academic_department_bu(text: str) -> bool:
    """判断“X部”是否像教学单位，而不是行政部门。"""
    text_clean = normalize_text(text)
    if not text_clean.endswith("部"):
        return False
    if len(text_clean) < 2 or len(text_clean) > 14:
        return False
    if is_bad_college_name(text_clean):
        return False

    admin_markers = [
        "组织", "宣传", "统战", "保卫", "财务", "人事", "后勤", "学工", "学生工作", "武装",
        "监察", "审计", "纪检", "基建", "资产", "采购", "保密", "离退休", "校友", "工会",
        "团委", "办公室", "党政", "行政", "招生", "就业", "国际合作", "信息化", "网络",
    ]
    if any(x in text_clean for x in admin_markers):
        return False

    academic_markers = [
        "体育", "基础", "公共", "思政", "马克思", "外语", "数学", "物理", "化学", "实验", "艺术",
        "音乐", "美术", "医学", "护理", "研究生", "继续教育", "通识", "军事", "社科", "人文",
        "教学", "教研", "课程", "文化课", "公共课",
    ]
    if any(x in text_clean for x in academic_markers):
        return True

    return False
def looks_like_academic_department_xi(text: str) -> bool:
    """判断“X系”是否像真实教学系，避免把“办公系统”等误切成“办公系”。"""
    text_clean = normalize_text(text)
    if not text_clean.endswith("系"):
        return False
    if len(text_clean) < 2 or len(text_clean) > 10:
        return False
    if is_bad_college_name(text_clean):
        return False

    # 明显来自系统/栏目/事务入口的误切。
    if any(x in text_clean for x in BAD_DEPARTMENT_XI_MARKERS):
        return False

    # 2-3 字短词误伤率高。除非命中明确学科词，否则不要轻易认作院系。
    if len(text_clean) <= 3 and not any(x in text_clean for x in GOOD_DEPARTMENT_XI_MARKERS):
        return False

    return True


def looks_like_college_name(text: str) -> bool:
    text_clean = normalize_text(text)
    if not text_clean:
        return False
    if len(text_clean) < 2 or len(text_clean) > 24:
        return False
    if is_bad_college_name(text_clean):
        return False

    # 中文院系实体判断。
    # 关键：不能只要包含“学院”就通过；必须是“XX学院”这种具体名称。
    if text_clean.endswith(("学院", "学部", "书院", "研究院", "研究所", "教学部", "直属系")) and len(text_clean) >= 3:
        # 过滤“学院简介/学院领导”等栏目名，以及“二级学院”等统称。
        if is_bad_college_name(text_clean):
            return False
        return True

    # “中文系/数学系/物理系”这种短名称。
    if looks_like_academic_department_xi(text_clean):
        return True

    # “体育部/基础部/公共教学部/思政部”等教学单位。
    if looks_like_academic_department_bu(text_clean):
        return True

    # 中心会误伤，所以要求前面有教学/研究/实验/工程等语义，并过滤栏目/服务中心泛称。
    if text_clean.endswith("中心") and any(x in text_clean for x in ["研究", "实验", "教学", "工程", "创新", "医学", "艺术", "体育"]):
        if any(x in text_clean for x in ["服务中心", "信息中心", "网络中心", "数据中心", "管理中心"]):
            return False
        return True

    # 英文院系实体。
    low = text.strip().lower()
    if any(word.lower() in low for word in ["school of", "college of", "department of", "faculty of", "institute of", "center for"]):
        return True

    return False


# 增强：支持 a 标签父节点/兄弟节点提取学院名

def extract_text_near_anchor(a) -> str:
    """从 a 标签及其局部上下文提取学院名称。

    核心规则：
    - a 自己有具体学院名时，优先用 a 文本；
    - a 文本只是“官网/进入网站/查看详情”时，才借用上下文；
    - 父节点里如果有多个学院名，说明它是列表容器，不能随便拿其中一个。
    """
    own = normalize_display_text(
        a.get_text(" ", strip=True) or a.get("title") or a.get("aria-label") or ""
    )

    own_candidates = extract_college_name_candidates_from_text(own)
    if len(own_candidates) == 1:
        return own_candidates[0]
    if looks_like_college_name(own):
        return own

    own_norm = normalize_text(own)
    generic_anchor_texts = {
        "", "官网", "网站", "进入网站", "进入官网", "主页",
        "学院主页", "查看", "查看详情", "进入", "详细", "浏览学院网站"
    }

    if own_norm not in generic_anchor_texts and len(own_norm) > 4:
        return own

    context_candidates: List[str] = []

    parent = a.parent
    depth = 0
    while parent is not None and depth < 3:
        parent_text = normalize_display_text(parent.get_text(" ", strip=True))
        candidates = extract_college_name_candidates_from_text(parent_text)

        if len(candidates) == 1:
            context_candidates.append(candidates[0])
            break

        if len(candidates) > 1:
            # 关键：父节点里有多个学院名，不能把其中一个套给当前 a。
            break

        if getattr(parent, "name", "") in {"li", "tr", "dd", "dt"}:
            break

        parent = parent.parent
        depth += 1

    sibling_candidates: List[str] = []
    for sib in list(a.previous_siblings)[:2] + list(a.next_siblings)[:2]:
        try:
            sib_text = normalize_display_text(
                sib.get_text(" ", strip=True)
            ) if hasattr(sib, "get_text") else normalize_display_text(str(sib))
        except Exception:
            sib_text = ""
        sibling_candidates.extend(extract_college_name_candidates_from_text(sib_text))

    seen = set()
    unique_sibling = []
    for c in sibling_candidates:
        k = normalize_text(c)
        if k and k not in seen:
            seen.add(k)
            unique_sibling.append(c)

    if len(unique_sibling) == 1:
        context_candidates.append(unique_sibling[0])

    seen = set()
    unique_context = []
    for c in context_candidates:
        k = normalize_text(c)
        if k and k not in seen:
            seen.add(k)
            unique_context.append(c)

    if len(unique_context) == 1:
        return unique_context[0]

    return own


# Helper: extract_container_pair_links
def extract_container_pair_links(soup: BeautifulSoup, base_url: str, min_score: int = 60) -> List[Tuple[int, str, str]]:
    """处理“学院名称和链接分离排列”的页面结构。

    有些学校页面不是 <a>药学院</a>，而是一个容器中先列出多个学院名，旁边/下方再给多个“官网/进入网站”链接。
    如果简单看父节点，就会把同一个名称套到多个链接；如果完全放弃父节点，又会漏掉药学院、医学院等。

    这个函数只在较小的容器内工作，并要求：
    - 容器内能抽取出多个具体院系名称；
    - 容器内链接数量与名称数量接近；
    - 按出现顺序把名称和链接配对。
    """
    items: List[Tuple[int, str, str]] = []
    seen_pairs = set()

    # 只看相对局部的列表/表格/卡片容器，避免整页级容器造成错配。
    containers = soup.select("li, tr, dd, div, p")
    for container in containers:
        text = normalize_display_text(container.get_text(" ", strip=True))
        if not text:
            continue
        text_norm = normalize_text(text)
        if len(text_norm) > 160:
            continue

        names = extract_college_name_candidates_from_text(text)
        if len(names) < 2:
            continue

        anchors = []
        for a in container.select("a[href]"):
            href = (a.get("href") or "").strip()
            if not href or href.startswith("javascript:") or href.startswith("#"):
                continue
            if href.lower().endswith(FILE_EXTENSIONS):
                continue
            own = normalize_text(a.get_text(" ", strip=True) or a.get("title") or a.get("aria-label") or "")
            # 如果 a 自己已经是具体学院名，普通逻辑会处理，这里跳过，避免重复。
            if looks_like_college_name(own):
                continue
            full = canonical_url(urljoin(base_url, href))
            parsed = urlparse(full)
            if parsed.scheme not in {"http", "https"}:
                continue
            # 排除明显不是学院官网的链接。
            if any(bad in full.lower() for bad in BAD_URL_MARKERS):
                continue
            anchors.append(full)

        if not anchors:
            continue

        # 名称和链接数量接近时，按顺序配对。允许有少量多余链接或名称。
        if not (len(names) == len(anchors) or abs(len(names) - len(anchors)) <= 2):
            continue

        pair_count = min(len(names), len(anchors))
        for i in range(pair_count):
            name = names[i]
            url = anchors[i]
            score = anchor_score(name, url, base_url) + 8
            if score < min_score:
                continue
            key = (normalize_text(name), canonical_url(url))
            if key in seen_pairs:
                continue
            seen_pairs.add(key)
            items.append((score, name, url))

    return items


def extract_college_links(html: str, base_url: str, min_score: int = 65) -> List[CollegeRow]:
    soup = BeautifulSoup(html, "lxml")
    pair_items = extract_container_pair_links(soup, base_url, min_score=min_score)
    items: List[Tuple[int, str, str]] = []
    seen = set()

    for a in soup.select("a[href]"):
        href = (a.get("href") or "").strip()
        if not href or href.startswith("javascript:") or href.startswith("#"):
            continue
        if href.lower().endswith(FILE_EXTENSIONS):
            continue

        # 关键增强：不仅看 a 文本，也看父节点/兄弟节点上下文。
        text = extract_text_near_anchor(a)
        if not looks_like_college_name(text):
            continue

        full = canonical_url(urljoin(base_url, href))
        p = urlparse(full)
        if p.scheme not in {"http", "https"}:
            continue

        score = anchor_score(text, full, base_url)
        if score < min_score:
            continue

        key = (normalize_text(text), full)
        if key in seen:
            continue
        seen.add(key)
        items.append((score, text.strip(), full))

    # 补充“名称和链接分离排列”的结果。
    for score, name, url in pair_items:
        key = (normalize_text(name), canonical_url(url))
        if key in seen:
            continue
        seen.add(key)
        items.append((score, name.strip(), canonical_url(url)))

    # 去重：同名学院只保留一个最高分链接。
    # 不能按 URL 再合并，否则会出现“基础医学院”对应多个不同学院链接的问题。
    by_name: Dict[str, Tuple[int, str, str]] = {}
    for score, name, url in items:
        name_key = normalize_text(name)
        old = by_name.get(name_key)
        if old is None:
            by_name[name_key] = (score, name, url)
            continue
        old_score, old_name, old_url = old
        # 如果分数相近，优先保留 URL 中包含名称拼音/英文特征更强的链接；否则保留高分。
        if score > old_score:
            by_name[name_key] = (score, name, url)

    sorted_items = sorted(by_name.values(), key=lambda x: (-x[0], x[1]))
    return [CollegeRow(school="", homepage="", yuanxi_url="", college_name=name, college_url=url, status="found") for score, name, url in sorted_items]


# 二级页抽取
def score_subpage_anchor(a, base_url: str) -> Optional[Tuple[int, str, str]]:
    """给可能包含schools的二级页链接打分。"""
    href = (a.get("href") or "").strip()
    if not href or href.startswith("javascript:") or href.startswith("#"):
        return None
    if href.lower().endswith(FILE_EXTENSIONS):
        return None

    text = normalize_display_text(a.get_text(" ", strip=True) or a.get("title") or a.get("aria-label") or "")
    text_norm = normalize_text(text)
    if not text_norm:
        return None

    score = 0
    for kw in SUBPAGE_KEYWORDS:
        if kw in text_norm or kw.lower() in text.lower():
            score += 80
            if text_norm == kw:
                score += 20

    if score <= 0:
        return None

    full = canonical_url(urljoin(base_url, href))
    parsed = urlparse(full)
    if parsed.scheme not in {"http", "https"}:
        return None

    base_netloc = urlparse(base_url).netloc
    if parsed.netloc == base_netloc:
        score += 20
    elif base_netloc and parsed.netloc.endswith("." + base_netloc):
        score += 15

    low = full.lower()
    if any(x in low for x in ["yx", "xy", "jxdw", "jgsz", "zzjg", "department", "college", "school"]):
        score += 15
    if any(bad in low for bad in BAD_URL_MARKERS):
        score -= 35
    if len(text_norm) > 30:
        score -= 25

    if score < 70:
        return None
    return score, text, full


def extract_subpage_links(html: str, base_url: str, limit: int = MAX_SUBPAGES) -> List[Tuple[int, str, str]]:
    """从院系设置页里提取可能的二级院系列表页。"""
    soup = BeautifulSoup(html, "lxml")
    candidates: List[Tuple[int, str, str]] = []
    seen = set()
    for a in soup.select("a[href]"):
        item = score_subpage_anchor(a, base_url)
        if not item:
            continue
        score, text, url = item
        if url in seen:
            continue
        seen.add(url)
        candidates.append(item)
    candidates.sort(key=lambda x: x[0], reverse=True)
    return candidates[:limit]


async def process_one(session: aiohttp.ClientSession, sem: asyncio.Semaphore, item: SchoolInput, min_score: int) -> List[CollegeRow]:
    if not item.yuanxi_url or not is_probably_url(item.yuanxi_url):
        return [CollegeRow(item.school, item.homepage, item.yuanxi_url, "", "", "no_yuanxi_url")]

    async with sem:
        html, final_url, err = await fetch_html(session, item.yuanxi_url)

    if err:
        if "blocked" in err:
            status = err
        elif err == "timeout":
            status = "timeout"
        elif "ssl_error" in err:
            status = "ssl_error"
        else:
            status = err[:80]
        return [CollegeRow(item.school, item.homepage, item.yuanxi_url, "", "", status)]

    base = final_url or item.yuanxi_url
    rows = extract_college_links(html, base, min_score=min_score)

    # 如果当前页直接抽取太少，进入“教学单位/学院设置/院系机构”等二级页再抽。
    # 这样能覆盖：院系设置页只是分类页，真正schools在下一层的情况。
    subpage_links = []
    if len(rows) < 3:
        subpage_links = extract_subpage_links(html, base, limit=MAX_SUBPAGES)
        extra_rows: List[CollegeRow] = []
        for _, sub_text, sub_url in subpage_links:
            async with sem:
                sub_html, sub_final_url, sub_err = await fetch_html(session, sub_url)
            if sub_err or not sub_html:
                continue
            extra_rows.extend(extract_college_links(sub_html, sub_final_url or sub_url, min_score=min_score))
        if extra_rows:
            rows.extend(extra_rows)

    if not rows:
        return [CollegeRow(item.school, item.homepage, item.yuanxi_url, "", "", "not_found")]

    # 最后再做一次学校内过滤和去重。
    # 如果抽出的“学院名称”包含学校全称，通常是页面标题/栏目标题/面包屑被误抽取，不作为具体院系录入。
    school_key = normalize_text(item.school)
    dedup_by_name: Dict[str, CollegeRow] = {}
    for row in rows:
        row.school = item.school
        row.homepage = item.homepage
        row.yuanxi_url = item.yuanxi_url
        key = normalize_text(row.college_name)
        if not key:
            continue
        if school_key and school_key in key:
            continue
        # 同一学校内同名学院只保留一个，避免“基础医学院”多个链接。
        if key not in dedup_by_name:
            dedup_by_name[key] = row

    if not dedup_by_name:
        return [CollegeRow(item.school, item.homepage, item.yuanxi_url, "", "", "not_found")]
    return list(dedup_by_name.values())


def chunk_schools(schools: List[str], size: int) -> List[List[str]]:
    return [schools[i:i + size] for i in range(0, len(schools), size)]


def safe_sheet_name(prefix: str, schools: List[str]) -> str:
    start_name = schools[0][:4] if schools else ""
    end_name = schools[-1][:4] if schools else ""
    name = f"{prefix}_{start_name}-{end_name}"
    invalid = r"[]:*?/\\"
    for ch in invalid:
        name = name.replace(ch, "")
    return name[:31]


def write_output(path: Path, inputs: List[SchoolInput], result_map: Dict[str, List[CollegeRow]], schools_per_sheet: int) -> None:
    wb = openpyxl.Workbook()
    # 删除默认 sheet
    ws0 = wb.active
    wb.remove(ws0)

    all_schools = [x.school for x in inputs]
    input_by_school = {x.school: x for x in inputs}
    chunks = chunk_schools(all_schools, schools_per_sheet)
    headers = ["学校", "学校官网", "院系设置链接", "学院名称", "学院链接", "状态"]

    header_fill = PatternFill("solid", fgColor="1F4E78")
    header_font = Font(color="FFFFFF", bold=True)
    thin = Side(style="thin", color="D9E2F3")
    border = Border(left=thin, right=thin, top=thin, bottom=thin)

    for idx, schools in enumerate(chunks, start=1):
        ws = wb.create_sheet(safe_sheet_name(f"{idx:02d}", schools))
        ws.append(headers)
        for cell in ws[1]:
            cell.fill = header_fill
            cell.font = header_font
            cell.alignment = Alignment(horizontal="center", vertical="center")
            cell.border = border

        for school in schools:
            rows = result_map.get(school, [])
            if not rows:
                src = input_by_school.get(school)
                rows = [CollegeRow(
                    school=school,
                    homepage=src.homepage if src else "",
                    yuanxi_url=src.yuanxi_url if src else "",
                    college_name="",
                    college_url="",
                    status="pending",
                )]
            for r in rows:
                ws.append([r.school, r.homepage, r.yuanxi_url, r.college_name, r.college_url, r.status])

        ws.freeze_panes = "A2"
        widths = {
            "A": 20,
            "B": 32,
            "C": 42,
            "D": 28,
            "E": 42,
            "F": 14,
        }
        for col, width in widths.items():
            ws.column_dimensions[col].width = width
        for row in ws.iter_rows(min_row=2):
            for cell in row:
                cell.alignment = Alignment(vertical="top", wrap_text=True)
                cell.border = border

    summary = wb.create_sheet("汇总", 0)
    summary.append(["指标", "数量"])
    total_schools = len(inputs)
    found_schools = sum(1 for s in all_schools if any(r.status == "found" for r in result_map.get(s, [])))
    total_college_rows = sum(1 for rows in result_map.values() for r in rows if r.status == "found")
    summary.append(["学校总数", total_schools])
    summary.append(["提取到院系的学校数", found_schools])
    summary.append(["院系链接总数", total_college_rows])
    summary.append(["生成时间", now_str()])
    for cell in summary[1]:
        cell.fill = header_fill
        cell.font = header_font
    summary.column_dimensions["A"].width = 24
    summary.column_dimensions["B"].width = 18

    path.parent.mkdir(parents=True, exist_ok=True)
    wb.save(path)


async def main_async(args) -> None:
    input_path = Path(args.input)
    output_path = Path(args.output)
    cache_path = Path(args.cache)
    if not input_path.exists():
        raise FileNotFoundError(f"找不到输入 Excel: {input_path}")

    inputs = read_inputs(input_path, args.sheet)
    if args.limit:
        inputs = inputs[:args.limit]
    print(f"需要处理学校数: {len(inputs)}")

    raw_cache = load_cache(cache_path)
    result_map: Dict[str, List[CollegeRow]] = {}
    pending: List[SchoolInput] = []
    for item in inputs:
        cached = raw_cache.get(item.school)
        if cached and not args.overwrite:
            result_map[item.school] = [CollegeRow(**x) for x in cached.get("rows", [])]
        else:
            pending.append(item)
    print(f"缓存命中: {len(result_map)}；本次查询: {len(pending)}")

    connector = aiohttp.TCPConnector(limit=args.concurrency * 2)
    sem = asyncio.Semaphore(args.concurrency)
    async with aiohttp.ClientSession(headers=HEADERS, connector=connector) as session:
        processed = 0

        async def worker(item: SchoolInput):
            nonlocal processed
            try:
                rows = await asyncio.wait_for(
                    process_one(session, sem, item, args.min_score),
                    timeout=args.school_timeout,
                )
            except asyncio.TimeoutError:
                rows = [CollegeRow(
                    school=item.school,
                    homepage=item.homepage,
                    yuanxi_url=item.yuanxi_url,
                    college_name="",
                    college_url="",
                    status="school_timeout",
                )]
            except Exception as e:
                rows = [CollegeRow(
                    school=item.school,
                    homepage=item.homepage,
                    yuanxi_url=item.yuanxi_url,
                    college_name="",
                    college_url="",
                    status=f"worker_error:{type(e).__name__}",
                )]

            result_map[item.school] = rows
            raw_cache[item.school] = {"rows": [asdict(r) for r in rows], "checked_at": now_str()}
            save_cache(cache_path, raw_cache)
            processed += 1

            if processed % args.progress_every == 0 or len(result_map) == len(inputs):
                found_schools = sum(1 for rs in result_map.values() if any(r.status == "found" for r in rs))
                college_count = sum(1 for rs in result_map.values() for r in rs if r.status == "found")
                print(f"进度 {len(result_map)}/{len(inputs)} found_schools={found_schools} college_links={college_count}")

            if processed % args.save_every == 0 or len(result_map) == len(inputs):
                write_output(output_path, inputs, result_map, args.schools_per_sheet)
                print(f"已保存: {output_path}")

        tasks = [asyncio.create_task(worker(x)) for x in pending]
        if tasks:
            try:
                await asyncio.gather(*tasks, return_exceptions=True)
            except KeyboardInterrupt:
                print("用户中断，正在保存已完成结果...")
                for t in tasks:
                    t.cancel()
                await asyncio.gather(*tasks, return_exceptions=True)

    write_output(output_path, inputs, result_map, args.schools_per_sheet)
    found_schools = sum(1 for rs in result_map.values() if any(r.status == "found" for r in rs))
    college_count = sum(1 for rs in result_map.values() for r in rs if r.status == "found")
    print(f"完成: {output_path}")
    print(f"found_schools={found_schools}/{len(inputs)} college_links={college_count}")


def parse_args():
    ap = argparse.ArgumentParser(description="Stage3: 从院系设置页抽取各学院/院系链接，每 10 个学校一个 sheet")
    ap.add_argument("--input", default=DEFAULT_INPUT, help="输入 Excel，需包含：学校/官网链接/院系设置链接")
    ap.add_argument("--output", default=DEFAULT_OUTPUT, help="输出 Excel")
    ap.add_argument("--sheet", default=None, help="输入 sheet 名；默认使用第一个 sheet")
    ap.add_argument("--cache", default=DEFAULT_CACHE, help="JSON 缓存路径")
    ap.add_argument("--limit", type=int, default=0, help="只处理前 N 所学校，测试用")
    ap.add_argument("--overwrite", action="store_true", help="忽略缓存，强制重查")
    ap.add_argument("--concurrency", type=int, default=8, help="并发数，默认 8")
    ap.add_argument("--schools-per-sheet", type=int, default=10, help="每个 sheet 包含多少所学校，默认 10")
    ap.add_argument("--min-score", type=int, default=60, help="学院链接最低得分，默认 60；降低可增加召回但可能误匹配")
    ap.add_argument("--save-every", type=int, default=10, help="每处理多少学校保存一次 Excel")
    ap.add_argument("--progress-every", type=int, default=10, help="每处理多少学校打印一次进度")
    ap.add_argument("--school-timeout", type=int, default=90, help="单个学校最大处理秒数，超时记为 school_timeout，默认 90 秒")
    return ap.parse_args()


def main():
    args = parse_args()
    try:
        asyncio.run(main_async(args))
    except KeyboardInterrupt:
        print("用户中断。已完成结果会保存在缓存和阶段性 Excel 中。")


if __name__ == "__main__":
    main()
