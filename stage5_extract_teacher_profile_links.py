#!/usr/bin/env python3
"""stage5 extract teacher profile links. See README.md for usage."""


from __future__ import annotations

import argparse
import asyncio
import json
import re
import time
from dataclasses import asdict, dataclass
from datetime import datetime
from pathlib import Path
from typing import Dict, Iterable, List, Optional, Tuple
from urllib.parse import urljoin, urlparse, urlunparse

import aiohttp
import openpyxl
from bs4 import BeautifulSoup
from openpyxl.styles import Alignment, Border, Font, PatternFill, Side


DEFAULT_INPUT = "faculty.xlsx"
DEFAULT_OUTPUT = "profiles.xlsx"
DEFAULT_CACHE = "stage5_teacher_profile_cache.json"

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

FILE_EXTENSIONS = (
    ".pdf", ".doc", ".docx", ".xls", ".xlsx", ".zip", ".rar",
    ".jpg", ".jpeg", ".png", ".gif", ".mp4", ".mp3",
)

BAD_URL_MARKERS = [
    "news", "notice", "tzgg", "xw", "xinwen", "article", "content",
    "zhaosheng", "zsxx", "job", "jyxx", "download", "login", "logout",
    "mailto:", "javascript:", "beian.miit.gov.cn", "beian", "lib.", "/lib", "library",
    "lxs", "liuxuesheng", "zaixiaosheng", "jiaozhigong", "xiaoyou", "xuesheng",
]

GOOD_PROFILE_URL_MARKERS = [
    "teacher", "teachers", "faculty", "staff", "professor", "tutor", "mentor",
    "szdw", "szll", "sztd", "jsdw", "jsfc", "dsfc", "shizi", "teacherinfo",
    "teacher_detail", "teacher-detail", "view", "info", "detail",
]

GENERIC_DETAIL_TEXTS = {
    "", "详情", "详细", "查看", "查看详情", "个人主页", "个人简介", "个人信息", "更多", "more",
    "进入", "进入主页", "主页", "profile", "homepage", "view", "details", "detail",
}

ACADEMIC_TITLES = [
    "教授", "副教授", "讲师", "助教", "研究员", "副研究员", "助理研究员",
    "高级实验师", "实验师", "工程师", "高级工程师", "博士", "博士后", "硕士",
    "博导", "硕导", "导师", "老师", "先生", "女士",
]

BAD_NAME_WORDS = [
    "学院", "大学", "学校", "中心", "研究院", "研究所", "办公室", "教研室",
    "师资", "教师", "队伍", "团队", "人员", "人才", "专家", "名师", "导师", "教授",
    "简介", "介绍", "概况", "机构", "设置", "领导", "院长", "书记", "主任", "委员",
    "党建", "党政", "经济", "荣誉", "宣传", "水利", "管理", "合作", "合署",
    "文件", "关于", "蓝皮书", "专栏", "双一流", "手册", "规则", "公司",
    "新闻", "通知", "公告", "动态", "招生", "就业", "招聘", "下载", "登录", "注册",
    "更多", "详情", "查看", "首页", "返回", "上一页", "下一页", "上页", "下页", "尾页", "翻页",
    "博士点", "硕士点", "本科", "专业", "课程", "科研", "教学", "成果", "项目",
    "研究生", "博士生", "硕士生", "留学生", "在校生", "教职工", "校友", "校友会", "图书馆",
    "备案", "备案号", "公备", "津教备", "位置", "访客", "高职", "方案", "细则", "产业",
    "实验室", "教育部", "学生处", "信息公开", "统一身份", "办公", "服务", "系统","程系", "查询", "毕业照",
    "计划", "合会", "农经系", "金融系", "国化", "公安厅", "平台", "空间","习近平", "党校", "全景",
    "满族","包括", "习园地", "康评估", "能感知", "家精神", "能竞赛", "简章", "能力","应用", "东软", "黄河路",
    "黑龙江省", "公示", "双创", "金奖", "山北路", "师座", "家长", "座谈会", "公开课", "高校", "申请表", "周年",
    "党委","双学位","公益", "纪委", "通报","文创","解析", "解码", "计算", "山电", "江西"
]

BAD_NAME_EXACTS = {
    "方案", "留学生", "研究生", "博士生", "硕士生", "在校生", "教职工", "图书馆", "备案号",
    "公备", "津教备", "位置", "访客", "高职", "细则", "产业", "校友", "校友会",
    "学生", "下页", "上页", "首页", "尾页", "更多", "详情", "查看", "通知", "公告",
    "动态", "教育", "教育部", "实验室", "生培养", "学生处", "员会", "办公", "服务", "成员", "余项",
    "党建", "经济学", "荣誉榜", "党政办", "师风采", "公室", "合署", "宣传部",
    "水利部", "管理处", "合作", "宁大",
    "文件", "关于", "蓝皮书", "习专栏", "双一流", "全手册", "全规则", "公司","双学位","公益","党委"
}

BAD_NAME_SUFFIXES = (
    "部", "处", "办", "室", "榜", "学", "处室", "公室","系", "厅"
)

COMMON_SURNAME_1_TEXT = """
赵钱孙李周吴郑王冯陈褚卫蒋沈韩杨朱秦尤许何吕施张孔曹严华金魏陶姜
戚谢邹喻柏水窦章云苏潘葛奚范彭郎鲁韦昌马苗凤花方俞任袁柳鲍史唐费廉岑薛雷贺倪汤
滕殷罗毕郝邬安常乐于时傅皮卞齐康伍余元卜顾孟平黄和穆萧尹姚邵湛汪祁毛禹狄米贝明臧计伏成戴
谈宋庞熊纪舒屈项祝董梁杜阮蓝闵席季麻强贾路娄危江童颜郭梅盛林刁钟徐邱骆高夏蔡田胡凌霍虞万支柯昝管卢莫经房裘缪干解应宗丁宣邓郁单杭洪包诸左石崔吉龚程邢裴陆荣翁荀羊於惠甄曲家封芮羿储靳汲邴糜松井段富巫乌焦巴弓牧隗山谷车侯宓蓬全郗班仰秋仲伊宫宁仇栾暴甘斜厉戎祖武符刘景詹束龙叶幸司韶郜黎蓟薄印宿白怀蒲台从鄂索咸籍赖卓蔺屠蒙池乔阴胥能苍双闻莘党翟谭贡劳逄姬申扶堵冉宰郦雍却璩桑桂濮牛寿通边扈燕冀郏浦尚农温别庄晏柴瞿阎充慕连茹习宦艾鱼容向古易慎戈廖庾终暨居衡步都耿满弘匡国文寇广禄阙东欧利师巩聂关荆司敖冷訾辛阚那简饶空曾毋沙养鞠须丰巢关蒯相查后红游竺权逯盖益桓公牟哈麦买拜铁赛阿艾沙海哈买木吐吾依玉加努热迪库克孜帕叶亚马合
"""

COMMON_SURNAME_1 = {ch for ch in COMMON_SURNAME_1_TEXT if "\u4e00" <= ch <= "\u9fff"}

COMMON_SURNAME_2 = [
    "欧阳", "司马", "上官", "诸葛", "东方", "尉迟", "公孙", "夏侯", "令狐", "长孙", "宇文", "司徒", "慕容", "皇甫", "司马"
]


@dataclass
class FacultyInput:
    source_sheet: str
    school: str
    college: str
    faculty_url: str


@dataclass
class TeacherRow:
    source_sheet: str
    school: str
    college: str
    faculty_url: str
    teacher_name: str = ""
    teacher_url: str = ""
    status: str = "not_found"  # found / not_found / no_faculty_url / blocked / timeout / error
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
        return urlunparse((p.scheme or "https", netloc, path, p.params, p.query, ""))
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


def read_inputs(path: Path, sheet_name: Optional[str]) -> List[FacultyInput]:
    wb = openpyxl.load_workbook(path, read_only=True, data_only=True)
    ws = wb[sheet_name] if sheet_name else wb.active

    source_col = find_header(ws, ["来源sheet", "来源", "source_sheet"])
    school_col = find_header(ws, ["学校", "school"])
    college_col = find_header(ws, ["学院名称", "学院", "院系名称", "college"])
    faculty_col = find_header(ws, ["师资页面", "师资链接", "教师队伍链接", "faculty_url"])

    if not source_col or not school_col or not college_col or not faculty_col:
        headers = [ws.cell(row=1, column=c).value for c in range(1, ws.max_column + 1)]
        raise ValueError(f"找不到必要列。需要：来源sheet/学校/学院名称/师资页面。当前表头: {headers}")

    rows: List[FacultyInput] = []
    seen = set()
    for r in range(2, ws.max_row + 1):
        source_sheet = normalize_text(ws.cell(row=r, column=source_col).value)
        school = normalize_text(ws.cell(row=r, column=school_col).value)
        college = normalize_text(ws.cell(row=r, column=college_col).value)
        faculty_url = normalize_url(ws.cell(row=r, column=faculty_col).value)
        if not school:
            continue
        key = (source_sheet, school, college, faculty_url)
        if key in seen:
            continue
        seen.add(key)
        rows.append(FacultyInput(source_sheet=source_sheet, school=school, college=college, faculty_url=faculty_url))
    return rows


async def fetch_html(
    session: aiohttp.ClientSession,
    url: str,
    timeout_sec: int = 8,
    retries: int = 0,
    try_variants: bool = False,
    max_html_bytes: int = 2_000_000,
) -> Tuple[str, str, str]:
    candidates = build_url_candidates(url) if try_variants else [url]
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

                    raw = await resp.content.read(max_html_bytes + 1)
                    if len(raw) > max_html_bytes:
                        raw = raw[:max_html_bytes]
                    try:
                        html = raw.decode(resp.charset or "utf-8", errors="ignore")
                    except Exception:
                        html = raw.decode("utf-8", errors="ignore")
                    ctype = resp.headers.get("content-type", "").lower()
                    if "text/html" not in ctype and "html" not in html[:500].lower():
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
                    await asyncio.sleep(1.0 + attempt)
                    continue
            except Exception as e:
                last_err = f"error:{repr(e)}"
                if attempt < retries:
                    await asyncio.sleep(1.0 + attempt)
                    continue
    return "", last_final, last_err or "error"


def clean_name_candidate(text: str) -> str:
    s = normalize_text(text)
    if not s:
        return ""
    # 去掉常见括号、冒号后的说明。
    s = re.sub(r"[（(].*?[）)]", "", s)
    s = re.split(r"[:：|｜/、,，;；\-—_]+", s)[0]
    # 去掉职称后缀。
    for title in sorted(ACADEMIC_TITLES, key=len, reverse=True):
        if s.endswith(title) and len(s) > len(title) + 1:
            s = s[: -len(title)]
    return s


def is_likely_chinese_name(text: str) -> bool:
    s = clean_name_candidate(text)
    if not s:
        return False
    if s in BAD_NAME_EXACTS:
        return False
    if any(bad in s for bad in BAD_NAME_WORDS):
        return False
    if len(s) <= 4 and s.endswith(BAD_NAME_SUFFIXES):
        return False
    if not re.fullmatch(r"[\u4e00-\u9fa5·]{2,6}", s):
        return False
    pure_len = len(s.replace("·", ""))
    if pure_len < 2 or pure_len > 4:
        return False

    # 少数民族姓名常含“·”，不能用汉族姓氏表强过滤。
    if "·" in s:
        return 3 <= pure_len <= 5

    # 普通中文姓名必须像“姓 + 名”。否则“方案/研究生/图书馆/备案号”等导航词会大量误入。
    if any(s.startswith(sur) for sur in COMMON_SURNAME_2):
        return 3 <= pure_len <= 4
    if s[0] not in COMMON_SURNAME_1:
        return False

    # 2-3 字最常见；4 字如果不是复姓，误判率高，先不收。
    return 2 <= pure_len <= 3


def filter_cached_rows(rows: List[TeacherRow], url_key: str) -> Tuple[List[TeacherRow], str]:
    """缓存可能来自旧规则；读取时重新过滤一次，避免脏结果继续输出。"""
    filtered = [
        r for r in rows
        if r.status != "found" or is_likely_chinese_name(r.teacher_name)
    ]
    if any(r.status == "found" for r in filtered):
        return filtered, "found"
    non_found = [r for r in filtered if r.status != "found"]
    if non_found:
        return non_found, non_found[0].status or "not_found"
    return [TeacherRow("", "", "", url_key, "", "", "not_found", "filtered_cached")], "not_found"


def extract_names_from_text(text: str, max_names: int = 5) -> List[str]:
    text = normalize_display_text(text)
    if not text:
        return []

    candidates: List[str] = []
    # 先按常见分隔符切，优先取短片段。
    parts = re.split(r"[\s|｜/、,，;；:：>]+", text)
    for part in parts:
        name = clean_name_candidate(part)
        if is_likely_chinese_name(name):
            candidates.append(name)

    # 再从“张三 教授 / 李四 副教授”等模式中抽取。
    for m in re.findall(r"([\u4e00-\u9fa5·]{2,6})(?:教授|副教授|讲师|助教|研究员|副研究员|博士|老师|导师)?", text):
        name = clean_name_candidate(m)
        if is_likely_chinese_name(name):
            candidates.append(name)

    seen = set()
    out: List[str] = []
    for c in candidates:
        k = normalize_text(c)
        if k and k not in seen:
            seen.add(k)
            out.append(c)
        if len(out) >= max_names:
            break
    return out


def extract_name_near_anchor(a) -> Tuple[str, str]:
    """返回 name, source_note。优先 a 文本；其次父节点/兄弟节点上下文。"""
    own = normalize_display_text(a.get_text(" ", strip=True) or a.get("title") or a.get("aria-label") or "")
    own_names = extract_names_from_text(own, max_names=2)
    if len(own_names) == 1:
        return own_names[0], "anchor_text"

    own_norm = normalize_text(own).lower()
    if own_norm not in GENERIC_DETAIL_TEXTS and own_names:
        return own_names[0], "anchor_text_weak"

    context_candidates: List[str] = []

    parent = a.parent
    depth = 0
    while parent is not None and depth < 3:
        try:
            parent_text = normalize_display_text(parent.get_text(" ", strip=True))
        except Exception:
            parent_text = ""
        names = extract_names_from_text(parent_text, max_names=3)
        if len(names) == 1:
            context_candidates.append(names[0])
            break
        if len(names) > 1:
            # 表格/列表容器里多个教师名，不把其中一个强行套到当前链接。
            break
        if getattr(parent, "name", "") in {"li", "tr", "dd", "dt"}:
            break
        parent = parent.parent
        depth += 1

    sibling_candidates: List[str] = []
    for sib in list(a.previous_siblings)[:2] + list(a.next_siblings)[:2]:
        try:
            sib_text = normalize_display_text(sib.get_text(" ", strip=True)) if hasattr(sib, "get_text") else normalize_display_text(str(sib))
        except Exception:
            sib_text = ""
        sibling_candidates.extend(extract_names_from_text(sib_text, max_names=3))

    seen = set()
    unique = []
    for c in context_candidates + sibling_candidates:
        k = normalize_text(c)
        if k and k not in seen:
            seen.add(k)
            unique.append(c)

    if len(unique) == 1:
        return unique[0], "context"
    return "", ""


def teacher_anchor_score(name: str, url: str, base_url: str, note: str, anchor_text: str) -> int:
    if not is_likely_chinese_name(name):
        return -999

    score = 0
    if note == "anchor_text":
        score += 100
    elif note == "anchor_text_weak":
        score += 85
    elif note == "context":
        score += 70

    low_url = url.lower()
    if any(x in low_url for x in GOOD_PROFILE_URL_MARKERS):
        score += 18
    if any(x in low_url for x in BAD_URL_MARKERS):
        score -= 80

    p = urlparse(url)
    b = urlparse(base_url)
    if p.netloc.lower() == b.netloc.lower():
        score += 12
    elif b.netloc and p.netloc.lower().endswith("." + b.netloc.lower()):
        score += 10
    elif p.netloc:
        score -= 12

    # “详情/个人主页”这种按钮文本，只有在上下文抽到姓名时才可信。
    text_norm = normalize_text(anchor_text)
    if text_norm in GENERIC_DETAIL_TEXTS and note == "context":
        score += 8

    # URL 太像列表页而不是个人页，降分。
    if any(x in low_url for x in ["list", "index", "category", "cat", "page"]):
        score -= 8

    # 明显的站点导航/备案/图书馆等链接，直接压到阈值以下。
    if any(x in low_url for x in ["beian", "lib.", "/lib", "library", "zaixiaosheng", "jiaozhigong", "xiaoyou", "lxs"]):
        score -= 100

    return score


def extract_teacher_links_from_html(html: str, base_url: str, min_score: int = 65) -> List[TeacherRow]:
    soup = BeautifulSoup(html, "lxml")
    items: List[Tuple[int, str, str, str]] = []
    seen = set()

    for a in soup.select("a[href]"):
        href = (a.get("href") or "").strip()
        if not href or href.startswith("javascript:") or href.startswith("#"):
            continue
        if href.lower().endswith(FILE_EXTENSIONS):
            continue

        full = canonical_url(urljoin(base_url, href))
        p = urlparse(full)
        if p.scheme not in {"http", "https"}:
            continue

        anchor_text = normalize_display_text(a.get_text(" ", strip=True) or a.get("title") or a.get("aria-label") or "")
        name, note = extract_name_near_anchor(a)
        if not name:
            continue

        score = teacher_anchor_score(name, full, base_url, note, anchor_text)
        if score < min_score:
            continue

        key = (normalize_text(name), full)
        if key in seen:
            continue
        seen.add(key)
        items.append((score, name, full, note))

    # 同一教师名可能有重复入口，保留最高分链接。
    by_name: Dict[str, Tuple[int, str, str, str]] = {}
    for score, name, url, note in items:
        key = normalize_text(name)
        old = by_name.get(key)
        if old is None or score > old[0]:
            by_name[key] = (score, name, url, note)

    sorted_items = sorted(by_name.values(), key=lambda x: (-x[0], x[1]))
    return [TeacherRow("", "", "", "", name, url, "found", note) for score, name, url, note in sorted_items]


def score_pagination_anchor(a, base_url: str) -> Optional[Tuple[int, str]]:
    href = (a.get("href") or "").strip()
    if not href or href.startswith("javascript:") or href.startswith("#"):
        return None
    if href.lower().endswith(FILE_EXTENSIONS):
        return None

    text = normalize_text(a.get_text(" ", strip=True) or a.get("title") or a.get("aria-label") or "")
    href_low = href.lower()
    score = 0

    if text in {"下一页", "下页", "后页", "next", ">", "›"}:
        score += 90
    elif re.fullmatch(r"\d{1,3}", text):
        score += 40
    elif "next" in href_low or "page" in href_low or "list" in href_low:
        score += 30

    if score <= 0:
        return None

    full = canonical_url(urljoin(base_url, href))
    p = urlparse(full)
    if p.scheme not in {"http", "https"}:
        return None
    if any(bad in full.lower() for bad in BAD_URL_MARKERS):
        score -= 30
    if score < 35:
        return None
    return score, full


def extract_pagination_links(html: str, base_url: str, limit: int = 5) -> List[str]:
    soup = BeautifulSoup(html, "lxml")
    items: List[Tuple[int, str]] = []
    seen = {canonical_url(base_url)}
    for a in soup.select("a[href]"):
        item = score_pagination_anchor(a, base_url)
        if not item:
            continue
        score, url = item
        if url in seen:
            continue
        seen.add(url)
        items.append((score, url))
    items.sort(key=lambda x: x[0], reverse=True)
    return [url for _, url in items[:limit]]


async def process_faculty_url(
    session: aiohttp.ClientSession,
    sem: asyncio.Semaphore,
    faculty_url: str,
    min_score: int,
    max_pages: int,
    request_timeout: int,
    retries: int,
    try_variants: bool,
    max_html_bytes: int,
) -> Tuple[List[TeacherRow], str]:
    if not faculty_url or not is_probably_url(faculty_url):
        return [], "no_faculty_url"

    async with sem:
        html, final_url, err = await fetch_html(
            session,
            faculty_url,
            timeout_sec=request_timeout,
            retries=retries,
            try_variants=try_variants,
            max_html_bytes=max_html_bytes,
        )
    if err:
        return [], err

    base = final_url or faculty_url
    rows = extract_teacher_links_from_html(html, base, min_score=min_score)

    # 继续抽取少量分页页，防止只抓第一页。
    page_links = extract_pagination_links(html, base, limit=max_pages)
    visited = {canonical_url(base)}
    page_links = [u for u in page_links if u not in visited]

    async def fetch_page(page_url: str) -> Tuple[str, str, str, str]:
        async with sem:
            page_html, page_final, page_err = await fetch_html(
                session,
                page_url,
                timeout_sec=request_timeout,
                retries=retries,
                try_variants=try_variants,
                max_html_bytes=max_html_bytes,
            )
        return page_url, page_html, page_final, page_err

    page_results = await asyncio.gather(*(fetch_page(u) for u in page_links), return_exceptions=True)
    for page_result in page_results:
        if isinstance(page_result, Exception):
            continue
        page_url, page_html, page_final, page_err = page_result
        if page_err or not page_html:
            continue
        rows.extend(extract_teacher_links_from_html(page_html, page_final or page_url, min_score=min_score))

    # 页面级去重。
    by_key: Dict[Tuple[str, str], TeacherRow] = {}
    for r in rows:
        key = (normalize_text(r.teacher_name), canonical_url(r.teacher_url))
        if key[0] and key[1] and key not in by_key:
            by_key[key] = r

    out = list(by_key.values())
    return out, "found" if out else "not_found"


def safe_sheet_name(name: str) -> str:
    name = str(name or "未分组")
    invalid = r"[]:*?/\\"
    for ch in invalid:
        name = name.replace(ch, "")
    return name[:31] or "未分组"


def write_output(path: Path, inputs: List[FacultyInput], result_map: Dict[Tuple[str, str, str, str], List[TeacherRow]]) -> None:
    wb = openpyxl.Workbook()
    ws0 = wb.active
    wb.remove(ws0)

    headers = ["来源sheet", "学校", "学院名称", "师资页面", "教师姓名", "教师个人链接", "状态", "备注"]
    header_fill = PatternFill("solid", fgColor="1F4E78")
    header_font = Font(color="FFFFFF", bold=True)
    thin = Side(style="thin", color="D9E2F3")
    border = Border(left=thin, right=thin, top=thin, bottom=thin)

    # 保持来源sheet原顺序。
    source_order: List[str] = []
    for x in inputs:
        if x.source_sheet not in source_order:
            source_order.append(x.source_sheet)

    for source in source_order:
        ws = wb.create_sheet(safe_sheet_name(source))
        ws.append(headers)
        for cell in ws[1]:
            cell.fill = header_fill
            cell.font = header_font
            cell.alignment = Alignment(horizontal="center", vertical="center")
            cell.border = border

        for item in [x for x in inputs if x.source_sheet == source]:
            key = (item.source_sheet, item.school, item.college, item.faculty_url)
            rows = result_map.get(key, [])
            if not rows:
                rows = [TeacherRow(item.source_sheet, item.school, item.college, item.faculty_url, "", "", "pending", "")]
            for r in rows:
                ws.append([r.source_sheet, r.school, r.college, r.faculty_url, r.teacher_name, r.teacher_url, r.status, r.note])

        ws.freeze_panes = "A2"
        widths = {"A": 24, "B": 20, "C": 28, "D": 44, "E": 16, "F": 44, "G": 18, "H": 18}
        for col, width in widths.items():
            ws.column_dimensions[col].width = width
        for row in ws.iter_rows(min_row=2):
            for cell in row:
                cell.alignment = Alignment(vertical="top", wrap_text=True)
                cell.border = border

    summary = wb.create_sheet("汇总", 0)
    total_faculty_pages = len(inputs)
    found_pages = sum(1 for k, rs in result_map.items() if any(r.status == "found" for r in rs))
    teacher_links = sum(1 for rs in result_map.values() for r in rs if r.status == "found")
    summary_rows = [
        ["指标", "数量"],
        ["师资页面输入行数", total_faculty_pages],
        ["提取到教师链接的输入行数", found_pages],
        ["教师个人链接总数", teacher_links],
        ["生成时间", now_str()],
    ]
    for row in summary_rows:
        summary.append(row)
    for cell in summary[1]:
        cell.fill = header_fill
        cell.font = header_font
    summary.column_dimensions["A"].width = 28
    summary.column_dimensions["B"].width = 22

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
        inputs = inputs[: args.limit]
    print(f"需要处理师资页面行数: {len(inputs)}")

    raw_cache = load_cache(cache_path)
    result_map: Dict[Tuple[str, str, str, str], List[TeacherRow]] = {}

    # 页面级缓存：同一个师资页面只爬一次，再复用到所有相同 URL 的输入行。
    url_to_items: Dict[str, List[FacultyInput]] = {}
    for item in inputs:
        url_key = canonical_url(item.faculty_url) if item.faculty_url else ""
        url_to_items.setdefault(url_key, []).append(item)

    pending_urls: List[str] = []
    page_result_cache: Dict[str, List[TeacherRow]] = {}
    page_status_cache: Dict[str, str] = {}

    for url_key, items in url_to_items.items():
        cached = raw_cache.get(url_key)
        if cached and not args.overwrite:
            page_rows = [TeacherRow(**x) for x in cached.get("rows", [])]
            page_rows, cached_status = filter_cached_rows(page_rows, url_key)

            # 只复用成功缓存。旧规则产生的 not_found/timeout/error 很可能是脏缓存，默认重新查询。
            if cached_status == "found" and any(r.status == "found" for r in page_rows):
                page_result_cache[url_key] = page_rows
                page_status_cache[url_key] = cached_status
            else:
                pending_urls.append(url_key)
        else:
            pending_urls.append(url_key)

    print(f"唯一师资页面数: {len(url_to_items)}；缓存命中: {len(page_result_cache)}；本次查询: {len(pending_urls)}")

    connector = aiohttp.TCPConnector(limit=args.concurrency * 2)
    sem = asyncio.Semaphore(args.concurrency)
    processed = 0
    cache_dirty = 0
    active: Dict[int, Tuple[str, float]] = {}
    stop_heartbeat = asyncio.Event()

    async with aiohttp.ClientSession(headers=HEADERS, connector=connector) as session:
        queue: asyncio.Queue[str] = asyncio.Queue()
        for url in pending_urls:
            queue.put_nowait(url)

        async def heartbeat():
            if args.heartbeat_every <= 0:
                return
            while not stop_heartbeat.is_set():
                try:
                    await asyncio.wait_for(stop_heartbeat.wait(), timeout=args.heartbeat_every)
                    return
                except asyncio.TimeoutError:
                    pass
                if not active:
                    continue
                now = time.monotonic()
                slow = sorted(active.values(), key=lambda x: x[1])[:3]
                samples = " | ".join(f"{int(now - started)}s {url[:90]}" for url, started in slow)
                print(
                    f"心跳 processed={processed}/{len(pending_urls)} active={len(active)} "
                    f"queue={queue.qsize()} slow={samples}",
                    flush=True,
                )

        async def worker(worker_id: int):
            nonlocal processed, cache_dirty
            while True:
                try:
                    url_key = queue.get_nowait()
                except asyncio.QueueEmpty:
                    return
                active[worker_id] = (url_key, time.monotonic())
                try:
                    rows, status = await asyncio.wait_for(
                        process_faculty_url(
                            session,
                            sem,
                            url_key,
                            args.min_score,
                            args.max_pages,
                            args.request_timeout,
                            args.retries,
                            args.try_url_variants,
                            args.max_html_bytes,
                        ),
                        timeout=args.page_timeout,
                    )
                    if not rows:
                        rows = [TeacherRow("", "", "", url_key, "", "", status, "")]
                except asyncio.TimeoutError:
                    rows = [TeacherRow("", "", "", url_key, "", "", "page_timeout", "")]
                    status = "page_timeout"
                except Exception as e:
                    rows = [TeacherRow("", "", "", url_key, "", "", f"worker_error:{type(e).__name__}", "")]
                    status = f"worker_error:{type(e).__name__}"

                page_result_cache[url_key] = rows
                page_status_cache[url_key] = status
                raw_cache[url_key] = {"rows": [asdict(r) for r in rows], "status": status, "checked_at": now_str()}
                cache_dirty += 1
                processed += 1

                # 将页面级结果展开回输入行。
                for item in url_to_items.get(url_key, []):
                    key = (item.source_sheet, item.school, item.college, item.faculty_url)
                    expanded: List[TeacherRow] = []
                    for r in rows:
                        expanded.append(TeacherRow(
                            item.source_sheet,
                            item.school,
                            item.college,
                            item.faculty_url,
                            r.teacher_name,
                            r.teacher_url,
                            r.status,
                            r.note,
                        ))
                    result_map[key] = expanded

                if processed % args.progress_every == 0 or processed == len(pending_urls):
                    found_pages = sum(1 for rs in page_result_cache.values() if any(r.status == "found" for r in rs))
                    teacher_count = sum(1 for rs in page_result_cache.values() for r in rs if r.status == "found")
                    print(f"进度 {processed}/{len(pending_urls)} found_pages={found_pages} teacher_links={teacher_count}")

                if processed % args.save_every == 0 or processed == len(pending_urls):
                    if cache_dirty:
                        save_cache(cache_path, raw_cache)
                        cache_dirty = 0
                    write_output(output_path, inputs, result_map,)
                    print(f"已保存: {output_path}")

                active.pop(worker_id, None)
                queue.task_done()

        heartbeat_task = asyncio.create_task(heartbeat())
        workers = [asyncio.create_task(worker(i)) for i in range(args.concurrency)]
        try:
            await asyncio.gather(*workers)
        finally:
            stop_heartbeat.set()
            await heartbeat_task

    if cache_dirty:
        save_cache(cache_path, raw_cache)

    # 把缓存命中的页面也展开回输入行。
    for url_key, items in url_to_items.items():
        rows = page_result_cache.get(url_key, [])
        if not rows:
            rows = [TeacherRow("", "", "", url_key, "", "", page_status_cache.get(url_key, "pending"), "")]
        for item in items:
            key = (item.source_sheet, item.school, item.college, item.faculty_url)
            if key in result_map:
                continue
            result_map[key] = [TeacherRow(item.source_sheet, item.school, item.college, item.faculty_url, r.teacher_name, r.teacher_url, r.status, r.note) for r in rows]

    write_output(output_path, inputs, result_map)
    found_pages = sum(1 for rs in result_map.values() if any(r.status == "found" for r in rs))
    teacher_count = sum(1 for rs in result_map.values() for r in rs if r.status == "found")
    print(f"完成: {output_path}")
    print(f"found_input_rows={found_pages}/{len(inputs)} teacher_links={teacher_count}")


def parse_args():
    ap = argparse.ArgumentParser(description="Stage4: 从师资页面抽取教师个人链接")
    ap.add_argument("--input", default=DEFAULT_INPUT, help="输入 Excel，需包含：来源sheet/学校/学院名称/师资页面")
    ap.add_argument("--output", default=DEFAULT_OUTPUT, help="输出 Excel")
    ap.add_argument("--sheet", default=None, help="输入 sheet 名；默认使用第一个 sheet")
    ap.add_argument("--cache", default=DEFAULT_CACHE, help="JSON 缓存路径")
    ap.add_argument("--limit", type=int, default=0, help="只处理前 N 行，测试用")
    ap.add_argument("--overwrite", action="store_true", help="忽略缓存，强制重查")
    ap.add_argument("--concurrency", type=int, default=8, help="并发数，默认 8")
    ap.add_argument("--request-timeout", type=int, default=8, help="单次 HTTP 请求超时秒数，默认 8")
    ap.add_argument("--retries", type=int, default=0, help="单个 URL 请求失败后的重试次数，默认 0")
    ap.add_argument("--try-url-variants", action="store_true", help="请求失败时额外尝试 http/https、www/非www 变体；更慢但覆盖率略高")
    ap.add_argument("--max-html-bytes", type=int, default=2_000_000, help="每个页面最多读取的 HTML 字节数，默认 2000000")
    ap.add_argument("--min-score", type=int, default=65, help="教师个人链接最低得分，默认 65")
    ap.add_argument("--max-pages", type=int, default=5, help="每个师资页面最多追加抓取几个分页页，默认 5")
    ap.add_argument("--save-every", type=int, default=20, help="每处理多少唯一师资页面保存一次 Excel")
    ap.add_argument("--progress-every", type=int, default=20, help="每处理多少唯一师资页面打印一次进度")
    ap.add_argument("--heartbeat-every", type=int, default=10, help="每隔多少秒打印一次正在处理的慢 URL，0 表示关闭")
    ap.add_argument("--page-timeout", type=int, default=30, help="单个师资页面最大处理秒数，默认 30 秒")
    return ap.parse_args()


def main():
    args = parse_args()
    try:
        asyncio.run(main_async(args))
    except KeyboardInterrupt:
        print("用户中断。已完成结果会保存在缓存和阶段性 Excel 中。")


if __name__ == "__main__":
    main()
