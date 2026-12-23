#!/usr/bin/env python3
"""stage1 discover school urls. See README.md for usage."""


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
from urllib.parse import parse_qs, quote_plus, unquote, urljoin, urlparse, urlunparse

import aiohttp
import base64
import pandas as pd
import tldextract
from bs4 import BeautifulSoup


# 这些域名通常不是学校官网，而是百科、考研、高考、新闻、社交平台等第三方页面。
# 搜索结果里经常混入这些网站，所以在候选 URL 阶段就要排除。
BLACKLIST_DOMAINS = {
    "baidu.com", "baike.baidu.com", "wikipedia.org", "zh.wikipedia.org",
    "so.com", "sogou.com", "bing.com", "google.com", "chsi.com.cn",
    "eol.cn", "kaoyan.com", "yz.chsi.com.cn", "dxsbb.com", "gaokao.com",
    "zhihu.com", "weibo.com", "bilibili.com", "douyin.com", "toutiao.com",
    "163.com", "qq.com", "sina.com.cn", "sohu.com", "ifeng.com",
}

# 即使域名看起来不是黑名单，有些 URL 路径也明显不像学校官网首页。
# 例如 /news/、/article/、招生、排名等，一般是新闻页、招生页或第三方内容页。
BAD_URL_PATTERNS = [
    r"/news/", r"/info/", r"/article/", r"/content/", r"/zhaosheng", r"招生",
    r"baike", r"百科", r"kaoyan", r"考研", r"rank", r"排名",
]

# 请求头伪装成普通浏览器，降低被高校官网或搜索页直接拒绝的概率。
# 但这不是绕过反爬，只是让正常公开页面更容易返回 HTML。
COMMON_HEADERS = {
    "User-Agent": (
        "Mozilla/5.0 (Macintosh; Intel Mac OS X 10_15_7) "
        "AppleWebKit/537.36 (KHTML, like Gecko) "
        "Chrome/124.0 Safari/537.36"
    ),
    "Accept": "text/html,application/xhtml+xml,application/xml;q=0.9,*/*;q=0.8",
    "Accept-Language": "zh-CN,zh;q=0.9,en;q=0.8",
}

SCHOOL_HINT_WORDS = ["大学", "学院", "学校", "University", "College", "Institute"]



@dataclass
class SchoolResult:
    # 原始学校名，作为缓存 key 和输出表主键。
    school: str

    # 最终识别出的学校官网 URL。只有 found 或 low_confidence 时通常会有值。
    school_url: str = ""

    # 查询状态：
    # found            高置信找到官网
    # low_confidence   找到候选，但分数不够高，需要人工确认
    # not_found        正常搜索/验证后没找到
    # search_blocked   搜索引擎返回反爬/封禁页面
    # blocked          候选网站拒绝访问
    # timeout          候选网站超时
    # error            其他异常
    status: str = "not_found"

    # 来源：
    # from_existing_college_domain  从原表已有链接反推出的学校域名
    # search_verified_html          搜索引擎发现候选后，再访问 HTML 验证
    # cache                         从 JSON 缓存读取
    source: str = ""

    # 置信分。分数越高越像学校官网。
    score: int = 0

    # HTML title，用来人工判断候选是否正确。
    title: str = ""

    # 请求重定向后的最终 URL。
    final_url: str = ""

    # 查询时间。
    checked_at: str = ""

    # 简短备注，记录命中了哪些规则或失败原因。
    note: str = ""

    # 候选 URL 和候选打分摘要，方便排查为什么没找到。
    candidates: str = ""


def now_str() -> str:
    return datetime.now().strftime("%Y-%m-%d %H:%M:%S")


def normalize_school_name(s: object) -> str:
    # 统一学校名格式，避免“北京 大学”和“北京大学”被当成两个学校。
    # 注意：这里没有强行删除括号内容，因为“哈尔滨工业大学（威海）”这类校区信息可能有用。
    if pd.isna(s):
        return ""
    text = str(s).strip()
    text = re.sub(r"\s+", "", text)
    # 常见括号备注不用于匹配，例如 “XX大学（威海）”保留主名和括号内容都可能有用，先不强删
    return text


def short_school_names(school: str) -> List[str]:
    # 为匹配准备几个备用名称。
    # 例如“北京大学（医学部）”既可以用全称匹配，也可以用去括号后的“北京大学”匹配。
    names = [school]
    # 去掉括号内容作为备用匹配名
    no_paren = re.sub(r"[（(].*?[）)]", "", school).strip()
    if no_paren and no_paren not in names:
        names.append(no_paren)
    # 常见简称：去掉 “大学/学院” 后作为弱匹配，不单独作为强证据
    base = re.sub(r"(大学|学院|学校)$", "", no_paren)
    if len(base) >= 2 and base not in names:
        names.append(base)
    return names


def is_probably_url(x: object) -> bool:
    if pd.isna(x):
        return False
    s = str(x).strip()
    return s.startswith("http://") or s.startswith("https://")


def normalize_url(url: str) -> str:
    url = str(url).strip()
    if not url:
        return ""
    if url.startswith("//"):
        url = "https:" + url
    if not url.startswith(("http://", "https://")):
        url = "https://" + url
    return url


def domain_key(url: str) -> str:
    try:
        ext = tldextract.extract(url)
        if not ext.domain or not ext.suffix:
            return ""
        return f"{ext.domain}.{ext.suffix}".lower()
    except Exception:
        return ""


def origin_url(url: str) -> str:
    p = urlparse(normalize_url(url))
    if not p.netloc:
        return ""
    return urlunparse((p.scheme or "https", p.netloc, "/", "", "", ""))


def root_domain_candidates(url: str) -> List[str]:
    """从已有学院链接中提取可能的学校官网候选。"""
    # 如果原表已经有某个学院链接，例如 https://cs.xxx.edu.cn/，
    # 那么这个链接本身可能不是学校官网，但它能帮助我们推断：
    # 1) 学院子域名 origin: https://cs.xxx.edu.cn/
    # 2) 学校主域名: https://www.xxx.edu.cn/
    # 3) 学校裸域名: https://xxx.edu.cn/
    # 这些候选后面仍然要访问 HTML 验证，不能直接当成最终答案。
    url = normalize_url(url)
    p = urlparse(url)
    if not p.netloc:
        return []
    ext = tldextract.extract(url)
    registered = f"{ext.domain}.{ext.suffix}" if ext.domain and ext.suffix else ""
    out = []
    # 学院链接原始 origin，例如 https://cs.xxx.edu.cn/
    ori = origin_url(url)
    if ori:
        out.append(ori)
    # 学校主域名，例如 https://www.xxx.edu.cn/ 和 https://xxx.edu.cn/
    if registered:
        out.append(f"https://www.{registered}/")
        out.append(f"https://{registered}/")
        out.append(f"http://www.{registered}/")
        out.append(f"http://{registered}/")
    # 去重保序
    seen, final = set(), []
    for u in out:
        if u not in seen:
            seen.add(u)
            final.append(u)
    return final


def is_blacklisted(url: str) -> bool:
    # 黑名单用于提前排除明显不可能是官网的搜索结果。
    # 这一步可以减少无效 HTML 请求，也能降低误把百科/新闻页当官网的概率。
    d = domain_key(url)
    if not d:
        return True
    if d in BLACKLIST_DOMAINS:
        return True
    low = url.lower()
    return any(re.search(p, low, re.I) for p in BAD_URL_PATTERNS)


def clean_text(html: str, max_chars: int = 20000) -> Tuple[str, str]:
    soup = BeautifulSoup(html or "", "lxml")
    title = soup.title.get_text(" ", strip=True) if soup.title else ""
    for tag in soup(["script", "style", "noscript", "svg"]):
        tag.decompose()
    text = soup.get_text(" ", strip=True)
    text = re.sub(r"\s+", " ", text)
    return title[:300], text[:max_chars]


async def fetch_html(session: aiohttp.ClientSession, url: str, timeout_sec: int = 12) -> Tuple[str, str, int, str]:
    """访问一个 URL，返回 html、最终 URL、HTTP 状态码、错误类型。

    这里是全脚本最核心的网络请求函数。
    后续无论是验证已有链接、验证搜索结果，还是读取搜索页 HTML，都会调用它。

    返回值说明：
    - html: 页面 HTML；失败时为空字符串
    - final_url: 跳转后的最终 URL
    - status_code: HTTP 状态码
    - error_kind: 空字符串表示成功；blocked/timeout/non_html/http_404 等表示失败原因
    """
    url = normalize_url(url)
    try:
        async with session.get(url, timeout=aiohttp.ClientTimeout(total=timeout_sec), allow_redirects=True) as resp:
            status = resp.status
            ctype = resp.headers.get("content-type", "").lower()
            if status in {403, 401, 429}:
                return "", str(resp.url), status, "blocked"
            if status >= 400:
                return "", str(resp.url), status, f"http_{status}"
            if "text/html" not in ctype and "application/xhtml" not in ctype and ctype:
                # 有些老站不写 text/html，也可能为空；这里只排除明确非 HTML 的文件
                if any(x in ctype for x in ["pdf", "word", "excel", "image"]):
                    return "", str(resp.url), status, "non_html"
            data = await resp.read()
            # aiohttp 自带解码失败时，手动兜底
            try:
                html = data.decode(resp.charset or "utf-8", errors="ignore")
            except Exception:
                html = data.decode("utf-8", errors="ignore")
            return html, str(resp.url), status, ""
    except asyncio.TimeoutError:
        return "", url, 0, "timeout"
    except aiohttp.ClientConnectorCertificateError:
        return "", url, 0, "ssl_error"
    except aiohttp.ClientError as e:
        return "", url, 0, f"client_error:{type(e).__name__}"
    except Exception as e:
        return "", url, 0, f"error:{type(e).__name__}"


def score_school_page(school: str, url: str, final_url: str, title: str, text: str) -> Tuple[int, str]:
    """根据 HTML 内容判断这个候选是否像学校官网。"""
    # 这个函数决定“候选 URL 是否像学校官网”。
    # 它不是简单判断 URL，而是综合 title、正文、域名、路径、常见官网栏目来打分。
    # 只有分数足够高，脚本才会自动认为 found；中等分数则标记 low_confidence。
    score = 0
    notes = []
    names = short_school_names(school)
    joined = (title + " " + text[:5000]).lower()
    d = domain_key(final_url or url)

    # 内容匹配
    if school and school in title:
        score += 100; notes.append("title_exact_school")
    elif any(n and n in title for n in names[:2]):
        score += 70; notes.append("title_school_variant")
    if school and school in text[:5000]:
        score += 70; notes.append("body_exact_school")
    elif any(n and len(n) >= 3 and n in text[:5000] for n in names[:2]):
        score += 35; notes.append("body_school_variant")

    # 域名偏好
    if d.endswith("edu.cn") or d.endswith("edu"):
        score += 45; notes.append("edu_domain")
    if d.endswith("ac.cn"):
        score += 25; notes.append("ac_domain")
    if "www." in (urlparse(final_url or url).netloc.lower()):
        score += 10; notes.append("www_home")

    # 路径越接近首页越好
    path = urlparse(final_url or url).path.strip("/")
    if path in {"", "index.html", "index.htm", "main.htm", "main.html"}:
        score += 30; notes.append("homepage_path")
    else:
        score -= 10; notes.append("non_homepage_path")

    # 学校官网常见内容
    for kw in ["学校概况", "学校简介", "机构设置", "院系设置", "招生就业", "科学研究", "人才培养"]:
        if kw in text[:8000]:
            score += 8
    for kw in SCHOOL_HINT_WORDS:
        if kw.lower() in joined:
            score += 5

    # 排除明显非官网
    if is_blacklisted(final_url or url):
        score -= 200; notes.append("blacklisted")
    if any(x in joined for x in ["百度百科", "百科", "考研", "高考", "排名", "录取分数线"]):
        score -= 100; notes.append("third_party_content")

    return score, ",".join(notes)


def unwrap_search_href(href: str, base_url: str) -> str:
    """把搜索引擎结果里的跳转链接还原成真实 URL。兼容 Bing / DuckDuckGo。"""
    # 搜索引擎结果里的 href 不一定直接是目标网址。
    # DuckDuckGo 常把真实链接放在 uddg= 参数里；
    # Bing 有时用 /ck/a 跳转，并把真实链接编码在 u=a1... 参数里。
    # 如果不还原这些跳转链接，脚本会误以为没有搜索结果。
    if not href:
        return ""
    href = href.strip()
    if href.startswith("//"):
        href = "https:" + href
    elif href.startswith("/"):
        href = urljoin(base_url, href)

    parsed = urlparse(href)
    qs = parse_qs(parsed.query)

    # DuckDuckGo html 结果常见格式：/l/?uddg=https%3A%2F%2F...
    for key in ["uddg", "url", "q"]:
        vals = qs.get(key)
        if vals:
            val = unquote(vals[0])
            if val.startswith("http"):
                return val

    # Bing /ck/a 有时把目标放在 u=a1 + base64url(...) 里
    vals = qs.get("u")
    if vals:
        raw = vals[0]
        if raw.startswith("http"):
            return unquote(raw)
        if raw.startswith("a1"):
            payload = raw[2:]
            payload += "=" * (-len(payload) % 4)
            try:
                decoded = base64.urlsafe_b64decode(payload.encode()).decode("utf-8", errors="ignore")
                if decoded.startswith("http"):
                    return decoded
            except Exception:
                pass

    if href.startswith("http"):
        return href
    return ""


async def search_candidates(session: aiohttp.ClientSession, school: str, max_results: int = 12) -> List[str]:
    """多搜索入口发现候选 URL。搜索只做候选发现，后续必须 fetch HTML 验证。"""
    # 注意：这个函数只负责“发现候选 URL”，不负责最终判断。
    # 搜索引擎返回的第一条也可能是百科、新闻、招生页，所以后面必须再调用 validate_candidates 访问 HTML 验证。
    # search_delay 用来降低被搜索引擎限流的概率；如果当前 IP 已被封，状态会返回 search_blocked。
    queries = [
        f"{school} 官网",
        f"{school} 官方网站",
        f"{school} 学校官网",
    ]
    search_bases = [
        "https://www.bing.com/search?q=",
        "https://cn.bing.com/search?q=",
        "https://duckduckgo.com/html/?q=",
        "https://html.duckduckgo.com/html/?q=",
    ]

    urls: List[str] = []
    debug_notes: List[str] = []
    for q in queries:
        for base in search_bases:
            search_url = base + quote_plus(q)
            html, final_url, status, err = await fetch_html(session, search_url, timeout_sec=15)
            if err or not html:
                debug_notes.append(f"{urlparse(base).netloc}:{err or status}")
                continue

            soup = BeautifulSoup(html, "lxml")
            anchors = soup.select("li.b_algo h2 a")
            anchors += soup.select("a.result__a")
            anchors += soup.select("a[href]")

            for a in anchors:
                href = unwrap_search_href(a.get("href", ""), final_url or search_url)
                if href.startswith("http") and not is_blacklisted(href):
                    urls.append(href)
                    ori = origin_url(href)
                    if ori and not is_blacklisted(ori):
                        urls.append(ori)
                if len(urls) >= max_results:
                    break
            if len(urls) >= max_results:
                break
        if len(urls) >= max_results:
            break

    seen, out = set(), []
    for u in urls:
        if u and u not in seen and not is_blacklisted(u):
            seen.add(u)
            out.append(u)
    return out[:max_results]


async def validate_candidates(
    session: aiohttp.ClientSession,
    school: str,
    candidates: Iterable[Tuple[str, str]],
    sem: asyncio.Semaphore,
) -> SchoolResult:
    # 对一批候选 URL 进行 HTML 验证和打分。
    # 这里会并发访问候选链接，然后用 score_school_page 给每个页面评分，最后保留最高分。
    # sem 用来限制并发，避免一次性打开太多高校网站。
    best = SchoolResult(school=school, checked_at=now_str())
    cand_notes = []
    async def one(url: str, source: str):
        # 验证单个候选链接：先抓 HTML，再清洗正文，最后打分。
        # 返回 item 是结构化结果；note 是给 candidates 字段看的调试摘要。
        async with sem:
            html, final_url, status, err = await fetch_html(session, url)
            if err or not html:
                return None, f"{url} [{source}] {err or status}"
            title, text = clean_text(html)
            score, note = score_school_page(school, url, final_url, title, text)
            return {
                "url": url,
                "final_url": final_url,
                "source": source,
                "score": score,
                "title": title,
                "note": note,
            }, f"{final_url} [{source}] score={score} {title[:60]}"

    tasks = [one(u, src) for u, src in candidates if u and not is_blacklisted(u)]
    if not tasks:
        best.note = "no_candidate"
        return best
    for coro in asyncio.as_completed(tasks):
        item, note = await coro
        cand_notes.append(note)
        if item and item["score"] > best.score:
            best.school_url = item["final_url"] or item["url"]
            best.final_url = item["final_url"]
            best.source = item["source"]
            best.score = int(item["score"])
            best.title = item["title"]
            best.note = item["note"]
    best.candidates = " | ".join(cand_notes[:20])
    if best.score >= 120:
        best.status = "found"
    elif best.score >= 80:
        best.status = "low_confidence"
    else:
        best.school_url = ""
        best.status = "not_found"
    return best


def collect_existing_college_url_candidates(df: pd.DataFrame, school_col: str, college_url_col: Optional[str]) -> Dict[str, List[str]]:
    # 从原 Excel 的“官网链接/学院链接”列里收集候选。
    # 对第一阶段来说，这一列即使不是学校官网，也有价值：它可能包含学校主域名。
    out: Dict[str, List[str]] = {}
    if not college_url_col or college_url_col not in df.columns:
        return out
    for _, row in df[[school_col, college_url_col]].dropna(subset=[school_col]).iterrows():
        school = normalize_school_name(row[school_col])
        if not school or not is_probably_url(row.get(college_url_col, "")):
            continue
        url = str(row[college_url_col]).strip()
        out.setdefault(school, [])
        out[school].extend(root_domain_candidates(url))
    # 去重保序并限制数量，避免一个学校有太多学院链接导致候选爆炸
    for school, urls in list(out.items()):
        seen, final = set(), []
        for u in urls:
            if u and u not in seen and not is_blacklisted(u):
                seen.add(u); final.append(u)
        out[school] = final[:12]
    return out


async def discover_one_school(
    session: aiohttp.ClientSession,
    school: str,
    existing_candidates: List[str],
    validate_sem: asyncio.Semaphore,
    search_sem: asyncio.Semaphore,
) -> SchoolResult:
    # 查询一个学校官网的主流程：
    # 1) 先用原表已有链接反推学校域名并验证；
    # 2) 如果第一步没有高置信结果，再用搜索引擎找候选；
    # 3) 搜索到的候选仍然必须 HTML 验证；
    # 4) 如果搜索被封，返回 search_blocked，而不是 not_found。
    school = normalize_school_name(school)
    if not school:
        return SchoolResult(school=school, status="empty_school", checked_at=now_str(), note="empty_school")

    candidates: List[Tuple[str, str]] = []
    for u in existing_candidates:
        candidates.append((u, "from_existing_college_domain"))

    # 第一轮：已有学院链接反推的域名先验证。成功则不用搜索。
    if candidates:
        first = await validate_candidates(session, school, candidates, validate_sem)
        if first.status == "found":
            return first

    # 第二轮：搜索只用于发现候选，候选仍需 HTML 验证。
    async with search_sem:
        search_urls = await search_candidates(session, school, max_results=12)
    candidates2 = [(u, "search_verified_html") for u in search_urls]
    if candidates2:
        second = await validate_candidates(session, school, candidates2, validate_sem)
        # 如果第一轮有低置信，第二轮没找到，但第一轮分数更高，可以保留低置信候选
        if candidates:
            first = await validate_candidates(session, school, candidates, validate_sem)
            if first.score > second.score:
                return first
        return second

    return SchoolResult(school=school, status="not_found", checked_at=now_str(), note="search_no_candidates")


def load_cache(path: Path) -> Dict[str, dict]:
    # 读取 JSON 缓存。缓存用于断点续跑：已经查过的学校下次不用重复查。
    if path.exists():
        try:
            return json.loads(path.read_text(encoding="utf-8"))
        except Exception:
            return {}
    return {}


def save_cache(path: Path, cache: Dict[str, dict]) -> None:
    """原子写入 JSON 缓存。每处理完一个学校都可以调用，速度影响很小。"""
    # 采用“先写临时文件，再替换正式文件”的原子写入方式。
    # 这样即使写入过程中程序中断，也不容易把原缓存文件写坏。
    tmp = path.with_suffix(path.suffix + ".tmp")
    tmp.write_text(json.dumps(cache, ensure_ascii=False, indent=2), encoding="utf-8")
    tmp.replace(path)


def results_to_school_table(results: Dict[str, SchoolResult], schools: List[str]) -> pd.DataFrame:
    """把当前已完成的 results 转成学校官网临时表，支持中途保存。"""
    # 把内存里的 SchoolResult 字典转成 DataFrame。
    # 排序时 found 放最前面，方便你打开 Excel 后优先检查成功结果。
    rows = [asdict(results[s]) for s in schools if s in results]
    out_df = pd.DataFrame(rows)
    if out_df.empty:
        return out_df
    status_order = {"found": 0, "low_confidence": 1, "not_found": 2, "blocked": 3, "timeout": 4, "error": 5}
    out_df["_status_order"] = out_df["status"].map(status_order).fillna(9)
    out_df = out_df.sort_values(["_status_order", "score", "school"], ascending=[True, False, True]).drop(columns=["_status_order"])
    return out_df


def save_school_table_snapshot(
    input_path: Path,
    output_path: Path,
    results: Dict[str, SchoolResult],
    schools: List[str],
    temp_sheet_name: str,
) -> None:
    """保存当前进度到 Excel。比 JSON 慢，所以只定期调用或中断时调用。"""
    # 这个函数用于阶段性保存 Excel。
    # JSON 每查完一个学校都会保存；Excel 写入较慢，所以按批次保存。
    table = results_to_school_table(results, schools)
    write_output_excel(input_path, output_path, table, temp_sheet_name, "学校")


async def run(args) -> pd.DataFrame:
    # run 是整个脚本的异步调度入口。
    # 它负责读取 Excel、准备学校列表、读取缓存、创建 aiohttp session、分发并发任务、保存结果。
    input_path = Path(args.input)
    cache_path = Path(args.cache)
    output_path = Path(args.output)

    df = pd.read_excel(input_path, sheet_name=args.sheet)
    if args.school_col not in df.columns:
        raise ValueError(f"找不到学校列: {args.school_col}。当前列名: {list(df.columns)}")
    if args.college_url_col and args.college_url_col not in df.columns:
        print(f"警告：找不到学院链接列 {args.college_url_col}，将只通过搜索发现学校官网。")
        args.college_url_col = None

    # 从学校列提取学校名，并去重。
    # 这是提速关键：原表可能有很多行，但同一个学校只需要查一次官网。
    schools = [normalize_school_name(x) for x in df[args.school_col].dropna().tolist()]
    schools = [s for s in dict.fromkeys(schools) if s]
    if args.limit:
        schools = schools[: args.limit]
    print(f"需要处理学校数: {len(schools)}")

    # 如果原表有“官网链接/学院链接”，先把这些链接转成学校官网候选。
    # 这一步不依赖搜索引擎，所以在搜索引擎被封时尤其重要。
    existing_map = collect_existing_college_url_candidates(df, args.school_col, args.college_url_col)
    cache = load_cache(cache_path)
    results: Dict[str, SchoolResult] = {}

    # aiohttp 的连接池和超时设置。
    connector = aiohttp.TCPConnector(limit=args.concurrency * 2)
    timeout = aiohttp.ClientTimeout(total=20)
    validate_sem = asyncio.Semaphore(args.concurrency)
    search_sem = asyncio.Semaphore(args.search_concurrency)

    async with aiohttp.ClientSession(headers=COMMON_HEADERS, connector=connector, timeout=timeout) as session:
        # pending 存放本次真正需要查询的学校。
        # 如果缓存中已有结果，并且没有指定 --overwrite，就直接复用缓存。
        pending = []
        for school in schools:
            if not args.overwrite and school in cache:
                item = SchoolResult(**cache[school])
                item.source = item.source or "cache"
                results[school] = item
            else:
                pending.append(school)
        print(f"缓存命中: {len(results)}；本次查询: {len(pending)}")

        finished_since_excel_save = 0
        results_lock = asyncio.Lock()

        async def worker(school: str):
            # 每个 worker 负责查询一个学校。
            # 查询完成后进入锁保护区，统一更新 results/cache，并立刻保存 JSON。
            nonlocal finished_since_excel_save
            res = await discover_one_school(
                session=session,
                school=school,
                existing_candidates=existing_map.get(school, []),
                validate_sem=validate_sem,
                search_sem=search_sem,
            )
            async with results_lock:
                results[school] = res
                cache[school] = asdict(res)

                # 关键改动：每完成一个学校，立刻写 JSON。
                # 即使强行 Ctrl+C，最多只丢失正在请求中的学校，不会丢已完成结果。
                save_cache(cache_path, cache)

                finished_since_excel_save += 1
                done = len(results)
                if done % args.progress_every == 0:
                    found = sum(1 for r in results.values() if r.status == "found")
                    low = sum(1 for r in results.values() if r.status == "low_confidence")
                    print(f"进度 {done}/{len(schools)} found={found} low_conf={low}")

                # Excel 写入比 JSON 慢，所以按批次保存。
                if args.temp_save_every > 0 and finished_since_excel_save >= args.temp_save_every:
                    save_school_table_snapshot(input_path, output_path, results, schools, args.temp_sheet)
                    finished_since_excel_save = 0
                    print(f"已保存阶段性 Excel: {output_path}")

        tasks = [asyncio.create_task(worker(s)) for s in pending]
        if tasks:
            try:
                await asyncio.gather(*tasks)
            except KeyboardInterrupt:
                print("\n收到 Ctrl+C，正在保存当前进度...")
                for task in tasks:
                    task.cancel()
                await asyncio.gather(*tasks, return_exceptions=True)
                save_cache(cache_path, cache)
                save_school_table_snapshot(input_path, output_path, results, schools, args.temp_sheet)
                print(f"已保存 JSON 缓存: {cache_path}")
                print(f"已保存 Excel 临时表: {output_path}")

    save_cache(cache_path, cache)
    return results_to_school_table(results, schools)


def merge_school_results_into_frame(frame: pd.DataFrame, school_table: pd.DataFrame, school_col: str) -> pd.DataFrame:
    """把学校官网查询结果回填到原 sheet，避免用户打开第一个 sheet 时看不到变化。"""
    # 输出 Excel 时，不只是新增一个“学校官网临时表”sheet，
    # 也会把查询结果合并回原始 sheet 的每一行，避免打开第一个 sheet 时看不到变化。
    if frame.empty or school_table.empty or school_col not in frame.columns:
        return frame

    result_map = {}
    for _, row in school_table.iterrows():
        key = normalize_school_name(row.get("school", ""))
        if not key:
            continue
        result_map[key] = {
            "学校官网_查询结果": row.get("school_url", ""),
            "学校官网_状态": row.get("status", ""),
            "学校官网_来源": row.get("source", ""),
            "学校官网_置信分": row.get("score", ""),
            "学校官网_页面标题": row.get("title", ""),
            "学校官网_备注": row.get("note", ""),
        }

    out = frame.copy()
    keys = out[school_col].map(normalize_school_name)
    for col in ["学校官网_查询结果", "学校官网_状态", "学校官网_来源", "学校官网_置信分", "学校官网_页面标题", "学校官网_备注"]:
        out[col] = keys.map(lambda k: result_map.get(k, {}).get(col, ""))
    return out


def write_output_excel(input_path: Path, output_path: Path, school_table: pd.DataFrame, temp_sheet_name: str, school_col: str = "school") -> None:
    """复制原 workbook 的所有 sheet，再新增/覆盖学校官网临时表。"""
    # 输出文件包含两类信息：
    # 1) 原始 sheet：保留原数据，并新增学校官网查询结果列；
    # 2) 临时表 sheet：按学校去重后的查询结果，适合人工筛选和后续第二阶段读取。
    all_sheets = pd.read_excel(input_path, sheet_name=None)
    with pd.ExcelWriter(output_path, engine="openpyxl") as writer:
        for name, frame in all_sheets.items():
            # 避免旧临时表重复
            if name == temp_sheet_name:
                continue
            merged_frame = merge_school_results_into_frame(frame, school_table, school_col)
            merged_frame.to_excel(writer, sheet_name=name[:31], index=False)
        school_table.to_excel(writer, sheet_name=temp_sheet_name[:31], index=False)

        # 简单设置列宽和冻结首行
        wb = writer.book
        ws = wb[temp_sheet_name[:31]]
        ws.freeze_panes = "A2"
        widths = {
            "A": 24, "B": 42, "C": 16, "D": 28, "E": 10,
            "F": 40, "G": 42, "H": 20, "I": 45, "J": 80,
        }
        for col, width in widths.items():
            ws.column_dimensions[col].width = width
        for cell in ws[1]:
            cell.font = cell.font.copy(bold=True)


def parse_args():
    # 命令行参数集中在这里定义。
    # 常用参数：--school-col 指定学校列；--college-url-col 指定已有链接列；--overwrite 忽略旧缓存重查。
    p = argparse.ArgumentParser(description="Stage 1: 发现学校官网，写入临时表")
    p.add_argument("input", help="输入 Excel 文件路径")
    p.add_argument("-o", "--output", default="schools.xlsx", help="输出 Excel 文件路径")
    p.add_argument("--sheet", default=0, help="读取的原始 sheet 名或序号，默认第一个 sheet")
    p.add_argument("--school-col", default="school", help="学校名列名，默认 school")
    p.add_argument("--college-url-col", default="学院链接", help="已有学院链接列名，默认 学院链接")
    p.add_argument("--temp-sheet", default="学校官网临时表", help="临时表 sheet 名")
    p.add_argument("--cache", default="school_url_cache_v2.json", help="学校官网缓存 JSON")
    p.add_argument("--concurrency", type=int, default=20, help="HTML 验证并发数，默认 20")
    p.add_argument("--search-concurrency", type=int, default=2, help="搜索并发数，默认 2，建议不要太高")
    p.add_argument("--progress-every", type=int, default=20, help="每处理多少个学校打印/保存一次进度")
    p.add_argument("--temp-save-every", type=int, default=20, help="每完成多少个新学校保存一次 Excel 临时表；设为 0 则只保存 JSON 和最终 Excel")
    p.add_argument("--limit", type=int, default=0, help="只处理前 N 个学校，测试用")
    p.add_argument("--overwrite", action="store_true", help="忽略缓存，强制重查")
    return p.parse_args()


def main():
    args = parse_args()
    # argparse 的 sheet 参数默认是字符串，这里把纯数字转成 int
    if isinstance(args.sheet, str) and args.sheet.isdigit():
        args.sheet = int(args.sheet)
    input_path = Path(args.input)
    output_path = Path(args.output)
    t0 = time.time()
    try:
        school_table = asyncio.run(run(args))
    except KeyboardInterrupt:
        print("\n已中断。已完成学校会保存在 JSON 缓存中；如果已触发阶段性保存，也会保存在输出 Excel 中。")
        return
    write_output_excel(input_path, output_path, school_table, args.temp_sheet, args.school_col)
    found = (school_table["status"] == "found").sum() if not school_table.empty else 0
    low = (school_table["status"] == "low_confidence").sum() if not school_table.empty else 0
    print(f"完成：{output_path}")
    print(f"学校数={len(school_table)} found={found} low_confidence={low} 用时={time.time()-t0:.1f}s")


if __name__ == "__main__":
    main()

    # main 负责解析参数、启动异步 run、最终写入 Excel，并打印统计信息。