from __future__ import annotations

import sys
import os

# 兼容旧版 Tk 检测（Mac 上避免系统版本误判）
os.environ['SYSTEM_VERSION_COMPAT'] = '1'


def _find_playwright_dir():
    candidates = []
    # 打包成 .app 后，优先找 .app 同级目录的 ms-playwright
    if getattr(sys, 'frozen', False):
        exe_dir = os.path.dirname(os.path.abspath(sys.executable))
        candidates.extend([
            os.path.abspath(os.path.join(exe_dir, '..', '..', '..', 'ms-playwright')),
            os.path.join(exe_dir, 'ms-playwright'),
            os.path.join(getattr(sys, '_MEIPASS', exe_dir), 'ms-playwright'),
        ])
    # 本地/一键环境
    candidates.extend([
        os.path.join(os.path.expanduser("~"), "gov_crawler_env", "ms-playwright"),
        os.path.join(os.path.dirname(os.path.abspath(__file__)), "ms-playwright"),
        os.path.join(os.getcwd(), "ms-playwright"),
    ])
    for p in candidates:
        if os.path.isdir(p):
            return p
    return None


if 'PLAYWRIGHT_BROWSERS_PATH' not in os.environ:
    _pw = _find_playwright_dir()
    if _pw:
        os.environ['PLAYWRIGHT_BROWSERS_PATH'] = _pw

import asyncio
import time
import re
import threading
import logging
from collections import defaultdict
from urllib.parse import urljoin, urlparse

import httpx
import pandas as pd
import tkinter as tk
from tkinter import messagebox, ttk
from selectolax.lexbor import LexborHTMLParser as HTMLParser
from openpyxl.styles import Font, PatternFill

# 输出目录：桌面 / 政务爬虫结果
OUT_DIR = os.path.join(os.path.expanduser("~"), "Desktop", "政务爬虫结果")
os.makedirs(OUT_DIR, exist_ok=True)

logging.basicConfig(
    level=logging.INFO,
    format="%(asctime)s [%(levelname)s] %(message)s",
    handlers=[
        logging.FileHandler(os.path.join(OUT_DIR, "crawl.log"), encoding="utf-8"),
        logging.StreamHandler(),
    ],
)
log = logging.getLogger("crawler")

# ================= A组：中央 + 地方常规（已剔除死链） =================
A_URLS = [
    "https://www.gov.cn/", "http://www.gov.cn/zhengce/index.htm", "http://www.wenming.cn/qwfb/",
    "https://www.mct.gov.cn/", "http://www.nrta.gov.cn/", "https://www.nppa.gov.cn/xxfb/tzgs/",
    "https://www.cflac.org.cn/zgwl/wlgg/", "https://www.ndrc.gov.cn/xwdt/tzgg/",
    "https://www.miit.gov.cn/search/wjfb.html?websiteid=110000000000000&pg=&p=&tpl=14&category=51&q=",
    "https://www.mca.gov.cn/n152/n165/index.html", "http://f.mnr.gov.cn/", "https://www.court.gov.cn/",
    "https://www.spp.gov.cn/", "http://www.moa.gov.cn/", "https://www.moe.gov.cn/jyb_xwfb/",
    "http://www.shanxi.gov.cn/zfxxgk/zfxxgkzl/fdzdgknr/lzyj/", "http://wlt.shanxi.gov.cn/zwgk/zcjd/",
    "http://gdj.shanxi.gov.cn/",
    "http://wwj.shanxi.gov.cn/zwgk/zfxxgk/zdgkjbml/ztfl/xzsp/202209/t20220906_7074762.shtml",
    "http://www.ln.gov.cn/zwgkx/zfwj/", "https://whly.ln.gov.cn/whly/zwgk/tzgg/index.shtml", "https://gdj.ln.gov.cn/",
    "http://xxgk.jl.gov.cn/szf/gkml/", "http://whhlyt.jl.gov.cn/zwgk/", "http://gdj.jl.gov.cn/",
    "https://www.hlj.gov.cn/hlj/c108368/zwgk.shtml", "https://wlt.hlj.gov.cn/wlt/zwgk/zwgk.shtml",
    "https://www.jiangsu.gov.cn/col/col84242/index.html",
    "http://jsgd.jiangsu.gov.cn/", "https://www.zj.gov.cn/col/col1229019364/index.html?number=C0201",
    "http://ct.zj.gov.cn/col/col1229678744/index.html", "http://wwj.zj.gov.cn/",
    "https://www.ah.gov.cn/public/column/1681?type=4&catId=6708431&action=list",
    "https://ct.ah.gov.cn/public/column/6595841?type=4&action=list&nav=3&catId=6717053",
    "http://www.fujian.gov.cn/zwgk/zxwj/", "https://wlt.fujian.gov.cn/zwgk/tzgg/",
    "http://gdj.fujian.gov.cn/gkai/", "http://wwj.wlt.fujian.gov.cn/",
    "http://www.jiangxi.gov.cn/col/col404/index.html", "http://dct.jiangxi.gov.cn/col/col14746/index.html",
    "http://gdj.jiangxi.gov.cn/", "http://www.shandong.gov.cn/col/col316573/index.html",
    "http://whhly.shandong.gov.cn/col/col100579/index.html?number=SD1002",
    "http://www.sdxc.gov.cn/", "http://gd.shandong.gov.cn/", "https://www.henan.gov.cn/zwgk/fgwj/szfl/",
    "https://hct.henan.gov.cn/zwgk/zcfg/", "https://gd.henan.gov.cn/",
    "https://www.hubei.gov.cn/site/hubei/search.html#/file?type=%E6%96%87%E4%BB%B6&name=%E6%B9%96%E5%8C%97%E7%9C%81%E4%BA%BA%E6%B0%91%E6%94%BF%E5%BA%9C&siteId=50&sitename=%E6%B9%96%E5%8C%97%E7%9C%81%E4%BA%BA%E6%B0%91%E6%94%BF%E5%BA%9C&sitetype=%E7%9C%81%E6%94%BF%E5%BA%9C&searchWord=&CateGory=-1&cxfw=0",
    "http://wlt.hubei.gov.cn/zfxxgk/zc/zcjd/", "http://gdj.hubei.gov.cn/",
    "http://www.gd.gov.cn/zwgk/wjk/index.html", "https://whly.gd.gov.cn/open_newzwgk/index.html",
    "https://gbdsj.gd.gov.cn/", "https://www.gz.gov.cn/zwgk/fggw/szfwj/",
    "http://wglj.gz.gov.cn/xxgk/gzdt/tzgsgg/index.html", "http://www.sz.gov.cn/cn/xxgk/zfxxgj/tzgg/index.html",
    "http://wtl.sz.gov.cn/xxgk/qt/tzgg/index.html", "https://www.hainan.gov.cn/hainan/zfwj/list4.shtml",
    "http://lwt.hainan.gov.cn/xxgk_55333/0500/", "http://www.bluehn.com/",
    "https://www.sc.gov.cn/10462/wza2012/zwxx/zwxx.shtml", "http://wlt.sc.gov.cn/scwlt/cwlwj/zwggxx.shtml",
    "http://gdj.sc.gov.cn/", "http://wwj.sc.gov.cn/", "http://www.gsrdw.gov.cn/", "http://gdj.gansu.gov.cn/",
    "https://www.guizhou.gov.cn/zwgk/", "https://whhly.guizhou.gov.cn/zwgk/", "http://gbdsj.guizhou.gov.cn/",
    "https://www.yn.gov.cn/zwgk/", "http://dct.yn.gov.cn/zfxxgk/?id=330055897825", "http://ynsgbdsj.yn.gov.cn/",
    "http://www.shaanxi.gov.cn/zfxxgk/", "http://whhlyt.shaanxi.gov.cn/zwgk/gfxwj/index.html",
    "http://gdj.shaanxi.gov.cn/", "http://wwj.shaanxi.gov.cn/", "http://www.gansu.gov.cn/gsszf/c100034/zfxxgk.shtml",
    "https://wlt.gansu.gov.cn/wlt/c108570/xxgk_col.shtml",
    "http://wwj.gansu.gov.cn/wwj/c105442/news_list1.shtml?fLEvYk0FzGXg=1691467005659",
    "http://www.qinghai.gov.cn/xxgk/1/", "http://whlyt.qinghai.gov.cn/zwgk/gknr/fgwj", "http://gdj.qinghai.gov.cn/",
    "https://www.xzxw.com/zw/zcfg/", "http://www.gxzf.gov.cn/wjk/#/search",
    "http://wlt.gxzf.gov.cn/zfxxgk/fdzdgknr/ghjh/", "http://gbdsj.gxzf.gov.cn/",
    "https://www.nmg.gov.cn/zwgk/zfxxgk/zfxxgkml/?gk=3&cid=3696",
    "https://wlt.nmg.gov.cn/zfxxgk/zfxxglzl/fdzdgknr/?gk=3&cid=17462", "http://gbdsj.nmg.gov.cn/",
    "https://whhlyt.nx.gov.cn/zwgk/zc/zxgfxwj/", "http://gdj.nx.gov.cn/",
    "http://www.xinjiang.gov.cn/xinjiang/zfl/zfxxgk_zhengce_list.shtml?cnName=%E6%94%BF%E5%BA%9C%E4%BB%A4",
    "http://wlt.xinjiang.gov.cn/wlt/zcwj/list_gkml.shtml", "https://gdj.xinjiang.gov.cn/xjgdj/zwdt/list_tj.shtml"
]

# ================= B组：特殊/反爬强 =================
B_URLS = [
    "http://www.ncha.gov.cn/col/col2237/index.html?id=0",
    "https://www.nmpa.gov.cn/xxgk/ggtg/index.html",
    "https://www.mps.gov.cn/n6557558/index.html",
    "http://www.cac.gov.cn/zcfg/zcwj/A090906index_1.htm",
    "http://wlt.jiangsu.gov.cn/col/col48955/index.html?number=02",
    "https://whly.hebei.gov.cn/"
]

# ================= C组：北京/上海/天津/重庆及区级 =================
C_URLS = [
    "http://www.beijing.gov.cn/zhengce/zhengcefagui/", "http://whlyj.beijing.gov.cn/",
    "http://www.cac.gov.cn/gzzc/df0/df1/A09040201index_1.htm", "http://jxj.beijing.gov.cn/",
    "http://wwj.beijing.gov.cn/bjww/362690/362731/flfg33/index.html", "http://zscqj.beijing.gov.cn/",
    "http://www.bjxwcbj.gov.cn/zwxx/tzgg/bq/", "http://gdj.beijing.gov.cn/", "http://whsczfzd.beijing.gov.cn/",
    "http://rsj.beijing.gov.cn/xxgk/", "http://www.bjchy.gov.cn/affair/file/qzffile/",
    "http://www.bjchy.gov.cn/dynamic/newspe/chyqlqd/lvyw/", "https://www.bjdch.gov.cn/zwgk/zfwj/",
    "http://www.bjhr.gov.cn/zwgk/zfwj/", "http://www.bjshy.gov.cn/web/zwgk/zcwj/index.html",
    "http://www.bjyq.gov.cn/yanqing/zwgk/gfxwj/index.shtml", "https://zyk.bjhd.gov.cn/zwdt/zcml/",
    "http://www.bjtzh.gov.cn/bjtz/home/tzgg/index.shtml", "https://www.tj.gov.cn/zwgk/szfwj/",
    "https://whly.tj.gov.cn/ZWGKYXXGK1640/zcwj09271/", "https://www.shanghai.gov.cn/nw12344/index.html",
    "http://whlyj.sh.gov.cn/jqxxgk/index.html", "https://www.smg.cn/review/news_list_1/index_1.html",
    "http://www.cq.gov.cn/zwgk/zfxxgkml/szfwj/", "http://whlyw.cq.gov.cn/zwgk_221/", "https://www.cbg.cn/"
]

TASKS_CFG = (
    [(u, "list", "A") for u in A_URLS]
    + [(u, "detail", "B") for u in B_URLS]
    + [(u, "list", "C") for u in C_URLS]
)
total_urls = len(TASKS_CFG)

SITE_NAMES = {
    "lfw.pingtan.gov.cn": "平潭综合实验区文旅发展局",
    "www.sach.gov.cn": "国家文物局（旧域名）",
    "www.sapprft.gov.cn": "国家新闻出版广电总局（旧域名）",
    "beian.miit.gov.cn": "工信部备案系统",
    "www.mps.gov.cn": "公安部",
    "wlt.jiangsu.gov.cn": "江苏省文化和旅游厅",
    "www.smg.cn": "上海广播电视台",
    "www.nmpa.gov.cn": "国家药品监督管理局",
    "www.cac.gov.cn": "中央网信办",
    "www.ncha.gov.cn": "国家文物局",
    "gdj.zj.gov.cn": "浙江省广电局",
    "gdj.ah.gov.cn": "安徽省广电局",
    "www.qhbtv.com": "青海广播电视台（旧域名）",
    "satcm.gov.cn": "国家中医药管理局（旧域名）",
    "mofcom.gov.cn": "商务部（旧域名）",
    "www.dpm.gov.cn": "故宫博物院（旧域名）",
    "info.hebei.gov.cn": "河北省政府（旧域名）"
}


def get_site_name(url):
    domain = urlparse(url).netloc
    if domain in SITE_NAMES:
        return SITE_NAMES[domain]
    parts = domain.split('.')
    if len(parts) >= 2:
        return parts[-2].upper() + " 网站"
    return domain


# ================= 关键词与日期解析 =================
def parse_keywords(text):
    if not text:
        return []
    return [re.sub(r"\s+", "", k).lower() for k in re.split(r"[,，]", text) if k.strip()]


def match_any_keyword(title, kws):
    if not kws:
        return True
    t = re.sub(r"\s+", "", title or "").lower()
    return any(k in t for k in kws)


_DATE_RE = re.compile(r'(\d{4})\s*[-/年.]\s*(\d{1,2})\s*[-/月.]\s*(\d{1,2})')
_MD_RE = re.compile(r'(?<!\d)(\d{1,2})\s*[-/月.]\s*(\d{1,2})(?!\d)')


def parse_any_date(text, default_year=None):
    if not text:
        return None
    m = _DATE_RE.search(text)
    if m:
        y, mo, d = int(m.group(1)), int(m.group(2)), int(m.group(3))
        if 2000 <= y <= 2035 and 1 <= mo <= 12 and 1 <= d <= 31:
            return f"{y}-{mo:02d}-{d:02d}"
    if default_year:
        m2 = _MD_RE.search(text)
        if m2:
            mo, d = int(m2.group(1)), int(m2.group(2))
            if 1 <= mo <= 12 and 1 <= d <= 31:
                return f"{default_year}-{mo:02d}-{d:02d}"
    return None


# ================= 抓取 =================
UA_LIST = [
    "Mozilla/5.0 (Windows NT 10.0; Win64; x64) AppleWebKit/537.36 (KHTML, like Gecko) Chrome/120.0 Safari/537.36",
    "Mozilla/5.0 (Macintosh; Intel Mac OS X 10_15_7) AppleWebKit/605.1.15 (KHTML, like Gecko) Version/17.0 Safari/605.1.15",
    "Mozilla/5.0 (Windows NT 10.0; Win64; x64; rv:121.0) Gecko/20100101 Firefox/121.0",
]

domain_sems = defaultdict(lambda: asyncio.Semaphore(2))
failures = []


async def fetch(client, url, timeout=12, retries=1, force_js=False):
    if force_js:
        return await fetch_js(url)

    domain = urlparse(url).netloc
    async with domain_sems[domain]:
        for attempt in range(retries + 1):
            try:
                r = await client.get(url, timeout=timeout, follow_redirects=True)
                if r.status_code >= 400:
                    raise httpx.HTTPStatusError(f"{r.status_code}", request=r.request, response=r)
                if r.encoding in (None, "ISO-8859-1"):
                    r.encoding = r.charset_encoding or "utf-8"
                return r.text
            except Exception as e:
                if attempt == retries:
                    if url.startswith("javascript:") or "hhttp" in url or "weibo.com" in url:
                        return None
                    log.warning("Httpx 失败 %s -> %r，自动切换浏览器兜底...", url, e)
                    return await fetch_js(url)
                await asyncio.sleep(1)
    return None


async def fetch_js(url, wait_sel=None, timeout=20000):
    from playwright.async_api import async_playwright
    log.info("启动浏览器渲染: %s", url)
    try:
        async with async_playwright() as p:
            browser = await p.chromium.launch(
                headless=True,
                args=["--no-sandbox", "--disable-blink-features=AutomationControlled"],
            )
            ctx = await browser.new_context(
                user_agent=UA_LIST[0],
                viewport={"width": 1920, "height": 1080},
                locale="zh-CN",
            )

            async def route_handler(route):
                if route.request.resource_type in ("image", "media", "font"):
                    await route.abort()
                else:
                    await route.continue_()

            await ctx.route("**/*", route_handler)
            page = await ctx.new_page()
            await page.goto(url, wait_until="domcontentloaded", timeout=timeout)
            if wait_sel:
                try:
                    await page.wait_for_selector(wait_sel, timeout=5000)
                except Exception:
                    pass
            for _ in range(3):
                await page.mouse.wheel(0, 1000)
                await asyncio.sleep(0.5)
            html = await page.content()
            await browser.close()
            return html
    except Exception as e:
        failures.append((url, f"js_failed: {e!r}"))
        log.error("浏览器渲染彻底失败 %s -> %r", url, e)
        return None


def extract_links(html_text, base_url):
    tree = HTMLParser(html_text)
    out = []
    main_domain = urlparse(base_url).netloc
    for a in tree.css("a"):
        href = a.attributes.get("href")
        if not href or href.startswith(("javascript:", "#", "mailto:")):
            continue
        title = re.sub(r"\s+", "", a.text(strip=True) or "")
        if len(title) < 4:
            continue
        full = urljoin(base_url, href)
        target_domain = urlparse(full).netloc
        if target_domain != main_domain and not target_domain.endswith(".gov.cn"):
            continue
        date_str = None
        node = a.parent
        for _ in range(2):
            if node is None:
                break
            date_str = parse_any_date(node.text(strip=True))
            if date_str:
                break
            node = node.parent
        if not date_str:
            date_str = parse_any_date(title)
        out.append((title, full, date_str))
    return out


def parse_detail(html_text):
    tree = HTMLParser(html_text)
    title = ""
    og = tree.css_first('meta[property="og:title"]')
    if og:
        title = og.attributes.get("content", "")
    if not title:
        t = tree.css_first("title")
        title = t.text(strip=True) if t else ""
        title = re.split(r"[-_|]", title)[0].strip()
    date_str = None
    for sel in ['meta[name="publishdate"]', 'meta[name="pubdate"]',
                'meta[property="article:published_time"]', 'meta[property="og:release_date"]']:
        m = tree.css_first(sel)
        if m:
            date_str = parse_any_date(m.attributes.get("content", ""))
            if date_str:
                break
    if not date_str:
        body = tree.body.text(strip=True) if tree.body else ""
        date_str = parse_any_date(body[:500])
    return title, date_str


async def process_url(client, target_url, mode, keyword_list, start_date, end_date, default_year):
    is_js = (mode == "js")
    html_text = await fetch(client, target_url, timeout=12, force_js=is_js)
    if not html_text:
        return []
    links = extract_links(html_text, target_url)
    results = []
    to_detail = []
    for title, href, date_str in links:
        if keyword_list and not match_any_keyword(title, keyword_list):
            continue
        if date_str:
            results.append((title, href, date_str))
        else:
            to_detail.append((title, href))
    if mode == "detail" or to_detail:
        sem = asyncio.Semaphore(4)

        async def one(item):
            title, href = item
            async with sem:
                h = await fetch(client, href, timeout=10, force_js=is_js)
                if not h:
                    return None
                t2, d2 = parse_detail(h)
                final_title = t2 if t2 and len(t2) > len(title) else title
                return (final_title, href, d2)

        detail_results = await asyncio.gather(*[one(i) for i in to_detail])
        results.extend([r for r in detail_results if r])
    final = []
    for title, href, date_str in results:
        if start_date or end_date:
            if not date_str:
                continue
            if start_date and date_str < start_date:
                continue
            if end_date and date_str > end_date:
                continue
        else:
            date_str = date_str or "未知时间"
        clean = re.sub(r"^\s*\d{4}[-/年.]\d{1,2}[-/月.]\d{1,2}[日]?\s*", "", title).strip()
        final.append({"title": clean, "time": date_str, "href": href, "source_url": target_url})
    return final


async def crawl(raw_keywords, start_date, end_date, progress_cb):
    failures.clear()
    keyword_list = parse_keywords(raw_keywords)
    default_year = int(start_date[:4]) if start_date and len(start_date) >= 4 else time.localtime().tm_year
    headers = {"User-Agent": UA_LIST[0], "Accept-Language": "zh-CN,zh;q=0.9"}
    limits = httpx.Limits(max_connections=20, max_keepalive_connections=10)
    all_results = []
    done = 0
    async with httpx.AsyncClient(headers=headers, limits=limits, verify=False) as client:
        sem = asyncio.Semaphore(8)

        async def worker(url, mode, group):
            nonlocal done
            async with sem:
                res = await process_url(client, url, mode, keyword_list, start_date, end_date, default_year)
                done += 1
                progress_cb(done, total_urls, url, len(res))
                return res

        tasks = [worker(u, m, g) for u, m, g in TASKS_CFG]
        for r in await asyncio.gather(*tasks):
            all_results.extend(r)
    seen, unique = set(), []
    for r in all_results:
        if r["href"] not in seen:
            seen.add(r["href"])
            unique.append(r)
    return unique


# ================= Excel 输出与两轮筛选 =================
def run_crawl_thread(keyword, keep_raw, exclude_raw, start_date, end_date):
    try:
        results = asyncio.run(crawl(keyword, start_date, end_date, update_progress))

        keep_kws = parse_keywords(keep_raw)
        exclude_kws = parse_keywords(exclude_raw)

        if keep_kws:
            first_filtered = [r for r in results if match_any_keyword(r["title"], keep_kws)]
        else:
            first_filtered = list(results)

        if exclude_kws:
            final_filtered = [r for r in first_filtered if not match_any_keyword(r["title"], exclude_kws)]
        else:
            final_filtered = list(first_filtered)

        failed_rows = []
        seen_fail = set()
        for f_url, error_msg in failures:
            if f_url in seen_fail:
                continue
            seen_fail.add(f_url)
            failed_rows.append({
                "title": f"【抓取彻底失败】{get_site_name(f_url)}",
                "time": "未知",
                "href": f_url,
                "source_url": str(error_msg)[:300]
            })

        if results or failed_rows:
            excel_rows = []

            def make_row(item):
                return {
                    "标题": item.get("title", ""),
                    "时间": item.get("time", ""),
                    "文章链接": item.get("href", ""),
                    "来源网址(或失败原因)": item.get("source_url", ""),
                }

            def add_blank_rows(n=3):
                for _ in range(n):
                    excel_rows.append({
                        "标题": "",
                        "时间": "",
                        "文章链接": "",
                        "来源网址(或失败原因)": "",
                    })

            def add_section(title, items):
                excel_rows.append({
                    "标题": title,
                    "时间": "",
                    "文章链接": "",
                    "来源网址(或失败原因)": "",
                })
                for it in items:
                    excel_rows.append(make_row(it))

            add_section(f"【最终筛选结果（排除后）】共 {len(final_filtered)} 条", final_filtered)
            add_blank_rows(3)
            add_section(f"【第一次筛选结果（保留后、排除前）】共 {len(first_filtered)} 条", first_filtered)
            if failed_rows:
                add_blank_rows(3)
                add_section(f"【抓取彻底失败的主站】共 {len(failed_rows)} 个", failed_rows)

            file_name = os.path.join(
                OUT_DIR,
                f"结果数据_{time.strftime('%Y%m%d_%H%M%S')}.xlsx"
            )
            df = pd.DataFrame(excel_rows, columns=["标题", "时间", "文章链接", "来源网址(或失败原因)"])

            with pd.ExcelWriter(file_name, engine="openpyxl") as writer:
                df.to_excel(writer, index=False, sheet_name="Sheet1")
                ws = writer.sheets["Sheet1"]
                ws.column_dimensions["A"].width = 80
                ws.column_dimensions["B"].width = 15
                ws.column_dimensions["C"].width = 60
                ws.column_dimensions["D"].width = 45

                blue = Font(color="0000FF", underline="single")
                red_bold = Font(color="FF0000", bold=True)
                section_font = Font(bold=True)
                yellow_fill = PatternFill(start_color="FFFF00", end_color="FFFF00", fill_type="solid")
                section_fill = PatternFill(start_color="D9E1F2", end_color="D9E1F2", fill_type="solid")

                for row in range(2, len(df) + 2):
                    title_cell = ws.cell(row=row, column=1)
                    link_cell = ws.cell(row=row, column=3)
                    title_val = str(title_cell.value or "")

                    if title_val.startswith("【") and "】共 " in title_val:
                        for col in range(1, 5):
                            c = ws.cell(row=row, column=col)
                            c.font = section_font
                            c.fill = section_fill

                    if "【抓取彻底失败】" in title_val:
                        title_cell.font = red_bold
                        for col in range(1, 5):
                            ws.cell(row=row, column=col).fill = yellow_fill

                    if link_cell.value and str(link_cell.value).startswith("http"):
                        link_cell.hyperlink = link_cell.value
                        link_cell.font = blue

            msg = (
                f"完成！爬取共 {len(results)} 条。\n"
                f"第一次筛选（保留）后：{len(first_filtered)} 条。\n"
                f"第二次筛选（排除）后最终：{len(final_filtered)} 条。\n"
                f"彻底失败主站：{len(seen_fail)} 个。\n"
                f"文件已保存到桌面「政务爬虫结果」文件夹：\n{file_name}"
            )
            root.after(0, lambda: messagebox.showinfo("成功", msg))
        else:
            root.after(0, lambda: messagebox.showinfo("完成", "无符合数据。"))
    except Exception as e:
        log.exception("crawl crashed")
        err = str(e)
        root.after(0, lambda: messagebox.showerror("错误", err))
    finally:
        root.after(0, lambda: btn_start.config(text="开始抓取", state=tk.NORMAL))


def update_progress(done, total, url, hits):
    progress_var.set(done)
    host = urlparse(url).netloc
    status_label.config(text=f"进度 {done}/{total} | {host} (+{hits})")


def start_crawl():
    keyword = entry_keyword.get().strip()
    keep_raw = entry_keep.get().strip()
    exclude_raw = entry_exclude.get().strip()
    start_date = entry_start.get().strip()
    end_date = entry_end.get().strip()

    if not keyword and not keep_raw and not exclude_raw:
        messagebox.showwarning("提示", "请至少输入爬取关键词或筛选关键词！")
        return

    btn_start.config(text="抓取中...", state=tk.DISABLED)
    status_label.config(text="启动中...", fg="blue")

    t = threading.Thread(
        target=run_crawl_thread,
        args=(keyword, keep_raw, exclude_raw, start_date, end_date)
    )
    t.daemon = True
    t.start()


# ================= GUI =================
root = tk.Tk()
root.title("政务爬虫（Mac双轮筛选版）")
root.geometry("560x560")

tk.Label(root, text="爬取关键词（逗号分隔，可留空）：", font=("Arial", 10, "bold")).pack(pady=(12, 3))
entry_keyword = tk.Entry(root, width=45, font=("Arial", 12))
entry_keyword.pack()

tk.Label(root, text="第一次筛选：保留标题含这些词（逗号分隔，留空=不筛选）：", font=("Arial", 10, "bold")).pack(pady=(10, 3))
entry_keep = tk.Entry(root, width=45, font=("Arial", 12))
entry_keep.pack()

tk.Label(root, text="第二次筛选：排除标题含这些词（逗号分隔，留空=不排除）：", font=("Arial", 10, "bold")).pack(pady=(10, 3))
entry_exclude = tk.Entry(root, width=45, font=("Arial", 12))
entry_exclude.pack()

tk.Label(root, text="起始时间（如 2026-11-01，留空不限）：", font=("Arial", 10, "bold")).pack(pady=(10, 3))
entry_start = tk.Entry(root, width=45, font=("Arial", 12))
entry_start.pack()

tk.Label(root, text="结束时间（如 2026-12-08，留空不限）：", font=("Arial", 10, "bold")).pack(pady=(10, 3))
entry_end = tk.Entry(root, width=45, font=("Arial", 12))
entry_end.pack()

btn_start = tk.Button(root, text="开始抓取", command=start_crawl, font=("Arial", 12, "bold"))
btn_start.pack(pady=15)

progress_var = tk.DoubleVar()
progress_bar = ttk.Progressbar(root, variable=progress_var, maximum=total_urls, length=440)
progress_bar.pack(pady=5)

status_label = tk.Label(root, text="等待开始...", fg="gray")
status_label.pack()

root.mainloop()