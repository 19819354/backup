#!/usr/bin/env python3
# -*- coding: utf-8 -*-
"""
读取 统计表.xlsx 第216-220行B/C列学者信息，
搜索出生年月，写入输出文件。

策略:
  1. 百度百科 → 直接打开 baike.baidu.com/item/姓名 百科信息框


输出: 统计表_已填写.xlsx + 统计表_结果.csv
"""

import re
import csv
import time
import random
import logging
from urllib.parse import quote, urlparse, unquote

import openpyxl
import requests
from bs4 import BeautifulSoup

logging.basicConfig(
    level=logging.INFO,
    format="%(asctime)s [%(levelname)s] %(message)s",
    handlers=[
        logging.FileHandler("fetch_birthdates.log", encoding="utf-8"),
        logging.StreamHandler(),
    ],
)
log = logging.getLogger(__name__)

# ── 配置 ──────────────────────────────────────────────
EXCEL_PATH  = r"d:\code\统计表.xlsx"
OUTPUT_PATH = r"d:\code\统计表_已填写.xlsx"
CSV_PATH     = r"d:\code\统计表_结果.csv"
SHEET_NAME   = None
START_ROW    = 216
END_ROW      = 220
COL_NAME     = 2    # B — 姓名
COL_SCHOOL   = 3    # C — 单位
COL_BIRTH    = 4    # D — 出生年月

MIN_YEAR = 1940
MAX_YEAR = 2005

HEADERS = {
    "User-Agent": (
        "Mozilla/5.0 (Windows NT 10.0; Win64; x64) "
        "AppleWebKit/537.36 (KHTML, like Gecko) "
        "Chrome/125.0.0.0 Safari/537.36"
    ),
    "Accept-Language": "zh-CN,zh;q=0.9,en;q=0.8",
}
DELAY = (1.5, 3.0)

# ── 工具 ──────────────────────────────────────────────

def v_year(y):
    return MIN_YEAR <= y <= MAX_YEAR

def safe_get(url, timeout=20):
    """用 requests 打开 URL，返回页面 HTML"""
    try:
        resp = requests.get(url, headers=HEADERS, timeout=timeout)
        resp.encoding = "utf-8"
        time.sleep(random.uniform(0.8, 1.5))
        return resp.text
    except Exception:
        return None


# ── 出生年月提取 ──────────────────────────────────────

def extract_birth(text):
    """从页面文本提取出生年月，返回 'YYYY年MM月' / 'YYYY年' 或 None"""
    if not text:
        return None

    soup = BeautifulSoup(text, "html.parser")
    for t in soup(["script", "style", "meta", "noscript"]):
        t.decompose()
    clean = soup.get_text(separator="\n")
    lines = [l.strip() for l in clean.splitlines() if l.strip()]

    # 1) 百度百科信息框（优先）
    baike = _baike_info(text)
    if baike:
        return baike

    # 2) 含出生上下文的年月
    for pat in [
        r"出生[年月日时地]*[\s:：]+(\d{4})[年/\.-](\d{1,2})[月]?",   # 出生年月：1972年09月
        r"(?:出生于|出生[于在]|生于)[\s:：]*(\d{4})[年/\.-](\d{1,2})[月]?",  # 出生于1972年
        r"出生[年月日时地]*[\s:：]+(\d{4})\s*[年]",                     # 出生：1972年
        r"(?:出生于|出生[于在]|生于)[\s:：]*(\d{4})\s*[年]",            # 生于1972年
        r"(\d{4})\s*年\s*(?:出生|生|出[\s]*生)",                       # 1972年出生 / 1972年生
        r"(\d{4})\s*年?\s*[－—–-]\s*(?:至今|现在)",                     # 1972年—至今
        r"[（(](\d{4})\s*[－—–-]\s*(?:至今|现在)?\s*[）)]",             # （1972－）
    ]:
        for m in re.finditer(pat, "\n".join(lines)):
            y = int(m.group(1))
            if not v_year(y):
                continue
            if m.lastindex >= 2:
                mo = m.group(2).zfill(2)
                return f"{y}年{mo}月"
            return f"{y}年"

    # 3) 全文宽松扫
    full = re.sub(r"\s+", " ", clean)
    for pat in [
        r"出生[年月日时地]*[\s:：]+(\d{4})[年/\.-](\d{1,2})[月]?",
        r"(?:出生于|出生[于在]|生于)[\s:：]*(\d{4})[年/\.-](\d{1,2})[月]?",
        r"(\d{4})\s*年\s*(?:出生|生)",
        r"[（(](\d{4})\s*[－—–-]",
    ]:
        for m in re.finditer(pat, full):
            y = int(m.group(1))
            if not v_year(y):
                continue
            if m.lastindex >= 2:
                return f"{y}年{m.group(2).zfill(2)}月"
            return f"{y}年"

    return None


def _baike_info(text):
    """百度百科信息框专用"""
    soup = BeautifulSoup(text, "html.parser")

    # 方式1: basicInfo-item
    for dl in soup.select("dl.basicInfo-item, .basicInfoItem"):
        txt = dl.get_text(" ", strip=True)
        m = re.search(r"出生[年月地]", txt)
        if m:
            val = txt[m.end():].strip()
            vm = re.search(r"(\d{4})[年/\.-](\d{1,2})[月]?", val)
            if vm and v_year(int(vm.group(1))):
                return f"{int(vm.group(1))}年{vm.group(2).zfill(2)}月"
            vm2 = re.search(r"(\d{4})\s*[年]", val)
            if vm2 and v_year(int(vm2.group(1))):
                return f"{int(vm2.group(1))}年"

    # 方式2: th/td 表格
    for th in soup.select("th"):
        if "出生" in th.get_text():
            td = th.find_next("td")
            if td:
                val = td.get_text(strip=True)
                vm = re.search(r"(\d{4})[年/\.-](\d{1,2})[月]?", val)
                if vm and v_year(int(vm.group(1))):
                    return f"{int(vm.group(1))}年{vm.group(2).zfill(2)}月"
                vm2 = re.search(r"(\d{4})\s*[年]", val)
                if vm2 and v_year(int(vm2.group(1))):
                    return f"{int(vm2.group(1))}年"

    # 方式3: dt/dd 定义列表
    for dt in soup.select("dt"):
        if "出生" in dt.get_text():
            dd = dt.find_next("dd")
            if dd:
                val = dd.get_text(strip=True)
                vm = re.search(r"(\d{4})[年/\.-](\d{1,2})[月]?", val)
                if vm and v_year(int(vm.group(1))):
                    return f"{int(vm.group(1))}年{vm.group(2).zfill(2)}月"

    return None


# ── 搜索入口 ─────────────────────────────────────────

def search_birth(name, school):
    """尝试百度百科（name的完整姓名）"""

    log.info("  尝试百度百科: %s", name)
    baike_url = f"https://baike.baidu.com/item/{quote(name)}"
    page = safe_get(baike_url)
    if page:
        birth = extract_birth(page)
        if birth:
            log.info("  ✓ 百科直开命中: %s", birth)
            return birth
    else:
        log.info("  百科直开无响应")

    return None


# ── 主流程 ────────────────────────────────────────────

def main():
    log.info("=" * 60)
    log.info("处理: %s 第 %d~%d 行", EXCEL_PATH, START_ROW, END_ROW)
    log.info("输出: %s", OUTPUT_PATH)

    try:
        wb = openpyxl.load_workbook(EXCEL_PATH)
    except PermissionError:
        log.error("文件被占用，请关闭 Excel")
        return

    ws = wb[SHEET_NAME] if SHEET_NAME else wb.active
    log.info("工作表: %s", ws.title)

    total = success = 0
    skipped = []
    csv_rows = [("行号", "姓名", "单位", "出生年月", "备注")]

    for row in range(START_ROW, END_ROW + 1):
        name = ws.cell(row=row, column=COL_NAME).value
        school = ws.cell(row=row, column=COL_SCHOOL).value

        if not name or not str(name).strip():
            log.info("第 %d 行: 空", row)
            continue
        name = str(name).strip()
        school = str(school).strip() if school else ""

        existing = ws.cell(row=row, column=COL_BIRTH).value
        if existing and str(existing).strip():
            log.info("第 %d 行 [%s]: 已有 '%s'", row, name, existing)
            continue

        total += 1
        log.info("─" * 50)
        log.info("第 %d 行 [%s] (%s)", row, name, school)

        try:
            birth = search_birth(name, school)
            if birth:
                ws.cell(row=row, column=COL_BIRTH, value=birth)
                success += 1
                log.info("✔ 已写入: %s", birth)
                csv_rows.append((row, name, school, birth, "成功"))
            else:
                log.warning("⚠ 未找到")
                skipped.append(row)
                csv_rows.append((row, name, school, "", "未找到"))
        except Exception as e:
            log.error("✘ 异常: %s", e)
            skipped.append(row)
            csv_rows.append((row, name, school, "", f"异常: {e}"))

        time.sleep(random.uniform(*DELAY))

    # 保存
    try:
        wb.save(OUTPUT_PATH)
        log.info("Excel → %s", OUTPUT_PATH)
    except Exception as e:
        log.error("保存失败: %s", e)
    wb.close()

    try:
        with open(CSV_PATH, "w", newline="", encoding="utf-8-sig") as f:
            csv.writer(f).writerows(csv_rows)
        log.info("CSV → %s", CSV_PATH)
    except Exception as e:
        log.error("CSV 失败: %s", e)

    log.info("=" * 60)
    log.info("完成！成功 %d / %d 行", success, total)
    if skipped:
        log.info("未找到: %s", skipped)


if __name__ == "__main__":
    main()
