#!/usr/bin/env python3
# -*- coding: utf-8 -*-
"""
amazon-asin-keyword-research  v0.1
=================================
亚马逊新品 ASIN 找词引擎 —— 确定性计算部分。

职责边界：
  本脚本只做「机械活」：归一化、去重、分桶、词根命中、dirty 标记、
  闸门判定、5 维打分、广告组组包、bid 与预算计算、产物导出。
  不做语义判断（相关性/形态是否真同类），那部分由 Agent 人工复核。

用法：
  python asin_keyword_research.py --list-profiles
  python asin_keyword_research.py --make-form --form 输入填报表.xlsx
  python asin_keyword_research.py --make-templates --profile <档名> --out input/
  python asin_keyword_research.py --discover-roots --titles titles.txt
  python asin_keyword_research.py --profile <档名> --build --terms raw_terms.csv \
      --roots roots.txt --product product.csv [--metrics metrics.csv] [--asins asins.csv] --out kw_out/

必需：Python 3.9+ 标准库。
可选：openpyxl（Excel 导出/填报表；缺失时自动降级为 CSV + markdown）。
本脚本不访问网络、不读取账号数据，所有输入都在本地文件里。
"""

import argparse
import csv
import json
import math
import os
import re
import sys
from datetime import date

VERSION = "0.6"

# ============================================================
# 配置区：换类目 / 调阈值只改这里，不动逻辑代码
# ============================================================

CFG = {
    # 综合分权重（R 相关性 / D 需求 / C 竞争 / I 意图）
    "weights": {"R": 0.35, "D": 0.25, "C": 0.20, "I": 0.20},
    "k_penalty": 0.5,          # K 风险扣分系数

    # 决策阈值（权重和 1.0，满分 5.0；实际分布集中在 3.0–4.6，故阈值不能用 4.0/3.0）
    "th_main": 4.30,           # >= 主力
    "th_second": 3.60,         # >= 次级
    "th_watch": 2.80,          # >= 观察

    # 单词级 bid 系数（乘可承受 CPC）
    "coef_main": 0.80,
    "coef_second": 0.70,
    "coef_watch": 0.55,

    # 广告组级 bid 系数（A/B/C）
    "group_coef": [0.80, 0.70, 0.55],

    # 广告组结构
    "group_size_min": 4,
    "group_size_max": 6,
    "group_count": 3,

    # 预算
    "clicks_per_word_per_day": 2,
    "min_group_budget": 10,
    "budget_step": 5,

    # G3 竞争闸门
    "g3_min_same_form": 6,       # Top48 同形态数下限
    "g3_kill_same_form": 3,      # 低于此值出局
    "g3_blue_ocean": 300,        # Top3 评论中位数 < 此值算蓝海
    "monopoly_reviews": 5000,
    "monopoly_price_ratio": 0.7,

    # G4 商业价值闸门
    "g4_tolerance": 1.6,         # 建议竞价下限 <= 可承受 CPC × 此值

    # 对标 ASIN 硬门槛（--relax-asins 时按 RELAX 放宽一档）
    "asin_price_tol": 0.30,
    "asin_reviews": (100, 2000),
    "asin_age_months": (6, 18),

    # 其它
    "bid_floor": 0.30,
    "min_raw_terms": 60,
    "pass_rate_low": 0.15,
    "pass_rate_high": 0.40,
}

# 词根里必须剥掉的功能词：它们不承载语义，保留会让匹配变脆
# （root "phone mount for car" 若保留 for，遇到 "car phone mount" 就匹配不上）
ROOT_STOPWORDS = {"for", "with", "the", "and", "of", "in", "on", "to", "a",
                  "an", "at", "by", "from", "compatible", "fits", "fit"}

RELAX = {"asin_price_tol": 0.40, "asin_reviews": (50, 3000), "asin_age_months": (4, 24)}

# 词根发现用的停用词（只用于 --discover-roots，不影响主流程）
STOPWORDS = {
    "a", "an", "the", "and", "or", "for", "with", "of", "to", "in", "on", "at",
    "by", "from", "is", "are", "be", "this", "that", "it", "its", "your", "you",
    "our", "we", "all", "new", "up", "per", "as", "no", "not", "more", "most",
    "other", "than", "then", "so", "if", "but", "can", "will", "one", "two",
    "plus", "pack", "set", "pcs", "piece", "pieces", "inch", "cm", "mm",
    "color", "colour", "black", "white", "grey", "gray", "silver", "blue",
    "red", "premium", "universal", "professional", "quality", "grade",
    "design", "style", "edition", "version", "non", "anti", "made", "easy",
    "use", "using", "fit", "fits", "compatible", "free", "heavy", "duty",
}

# 购买/适配意图信号（I 维 +1）
PURCHASE_SIGNALS = {"for", "compatible", "fits", "fit", "with"}
# 规格/差异点信号（I 维 +1）
SPEC_SIGNALS = {"magnetic", "magnet", "360", "rotation", "rotatable",
                "strong", "heavy", "duty", "2", "in1", "adjustable", "wide",
                "thick", "slim", "aluminum", "silicone", "vacuum"}
# 信息/比较词（I 维 -1）
INFO_SIGNALS = {"best", "review", "reviews", "cheap", "cheapest", "diy",
                "how", "vs", "top", "2024", "2025", "2026", "guide", "ideas"}

# 信息词（无购买意图）→ G1 出局
INFORMATIONAL_SIGNALS = {"review", "reviews", "vs", "guide", "idea", "diy",
                         "tutorial", "meaning", "wiki"}

# ------------------------------------------------------------
# 类目相关词表：全部由「类目档」(profiles/*.json) 注入。
# 代码里不放任何类目词 —— 这是本引擎能跨品类复用的前提。
# 未加载类目档时全部为空（通用模式），只保留跨类目通用的排除项。
# ------------------------------------------------------------
PROFILE = {}
FORM_WORDS = {}        # 单词 → 形态值，如 {"suction": "suction"}
FORM_PHRASES = {}      # 形态值 → 多词短语，如 {"cup": ["cup holder", "cupholder"]}
FORM_ALIAS = {}        # 填报表可写的别名（可含中文）→ 形态值
IRRELEVANT_SIGNALS = set()   # 跨品类 / 无关场景 → G1 出局
ACCESSORY_SIGNALS = set()    # 配件 / 耗材 → G1 出局
QUALIFIER_WORDS = set()      # 限定词（车型/尺寸/型号…）→ 不否决，只降级
FEATURE_MISMATCH = set()     # 本品没有的功能 → G1 出局
COLOR_SIGNALS = set()        # 本品没有的颜色 → G1 出局
TRADEMARK_BLOCK = set()      # 他人商标/认证词 → G2 一票否决
DEVICE_MARK = set()          # 兼容性设备名 → 只加风险，不否决

# 以下三类与类目无关，写在代码里
INFORMATIONAL_SIGNALS = {"review", "reviews", "vs", "guide", "idea", "diy",
                         "tutorial", "meaning", "wiki"}
CLAIM_SIGNALS = {"cure", "medical", "fda", "number1", "guaranteed"}

PROFILE_DIR = os.path.normpath(os.path.join(
    os.path.dirname(os.path.abspath(__file__)), "..", "profiles"))


def list_profiles():
    if not os.path.isdir(PROFILE_DIR):
        return []
    # 下划线开头的是骨架模板（_template.json），不算可用档
    return sorted(f[:-5] for f in os.listdir(PROFILE_DIR)
                  if f.endswith(".json") and not f.startswith("_"))


def _merge_profile(base, over):
    """类目档继承：列表取并集，字典浅合并，标量覆盖。"""
    out = dict(base)
    for k, v in (over or {}).items():
        if v is None:
            continue
        if isinstance(v, list) and isinstance(base.get(k), list):
            if k == "category":        # 小类映射是覆盖关系，不做并集
                out[k] = v
            else:
                out[k] = sorted(set(map(str, base[k])) | set(map(str, v)))
        elif isinstance(v, dict) and isinstance(base.get(k), dict):
            m = dict(base[k]); m.update(v); out[k] = m
        else:
            out[k] = v
    return out


def load_profile_dict(path, _depth=0):
    prof = json.load(open(path, encoding="utf-8"))
    base_name = prof.get("extends")
    if base_name and _depth < 3:
        bp = base_name if base_name.endswith(".json") else os.path.join(PROFILE_DIR, base_name + ".json")
        if os.path.exists(bp):
            prof = _merge_profile(load_profile_dict(bp, _depth + 1), prof)
    return prof


def apply_profile(name_or_path=""):
    """加载类目档并覆盖模块级词表。传空 → generic.json；找不到 → 保持空档（通用模式）。"""
    global PROFILE, FORM_WORDS, FORM_PHRASES, FORM_ALIAS, IRRELEVANT_SIGNALS
    global ACCESSORY_SIGNALS, QUALIFIER_WORDS, FEATURE_MISMATCH, COLOR_SIGNALS
    global TRADEMARK_BLOCK, DEVICE_MARK, CFG

    path = name_or_path or ""
    if path and not path.endswith(".json"):
        path = os.path.join(PROFILE_DIR, path + ".json")
    if not path:
        path = os.path.join(PROFILE_DIR, "generic.json")
    if not os.path.exists(path):
        if name_or_path:
            die(f"类目档不存在：{path}\n  现有：{', '.join(list_profiles()) or '（无）'}")
        return PROFILE

    prof = load_profile_dict(path)
    PROFILE = prof
    fa = prof.get("form_axis") or {}
    FORM_WORDS = dict(fa.get("words") or {})
    FORM_PHRASES = {k: list(v) for k, v in (fa.get("phrases") or {}).items()}
    FORM_ALIAS = {norm_kw(k).replace(" ", ""): v for k, v in (fa.get("aliases") or {}).items()}
    IRRELEVANT_SIGNALS = set(prof.get("exclude") or [])
    ACCESSORY_SIGNALS = set(prof.get("accessory") or [])
    QUALIFIER_WORDS = set((prof.get("qualifier") or {}).get("words") or [])
    FEATURE_MISMATCH = set(prof.get("feature_mismatch") or [])
    COLOR_SIGNALS = set(prof.get("color") or [])
    TRADEMARK_BLOCK = set(prof.get("trademark_block") or [])
    DEVICE_MARK = set(prof.get("device_mark") or [])
    for k, v in (prof.get("thresholds") or {}).items():
        if k not in CFG:
            continue
        CFG[k] = tuple(v) if isinstance(CFG[k], tuple) else v
    return prof


ASIN_RE = re.compile(r"^b0[a-z0-9]{8}$", re.I)


# ============================================================
# 基础工具
# ============================================================

def _u(s):
    return (s or "").strip()


def norm_kw(s):
    """关键词归一化：小写、去标点、合并空格、拆合写词。"""
    s = _u(s).lower()
    s = s.replace("&", " and ")
    s = re.sub(r"[^a-z0-9\s\-]", " ", s)
    s = s.replace("-", " ")
    s = re.sub(r"\s+", " ", s)
    # 买家会把复合词写在一起，拆开后才能和词根对齐
    for a, b in (("cellphone", "cell phone"), ("carphone", "car phone"),
                 ("carmount", "car mount"), ("dashboardmount", "dashboard mount")):
        s = s.replace(a, b)
    return s.strip()


def norm_key(s):
    """配置键归一化：小写、空格/连字符转下划线（保留 key 的语义结构）。"""
    s = _u(s).lower().replace("-", "_")
    s = re.sub(r"[^a-z0-9_\u4e00-\u9fff]", "_", s)
    s = re.sub(r"_+", "_", s)
    return s.strip("_")


def singular(w):
    """安全单复数归一：ies→y；长度>=4、以 s 结尾、且不是 ss/us/is/as/os 结尾才去 s。"""
    if len(w) >= 5 and w.endswith("ies"):
        return w[:-3] + "y"
    if len(w) >= 4 and w.endswith("s") and not re.search(r"(ss|us|is|as|os)$", w):
        return w[:-1]
    return w


def tokens_of(s):
    return [singular(t) for t in norm_kw(s).split() if t]


def read_csv_rows(path):
    """读 CSV，返回 (rows, headers)。表头做小写去空格归一。"""
    if not os.path.exists(path):
        raise FileNotFoundError(f"文件不存在: {path}")
    rows = []
    with open(path, "r", encoding="utf-8-sig", newline="") as f:
        reader = csv.reader(f)
        try:
            raw_head = next(reader)
        except StopIteration:
            return [], []
        headers = [h.strip().lower().replace(" ", "_") for h in raw_head]
        for r in reader:
            if not any(_u(c) for c in r):
                continue
            d = {}
            for i, h in enumerate(headers):
                d[h] = _u(r[i]) if i < len(r) else ""
            rows.append(d)
    return rows, headers


ALIAS = {
    "keyword": ["keyword", "关键词", "词", "搜索词", "term", "terms", "search_term"],
    "source": ["source", "来源", "渠道", "src"],
    "root": ["root", "词根", "词根_", "词根名"],
    "note": ["note", "备注", "说明", "remark", "comment"],
    "search_volume": ["search_volume", "搜索量", "volume", "sv", "月搜索量"],
    "cpc_low": ["cpc_low", "竞价下限", "建议竞价下限", "bid_low", "cpc_min"],
    "cpc_high": ["cpc_high", "竞价上限", "建议竞价上限", "bid_high", "cpc_max"],
    "same_form_count": ["same_form_count", "同形态数", "top48_same_form", "同形态链接数"],
    "top3_reviews_median": ["top3_reviews_median", "top3评论中位数", "top3_reviews"],
    "top3_min_price": ["top3_min_price", "top3最低价", "top3_price"],
    "asin": ["asin", "子体asin", "父asin"],
    "title": ["title", "标题", "product_title"],
    "price": ["price", "价格", "售价"],
    "reviews": ["reviews", "评论数", "ratings", "评论"],
    "listed_date": ["listed_date", "上架时间", "上架日期", "first_available", "date_first_available"],
    "mount_type": ["mount_type", "form_value", "形态", "安装方式", "mount", "install_type"],
    "score": ["score", "评分", "总分"],
    "included": ["included", "是否入选", "入选"],
    "reject_reason": ["reject_reason", "未入选原因", "原因"],
    "key": ["key", "键", "字段"],
    "value": ["value", "值", "内容"],
}


def pick(row, field, default=""):
    for a in ALIAS.get(field, [field]):
        if a in row and _u(row[a]) != "":
            return _u(row[a])
    return default


def to_float(s, default=None):
    s = _u(s).replace("$", "").replace(",", "").replace("%", "")
    if not s:
        return default
    try:
        return float(s)
    except ValueError:
        return default


def write_csv(path, rows, headers):
    os.makedirs(os.path.dirname(os.path.abspath(path)) or ".", exist_ok=True)
    with open(path, "w", encoding="utf-8-sig", newline="") as f:
        w = csv.DictWriter(f, fieldnames=headers, extrasaction="ignore")
        w.writeheader()
        for r in rows:
            w.writerow(r)


def ceil_to(x, step):
    if x <= 0:
        return 0
    return int(math.ceil(x / step) * step)


# ============================================================
# 输入加载
# ============================================================

def load_product(path):
    """product.csv：两列 key,value。也容忍无表头的两列文件。"""
    p = {}
    if not path or not os.path.exists(path):
        raise FileNotFoundError(f"product 文件不存在: {path}")
    rows, headers = read_csv_rows(path)
    if headers and len(headers) >= 2 and ("key" in headers or "键" in headers):
        for r in rows:
            k = norm_key(pick(r, "key"))
            if k:
                p[k] = pick(r, "value")
    else:
        with open(path, "r", encoding="utf-8-sig", newline="") as f:
            for line in csv.reader(f):
                if len(line) >= 2 and _u(line[0]):
                    p[norm_key(line[0])] = _u(line[1])
    # 形态值：product.csv 写 form_value（旧文件名 mount_type 仍兼容）
    raw_form = p.get("form_value") or p.get("mount_type", "")
    forms = set()
    for x in re.split(r"[,/+\u3001]", raw_form):
        k1 = norm_kw(x).replace(" ", "")
        k2 = norm_kw(x)
        if k1 in FORM_ALIAS:
            forms.add(FORM_ALIAS[k1])
        elif k2 in FORM_ALIAS:
            forms.add(FORM_ALIAS[k2])
        elif k1:
            forms.add(k1)          # 允许直接写规格值（类目档里没登记也能跑）

    # 限定词兼容值：旧字段 vehicle，新字段 qualifier_ok
    qual_raw = p.get("qualifier_ok") or p.get("vehicle", "")
    qualifier_ok = [singular(t) for t in re.split(r"[|,;、\s]+", _u(qual_raw)) if t.strip()]

    # 场景词：product.csv 优先，类目档兜底
    ctx_raw = p.get("context_words", "")
    ctx = [singular(t) for t in re.split(r"[|;、\s]+", _u(ctx_raw)) if t.strip()]
    if not ctx:
        ctx = [singular(t) for t in (PROFILE.get("context") or [])]

    return {
        "asin": p.get("asin", ""),
        "name": p.get("product_name", "") or p.get("name", ""),
        "mount": "+".join(sorted(forms)),
        "mounts": forms,
        "price": to_float(p.get("price")),
        "cvr": to_float(p.get("cvr")),
        "target_acos": to_float(p.get("target_acos")),
        # 备选 ACOS：用来看「放宽到多少、bid 能提到多少」（填报表 F 区可选）
        "alt_acos": to_float(p.get("alt_acos"), 0.35),
        "monthly_budget": to_float(p.get("monthly_budget")),
        "qualifier_ok": qualifier_ok,
        "context": ctx,
        "raw": p,
    }


def load_roots(path):
    """roots.txt：一行一个词根；第二个字段可标 primary/secondary（逗号或 tab 分隔）。"""
    roots = []
    if not path or not os.path.exists(path):
        raise FileNotFoundError(f"roots 文件不存在: {path}")
    with open(path, "r", encoding="utf-8-sig") as f:
        for line in f:
            line = line.strip()
            if not line or line.startswith("#"):
                continue
            parts = [x.strip() for x in re.split(r"[,|\t]", line) if x.strip()]
            root = parts[0]
            rtype = (parts[1].lower() if len(parts) > 1 else "primary")
            if rtype not in ("primary", "secondary"):
                rtype = "primary"
            roots.append({
                "root": root,
                "tokens": [t for t in tokens_of(root) if t not in ROOT_STOPWORDS],
                "type": rtype,
            })
    return roots


def load_brands(path):
    names = []
    if path and os.path.exists(path):
        with open(path, "r", encoding="utf-8-sig") as f:
            for line in f:
                line = line.strip()
                if line and not line.startswith("#"):
                    names.append(norm_kw(line))
    return [n for n in names if n]


def load_metrics(path):
    m = {}
    if not path or not os.path.exists(path):
        return m
    rows, _ = read_csv_rows(path)
    for r in rows:
        kw = norm_kw(pick(r, "keyword"))
        if not kw:
            continue
        m[kw] = {
            "search_volume": to_float(pick(r, "search_volume")),
            "cpc_low": to_float(pick(r, "cpc_low")),
            "cpc_high": to_float(pick(r, "cpc_high")),
            "same_form_count": to_float(pick(r, "same_form_count")),
            "top3_reviews_median": to_float(pick(r, "top3_reviews_median")),
            "top3_min_price": to_float(pick(r, "top3_min_price")),
        }
    return m


def load_asins(path):
    if not path or not os.path.exists(path):
        return []
    rows, _ = read_csv_rows(path)
    out = []
    for r in rows:
        out.append({
            "asin": pick(r, "asin").upper(),
            "title": pick(r, "title"),
            "price": to_float(pick(r, "price")),
            "reviews": to_float(pick(r, "reviews")),
            "listed_date": pick(r, "listed_date"),
            "mount_type": pick(r, "mount_type"),
            "score": to_float(pick(r, "score")),
            "included": pick(r, "included", "Y").upper(),
            "reject_reason": pick(r, "reject_reason"),
        })
    return out


# ============================================================
# 词根发现
# ============================================================

def cmd_discover_roots(titles_path, out_dir):
    if not os.path.exists(titles_path):
        die(f"titles 文件不存在: {titles_path}")
    titles = []
    with open(titles_path, "r", encoding="utf-8-sig") as f:
        for line in f:
            line = line.strip()
            if not line or line.startswith("#"):
                continue
            if "\t" in line:                       # 支持 "ASIN\t标题"
                line = line.split("\t", 1)[1]
            titles.append(tokens_of(line))

    n = len(titles)
    stat = {}
    for toks in titles:
        seen = set()
        for size in (1, 2, 3):
            for i in range(len(toks) - size + 1):
                gram = toks[i:i + size]
                if all(t in STOPWORDS for t in gram):
                    continue
                if all(t.isdigit() for t in gram):
                    continue
                # 首尾都不能是停用词，避免 "for car" 这类
                if gram[0] in STOPWORDS or gram[-1] in STOPWORDS:
                    continue
                key = " ".join(gram)
                if key not in stat:
                    stat[key] = {"freq": 0, "docs": 0, "size": size}
                stat[key]["freq"] += 1
                if key not in seen:
                    stat[key]["docs"] += 1
                    seen.add(key)

    cands = []
    for k, v in stat.items():
        if v["docs"] < 2:
            continue
        # 长词根优先：同覆盖度下 3 词 > 2 词 > 1 词
        cands.append({
            "candidate_root": k,
            "words": v["size"],
            "freq": v["freq"],
            "doc_coverage": f"{v['docs']}/{n}",
            "coverage_pct": round(v["docs"] / n * 100, 1),
            "priority": round(v["docs"] * 10 + v["size"] * 2 - v["freq"] * 0.01, 2),
        })
    cands.sort(key=lambda x: (-x["priority"], -x["freq"]))
    cands = cands[:60]

    os.makedirs(out_dir, exist_ok=True)
    path = os.path.join(out_dir, "roots_candidates.csv")
    write_csv(path, cands, ["candidate_root", "words", "freq", "doc_coverage",
                            "coverage_pct", "priority"])
    print(f"✓ 词根候选 {len(cands)} 条 → {path}")
    print("  前 20 条：")
    for c in cands[:20]:
        print(f"    {c['candidate_root']:<38} 覆盖 {c['doc_coverage']:>6}  {c['words']} 词  freq={c['freq']}")
    print("\n下一步：人工剔除品牌词/车型词/纯形容词，保留 6–8 个写入 roots.txt（一行一个）")


# ============================================================
# 闸门 + 打分
# ============================================================

def mount_of(tokens):
    """返回该词命中的「形态值」集合（形态轴由类目档定义）。

    判定分两层，全部由 profile 的 form_axis 提供，代码不含类目词：
    - words：单词映射，如 {"suction": "suction"}
    - phrases：多词短语映射，如 {"cup": ["cup holder"], "install": ["non slip"]}
      短语必须整段出现才算，避免 "dashboard" 这类位置词被误判成安装结构。
    """
    found = set()
    toks = list(tokens)
    tokset = set(toks)
    bigrams = {" ".join(toks[i:i + 2]) for i in range(len(toks) - 1)}
    trigrams = {" ".join(toks[i:i + 3]) for i in range(len(toks) - 2)}
    ngrams = bigrams | trigrams

    for t in toks:
        if t in FORM_WORDS:
            found.add(FORM_WORDS[t])

    for value, phrases in FORM_PHRASES.items():
        for ph in phrases:
            pt = ph.split()
            if len(pt) == 1:
                if pt[0] in tokset:
                    found.add(value)
            elif len(pt) == 2 and " ".join(pt) in bigrams:
                found.add(value)
            elif len(pt) >= 3 and " ".join(pt) in ngrams:
                found.add(value)
    return found


def classify(keyword_norm, roots, brands, qualifier_ok, product_mount):
    """返回 G1/G2 相关标记。tokens 统一做单复数归一，保证与词根可比。"""
    toks = [singular(t) for t in keyword_norm.split()]

    matched = []
    for r in roots:
        rt = r["tokens"]
        if not rt:
            continue
        # 词根命中：token 顺序无关；词根越长要求命中的 token 越多
        #   1 词根 → 命中 1 个；2 词根 → 命中 2 个；3 词根 → 2 个；4+ → n-1 个
        # 亚马逊买家词序自由（car phone holder ≈ phone holder for car），
        # 只做连续匹配会漏掉一半真词；但允许缺 1 个 token 会让精度不至于崩。
        inter = set(rt) & set(toks)
        need = 1 if len(rt) <= 1 else (2 if len(rt) <= 3 else len(rt) - 1)
        if len(inter) >= need:
            matched.append(r)

    mounts = mount_of(toks)
    flags = {
        "matched_roots": matched,
        "mounts": mounts,
        "irrelevant": sorted(set(toks) & IRRELEVANT_SIGNALS),
        "accessory": sorted(set(toks) & ACCESSORY_SIGNALS),
        "informational": sorted(set(toks) & INFORMATIONAL_SIGNALS),
        "feature": sorted(set(toks) & FEATURE_MISMATCH),
        "color": sorted(set(toks) & COLOR_SIGNALS),
        "vehicle": [t for t in toks if t in QUALIFIER_WORDS and t not in qualifier_ok],
        "trademark": [t for t in toks if t in TRADEMARK_BLOCK],
        "device": [t for t in toks if t in DEVICE_MARK],
        "claim": [t for t in toks if t in CLAIM_SIGNALS],
    }
    # 品牌词：单词品牌精确匹配，多词品牌短语匹配
    hit_brands = []
    for b in brands:
        bt = b.split()
        if not bt:
            continue
        if len(bt) == 1:
            if bt[0] in toks:
                hit_brands.append(b)
        else:
            for i in range(len(toks) - len(bt) + 1):
                if toks[i:i + len(bt)] == bt:
                    hit_brands.append(b)
                    break
    flags["brand"] = sorted(set(hit_brands))

    # 安装方式冲突（product.csv 可写多个允许的安装方式，逗号/加号分隔）
    conflict = []
    allowed = product_mount if isinstance(product_mount, (set, list, tuple)) else (
        {product_mount} if product_mount else set())
    if allowed and mounts:
        conflict = sorted(m for m in mounts if m not in allowed)
    flags["mount_conflict"] = conflict
    return flags


def gate_and_score(kw, flags, metrics, product, affordable_cpc, vol_pct):
    """返回 (gate_result, decision, R,D,C,I,K,score, bid, notes[])

    注意执行顺序：先 G2 合规，再 G1 相关性。
    原因：品牌词/ASIN 词往往不含本品词根，若先跑 G1 会被标成「未命中词根」，
    丢掉「这是侵权词、必须进否定清单」这个更重要的结论。
    """
    notes = []

    # ---------- G2 合规（一票否决，优先执行） ----------
    if flags["brand"]:
        return ("G2_fail", "淘汰", 0, 0, 0, 0, 0, 0.0, 0.0,
                [f"竞品品牌词: {','.join(flags['brand'])}"])
    if flags["trademark"]:
        return ("G2_fail", "淘汰", 0, 0, 0, 0, 0, 0.0, 0.0,
                [f"商标/认证词: {','.join(flags['trademark'])}"])
    if flags["claim"]:
        return ("G2_fail", "淘汰", 0, 0, 0, 0, 0, 0.0, 0.0,
                [f"违规宣称: {','.join(flags['claim'])}"])
    if ASIN_RE.match(kw.replace(" ", "")):
        return ("G2_fail", "淘汰", 0, 0, 0, 0, 0, 0.0, 0.0, ["ASIN 词，不做定向"])

    # ---------- G1 相关性 ----------
    if not re.search(r"[a-z]", kw):
        return ("G1_fail", "淘汰", 0, 0, 0, 0, 0, 0.0, 0.0,
                ["非英文词，未纳入（需单独词根/站点）"])
    if not flags["matched_roots"]:
        return ("G1_fail", "淘汰", 0, 0, 0, 0, 0, 0.0, 0.0,
                ["未命中任何词根"])
    if flags["irrelevant"]:
        return ("G1_fail", "淘汰", 0, 0, 0, 0, 0, 0.0, 0.0,
                [f"跨品类信号: {','.join(flags['irrelevant'])}"])
    if flags["accessory"]:
        return ("G1_fail", "淘汰", 0, 0, 0, 0, 0, 0.0, 0.0,
                [f"配件/耗材信号: {','.join(flags['accessory'])}"])
    if flags["informational"]:
        return ("G1_fail", "淘汰", 0, 0, 0, 0, 0, 0.0, 0.0,
                [f"信息词(无购买意图): {','.join(flags['informational'])}"])
    if flags.get("feature"):
        return ("G1_fail", "淘汰", 0, 0, 0, 0, 0, 0.0, 0.0,
                [f"功能错配(本品无此功能): {','.join(flags['feature'])}"])
    if flags.get("color"):
        return ("G1_fail", "淘汰", 0, 0, 0, 0, 0, 0.0, 0.0,
                [f"颜色错配: {','.join(flags['color'])}"])
    if flags["mount_conflict"]:
        return ("G1_fail", "淘汰", 0, 0, 0, 0, 0, 0.0, 0.0,
                [f"安装方式冲突: {','.join(flags['mount_conflict'])}"])

    m = metrics.get(kw, {})
    dirty = bool(flags["vehicle"])
    if dirty:
        notes.append(f"车型词: {','.join(flags['vehicle'])}")
    if flags.get("device"):
        notes.append(f"含他牌设备名({','.join(flags['device'])})，仅可作兼容性表述")

    # ---------- R 相关性 ----------
    prim = [r for r in flags["matched_roots"] if r["type"] == "primary"]
    sec = [r for r in flags["matched_roots"] if r["type"] == "secondary"]
    R = 0
    if prim:
        R += 3
    if sec:
        R += 2
    toks = [singular(t) for t in kw.split()]
    if product["mounts"] and (product["mounts"] & flags["mounts"]):
        R += 1
    if set(toks) & SPEC_SIGNALS:
        R += 1
    if len(flags["matched_roots"]) >= 2:
        R += 1
    R = max(0, min(5, R))
    # 场景词缺失 → 相关性封顶 3：词根只命中 2 个 token 时会把桌面支架类词带进来，
    # 用「必须出现车载场景词」兜一层，避免错形态词靠模糊匹配混进组里。
    if product.get("context") and not (set(toks) & set(product["context"])):
        if R > 3:
            R = 3
            notes.append("无车载场景词，相关性封顶")

    # ---------- D 需求 ----------
    sv = m.get("search_volume")
    if sv is not None and vol_pct is not None:
        D = vol_pct
    else:
        wc = len(toks)
        D = 3 if wc <= 5 else 2
        notes.append("搜索量缺失-按桶位给中性分")

    # ---------- C 竞争 ----------
    sfc = m.get("same_form_count")
    trm = m.get("top3_reviews_median")
    tmp_ = m.get("top3_min_price")
    cap_decision = None          # 降级上限
    if sfc is None:
        C = 3
        notes.append("同形态数缺失-中性分")
    else:
        if sfc < CFG["g3_kill_same_form"]:
            return ("G3_fail", "淘汰", R, D, 0, 0, 0, 0.0, 0.0,
                    [f"Top48 同形态仅 {sfc:g} 个，需求不成立"])
        if sfc >= 16:
            C = 5
        elif sfc >= 10:
            C = 4
        elif sfc >= CFG["g3_min_same_form"]:
            C = 3
        else:
            C = 2
            cap_decision = "观察"
            notes.append(f"同形态偏窄({sfc:g})，最高只到观察")

    # 垄断 / 蓝海判定不依赖 same_form_count，只要拿到 Top3 数据就要跑
    if trm is not None and tmp_ is not None and product["price"]:
        if trm > CFG["monopoly_reviews"] and tmp_ < product["price"] * CFG["monopoly_price_ratio"]:
            C = max(0, C - 2)
            cap_decision = "观察"
            notes.append(f"头部垄断(Top3 评论中位 {trm:g})且最低价 ${tmp_:.2f} 碾压，不投精准")
    if trm is not None and trm < CFG["g3_blue_ocean"]:
        C = min(5, C + 1)
        notes.append("蓝海窗口(Top3 评论少)")

    # ---------- I 意图 ----------
    I = 3
    if set(toks) & PURCHASE_SIGNALS:
        I += 1
    if set(toks) & SPEC_SIGNALS:
        I += 1
    if set(toks) & INFO_SIGNALS:
        I -= 1
    I = max(0, min(5, I))

    # ---------- K 风险 ----------
    K = 0
    if dirty:
        K = 2
    if len(flags["mounts"]) > 1:
        K = max(K, 1)
        notes.append("两种安装方式并存，意图模糊")
    if flags.get("device") and not dirty:
        K = max(K, 1)
    K = min(3, K)

    # ---------- 综合分 ----------
    w = CFG["weights"]
    score = w["R"] * R + w["D"] * D + w["C"] * C + w["I"] * I - CFG["k_penalty"] * K
    score = round(max(0.0, min(5.0, score)), 2)

    if score >= CFG["th_main"]:
        decision, coef = "主力", CFG["coef_main"]
    elif score >= CFG["th_second"]:
        decision, coef = "次级", CFG["coef_second"]
    elif score >= CFG["th_watch"]:
        decision, coef = "观察", CFG["coef_watch"]
    else:
        decision, coef = "淘汰", 0.0

    # ---------- G4 商业价值 ----------
    cpc_low = m.get("cpc_low")
    if cpc_low is not None and affordable_cpc:
        if cpc_low > affordable_cpc * CFG["g4_tolerance"]:
            return ("G4_fail", "淘汰", R, D, C, I, K, score, 0.0,
                    notes + [f"竞价下限 ${cpc_low:.2f} 超可承受 ${affordable_cpc:.2f} 的 "
                             f"{CFG['g4_tolerance']}x"])
        if cpc_low > affordable_cpc:
            if decision in ("主力", "次级"):
                decision, coef = "观察", CFG["coef_watch"]
            notes.append(f"竞价偏贵(${cpc_low:.2f})，降为观察")

    # ---------- 强制降级 ----------
    order = {"主力": 3, "次级": 2, "观察": 1, "淘汰": 0}
    if dirty and order[decision] > order["观察"]:
        decision, coef = "观察", CFG["coef_watch"]
        notes.append("dirty root 强制降为观察")
    if cap_decision and order[decision] > order[cap_decision]:
        decision, coef = cap_decision, CFG["coef_watch"]

    if decision == "淘汰":
        coef = 0.0

    # ---------- bid ----------
    bid = 0.0
    if coef > 0 and affordable_cpc:
        bid = affordable_cpc * coef
        if cpc_low is not None:
            bid = min(bid, cpc_low * 0.9)
        bid = max(CFG["bid_floor"], round(bid, 2))
        if cpc_low is None:
            notes.append("bid 为推算值")

    return ("pass", decision, R, D, C, I, K, score, bid, notes)


def volume_percentile_scores(metrics):
    """把 search_volume 映射成 1–5 的相对分位分。"""
    vols = [(k, v["search_volume"]) for k, v in metrics.items()
            if v.get("search_volume") is not None]
    if len(vols) < 5:
        return None
    vols.sort(key=lambda x: x[1])
    n = len(vols)
    out = {}
    for idx, (k, _) in enumerate(vols):
        p = idx / (n - 1) if n > 1 else 0.5
        if p >= 0.90:
            out[k] = 5
        elif p >= 0.70:
            out[k] = 4
        elif p >= 0.40:
            out[k] = 3
        elif p >= 0.15:
            out[k] = 2
        else:
            out[k] = 1
    return out


# ============================================================
# 广告组组包
# ============================================================

def assign_root(s, root_freq=None):
    """给一条词分配「覆盖度最高的词根」作为簇标签。

    排序优先级：覆盖率 > 词根稀有度（IDF 思路） > primary > 词根更长。
    稀有度必须加：`sticky phone holder for car` 同时 3/3 命中 `car phone holder`
    和 `sticky phone holder`，只看覆盖率会全归到泛词根 car phone holder，
    差异化词根被吃空（实测踩过）。
    """
    pool = s["flags"]["matched_roots"]
    if not pool:
        return "no-root"
    toks = set(singular(t) for t in s["keyword"].split())
    freq = root_freq or {}

    def rank(r):
        cov = len(set(r["tokens"]) & toks) / max(1, len(r["tokens"]))
        return (-round(cov, 3), freq.get(r["root"], 0),
                0 if r["type"] == "primary" else 1,
                -len(r["tokens"]), r["root"])

    return sorted(pool, key=rank)[0]["root"]


def build_groups(scored, roots, root_freq=None):
    """按主词根簇聚类，输出 A/B/C 三组。

    硬约束：一个簇只能被一个组消费，保证「组间词根不重叠」。
    簇不足 4 词时按分数顺序向后并簇（标签用 a+b 如实标注）。
    """
    eligible = [s for s in scored if s["decision"] in ("主力", "次级", "观察")]

    # 每词归属「覆盖度最高的主词根」作为簇标签：
    #   先比命中 token 数占词根长度的比例，再比词根长度。
    #   否则 3 词根全命中 与 3 词根只命中 2 个会被同等对待，
    #   导致 magnetic 词全被归到 car phone holder 这类泛词根下，组内语义发混。
    clusters = {}
    for s in eligible:
        clusters.setdefault(assign_root(s, root_freq), []).append(s)

    for k in clusters:
        clusters[k].sort(key=lambda x: (-x["score"], x["keyword"]))

    pool = sorted(clusters.items(), key=lambda kv: (-sum(x["score"] for x in kv[1]), kv[0]))

    groups = []
    while len(groups) < CFG["group_count"] and pool:
        label, items = pool.pop(0)
        items = list(items)
        labels = [label]
        # 不足 4 词 → 依次吸收后续整簇，直到够数
        while len(items) < CFG["group_size_min"] and pool:
            nxt_label, nxt_items = pool.pop(0)
            items.extend(nxt_items)
            labels.append(nxt_label)
        groups.append({"label": "+".join(labels), "items": items})

    # 组过大 → 截断到上限（多出的词不进本次投放）
    for g in groups:
        g["items"] = sorted(g["items"], key=lambda x: (-x["score"], x["keyword"]))[
            :CFG["group_size_max"]]

    # 不足 3 组 → 用剩余词补（标签标 MIX，如实告知需人工复核）
    if len(groups) < CFG["group_count"]:
        taken = {x["keyword"] for g in groups for x in g["items"]}
        rest = [s for s in eligible if s["keyword"] not in taken]
        rest.sort(key=lambda x: -x["score"])
        while len(groups) < CFG["group_count"] and rest:
            fill = rest[:CFG["group_size_max"]]
            rest = rest[len(fill):]
            groups.append({"label": "MIX", "items": fill})

    return groups


def decision_coef(decision):
    return {"主力": CFG["coef_main"], "次级": CFG["coef_second"],
            "观察": CFG["coef_watch"]}.get(decision, 0.0)


def decision_from_score(score):
    if score >= CFG["th_main"]:
        return "主力"
    if score >= CFG["th_second"]:
        return "次级"
    if score >= CFG["th_watch"]:
        return "观察"
    return "淘汰"


def alt_bid_for(decision, alt_cpc, cpc_low=None):
    """在备选 ACOS 下，这个词/组应有的 bid（用于「放宽后能出多少」对照）。"""
    coef = decision_coef(decision)
    if not coef or not alt_cpc:
        return 0.0
    b = alt_cpc * coef
    if cpc_low:
        b = min(b, cpc_low * 0.9)
    return max(CFG["bid_floor"], round(b, 2))


def group_metrics(group, idx, product, affordable_cpc, metrics):
    coef = CFG["group_coef"][min(idx, len(CFG["group_coef"]) - 1)]
    bids = [s["bid"] for s in group["items"] if s["bid"] > 0]
    target = affordable_cpc * coef if affordable_cpc else CFG["bid_floor"]

    if bids:
        bid = min(sorted(bids)[len(bids) // 2], target)   # 中位数，但不超本组系数上限
    else:
        bid = target
    bid = max(CFG["bid_floor"], round(bid, 2))

    # 备选 ACOS 下的组 bid（同样用中位数 + 系数上限）
    alt_cpc = None
    if product.get("price") and product.get("cvr") and product.get("alt_acos"):
        alt_cpc = product["price"] * product["cvr"] * product["alt_acos"]
    alt_bids = [s.get("alt_bid", 0) for s in group["items"] if s.get("alt_bid")]
    if alt_cpc:
        alt_target = alt_cpc * coef
        bid_alt = min(sorted(alt_bids)[len(alt_bids) // 2], alt_target) if alt_bids else alt_target
        bid_alt = max(CFG["bid_floor"], round(bid_alt, 2))
    else:
        bid_alt = 0.0

    # 组内主力/次级过半 → 精准；否则（以观察为主）→ 词组
    strong = sum(1 for s in group["items"] if s["decision"] in ("主力", "次级"))
    match = "精准" if strong * 2 >= len(group["items"]) else "词组"

    daily = len(group["items"]) * CFG["clicks_per_word_per_day"] * bid
    daily = max(CFG["min_group_budget"], ceil_to(daily, CFG["budget_step"]))
    daily_alt = 0
    if bid_alt:
        daily_alt = len(group["items"]) * CFG["clicks_per_word_per_day"] * bid_alt
        daily_alt = max(CFG["min_group_budget"], ceil_to(daily_alt, CFG["budget_step"]))
    return {
        "name": f"{chr(65 + idx)}_{'CORE' if idx == 0 else ('SUB' if idx == 1 else 'LONG')}_{group['label'].replace(' ', '-')}",
        "match": match,
        "bid": bid,
        "bid_alt": bid_alt,
        "daily": daily,
        "daily_alt": daily_alt,
        "monthly": daily * 30,
    }


# ============================================================
# 主构建
# ============================================================

def cmd_build(args):
    product = load_product(args.product)
    roots = load_roots(args.roots)
    brands = load_brands(args.brands)
    metrics = load_metrics(args.metrics)
    asins = load_asins(args.asins)

    if not product["price"] or not product["cvr"] or not product["target_acos"]:
        die("product.csv 缺少 price / cvr / target_acos，无法算可承受 CPC。"
            "（不编造数据：请补齐后重跑）")
    affordable_cpc = round(product["price"] * product["cvr"] * product["target_acos"], 2)

    rows, _ = read_csv_rows(args.terms)
    if not rows:
        die(f"{args.terms} 没有数据行")

    today = date.today().isoformat()
    qualifier_ok = set(product["qualifier_ok"])

    # ---------- 03 原始 + 去重 ----------
    raw_rows, agg = [], {}
    for r in rows:
        kw_raw = pick(r, "keyword")
        if not kw_raw:
            continue
        kw = norm_kw(kw_raw)
        if not kw:
            # 纯中文/纯符号词，归一后为空：保留原形，交给闸门标「非英文」淘汰
            kw = _u(kw_raw).lower()
        src = pick(r, "source", "unknown")
        note = pick(r, "note")
        raw_rows.append({"keyword": kw_raw, "source": src,
                         "root": pick(r, "root"), "collected_at": today, "note": note})
        if kw not in agg:
            agg[kw] = {"orig": kw_raw, "sources": [], "count": 0}
        agg[kw]["count"] += 1
        if src not in agg[kw]["sources"]:
            agg[kw]["sources"].append(src)

    # ---------- 04 清洗 + 分桶 ----------
    vol_pct = volume_percentile_scores(metrics)
    clean, scored = [], []
    for kw, info in agg.items():
        toks = kw.split()
        flags = classify(kw, roots, brands, qualifier_ok, product["mounts"])
        wc = len(toks)
        bucket = "head" if wc <= 3 else ("mid" if wc <= 5 else "long")
        clean.append({
            "keyword": kw,
            "bucket": bucket,
            "word_count": wc,
            "matched_roots": ";".join(r["root"] for r in flags["matched_roots"]),
            "dirty_root": "Y" if flags["vehicle"] else "N",
            "dup_sources": ";".join(info["sources"]),
            "raw_count": info["count"],
        })

        vp = vol_pct.get(kw) if vol_pct else None
        gate, decision, R, D, C, I, K, score, bid, notes = gate_and_score(
            kw, flags, metrics, product, affordable_cpc, vp)
        # 备选 ACOS 对照：同一个词，目标放宽后能出到多少
        alt_cpc = round(product["price"] * product["cvr"] * product["alt_acos"], 2)
        alt_dec = decision_from_score(score) if gate in ("pass",) else "淘汰"
        alt_bid = alt_bid_for(alt_dec, alt_cpc, metrics.get(kw, {}).get("cpc_low"))
        scored.append({
            "keyword": kw, "bucket": bucket, "flags": flags,
            "gate": gate, "decision": decision,
            "R": R, "D": D, "C": C, "I": I, "K": K,
            "score": score, "bid": bid, "notes": notes,
            "alt_cpc": alt_cpc, "alt_bid": alt_bid, "alt_decision": alt_dec,
        })

    scored.sort(key=lambda x: (-x["score"], x["keyword"]))
    score_map = {s["keyword"]: s["score"] for s in scored}
    clean.sort(key=lambda x: (-score_map.get(x["keyword"], 0), x["keyword"]))

    # ---------- 01 词根表 ----------
    root_rows = []
    # 词根频次：只用于 assign_root 的稀有度排序（越常见的词根越不该抢标签）
    root_freq = {}
    for s in scored:
        for rr in s["flags"]["matched_roots"]:
            root_freq[rr["root"]] = root_freq.get(rr["root"], 0) + 1
    for r in roots:
        # hits = 以该词根为「主档词根」的词数（覆盖度最高者），不是命中过该词根的总数，
        # 否则模糊匹配会让每个词根都显示命中大半个词表，看不出词根的真实承载力。
        hits = 0
        passed = 0
        for s in scored:
            if s["gate"] not in ("pass",):
                continue
            if assign_root(s, root_freq) != r["root"]:
                continue
            hits += 1
            if s["decision"] in ("主力", "次级"):
                passed += 1
        root_rows.append({"root": r["root"], "type": r["type"],
                          "source": "user", "hits": hits, "passed": passed,
                          "note": "" if hits else "无词以此为主档，建议替换或降为 secondary"})

    # ---------- 02 对标 ASIN 池 ----------
    asin_rows, asin_warn = [], []
    today_y, today_m = date.today().year, date.today().month
    acfg = dict(CFG)
    if getattr(args, "relax_asins", False):
        acfg.update(RELAX)
    tol = acfg["asin_price_tol"]
    rmin, rmax = acfg["asin_reviews"]
    amin, amax = acfg["asin_age_months"]
    for a in asins:
        reasons = []
        inc = a["included"] == "Y"
        if product["mounts"] and a["mount_type"]:
            am = FORM_ALIAS.get(norm_kw(a["mount_type"]).replace(" ", ""),
                                norm_kw(a["mount_type"]))
            if am not in product["mounts"]:
                reasons.append(f"安装方式不一致({a['mount_type']})")
        if a["price"] and product["price"]:
            if not ((1 - tol) * product["price"] <= a["price"] <= (1 + tol) * product["price"]):
                reasons.append(f"价格出带(${a['price']})")
        if a["reviews"] is not None and not (rmin <= a["reviews"] <= rmax):
            reasons.append(f"评论数出带({a['reviews']:g})")
        if a["listed_date"]:
            mm = re.match(r"(\d{4})[-/](\d{1,2})", a["listed_date"])
            if mm:
                months = (today_y - int(mm.group(1))) * 12 + (today_m - int(mm.group(2)))
                if not (amin <= months <= amax):
                    reasons.append(f"上架 {months} 个月")
        if reasons:
            inc = False
            asin_warn.append(f"{a['asin'] or '(无ASIN)'}: {'; '.join(reasons)}")
        asin_rows.append({
            "asin": a["asin"], "title": a["title"], "price": a["price"],
            "reviews": a["reviews"], "listed_date": a["listed_date"],
            "mount_type": a["mount_type"], "score": a["score"],
            "included": "Y" if inc else "N",
            "reject_reason": "; ".join(reasons) if reasons else a["reject_reason"],
        })
    included_n = sum(1 for a in asin_rows if a["included"] == "Y")

    # ---------- 05 评分表 ----------
    alt_label = f"bid@ACOS{product['alt_acos']:.0%}"
    score_rows = []
    for s in scored:
        score_rows.append({
            "keyword": s["keyword"], "bucket": s["bucket"],
            "R": s["R"], "D": s["D"], "C": s["C"], "I": s["I"], "K": s["K"],
            "score": f"{s['score']:.2f}",
            "gate_result": s["gate"], "decision": s["decision"],
            "bid_suggest": f"{s['bid']:.2f}" if s["bid"] else "",
            "cpc_at_alt_acos": f"{s['alt_cpc']:.2f}",
            alt_label: f"{s['alt_bid']:.2f}" if s["alt_bid"] else "",
            "note": "; ".join(s["notes"]),
        })

    # ---------- 06 组包 ----------
    groups = build_groups(scored, roots, root_freq)
    gmeta = [group_metrics(g, i, product, affordable_cpc, metrics)
             for i, g in enumerate(groups)]

    # ---------- 断言与统计 ----------
    total = len(scored)
    passed = sum(1 for s in scored if s["decision"] in ("主力", "次级"))
    pass_rate = passed / total if total else 0
    bucket_stat = {b: sum(1 for s in scored if s["bucket"] == b) for b in ("head", "mid", "long")}
    gate_stat = {}
    for s in scored:
        gate_stat[s["gate"]] = gate_stat.get(s["gate"], 0) + 1
    dirty_n = sum(1 for s in scored if s["flags"]["vehicle"])
    def is_neg(s):
        """只有「会带偏流量」的淘汰词才进否定清单。

        未命中词根 = 没定向，不需要否定；G4 投不起 = 相关但贵，留着以后用。
        真正要否的是：合规风险、安装/形态/功能错配、跨品类、配件耗材。
        """
        if s["gate"] == "G2_fail":
            return True
        if s["gate"] != "G1_fail":
            return False
        n = " ".join(s["notes"])
        return not (n.startswith("未命中任何词根") or n.startswith("信息词")
                    or n.startswith("非英文词"))

    negs = [(s["keyword"], s["gate"]) for s in scored if is_neg(s)]

    # ---------- 写文件 ----------
    os.makedirs(args.out, exist_ok=True)
    write_csv(os.path.join(args.out, "01-词根表.csv"), root_rows,
              ["root", "type", "source", "hits", "passed", "note"])
    write_csv(os.path.join(args.out, "02-对标ASIN池.csv"), asin_rows,
              ["asin", "title", "price", "reviews", "listed_date", "mount_type",
               "score", "included", "reject_reason"])
    write_csv(os.path.join(args.out, "03-原始词表.csv"), raw_rows,
              ["keyword", "source", "root", "collected_at", "note"])
    write_csv(os.path.join(args.out, "04-清洗词表.csv"), clean,
              ["keyword", "bucket", "word_count", "matched_roots", "dirty_root",
               "dup_sources", "raw_count"])
    write_csv(os.path.join(args.out, "05-闸门评分表.csv"), score_rows,
              ["keyword", "bucket", "R", "D", "C", "I", "K", "score",
               "gate_result", "decision", "bid_suggest",
               "cpc_at_alt_acos", alt_label, "note"])

    write_plan_md(os.path.join(args.out, "06-投放方案.md"),
                  product, affordable_cpc, groups, gmeta, negs, asin_warn, included_n, args)
    write_summary_md(os.path.join(args.out, "07-结论摘要.md"),
                     product, affordable_cpc, total, passed, pass_rate, bucket_stat,
                     gate_stat, dirty_n, included_n, len(asin_rows), groups, gmeta,
                     root_rows, asin_warn, metrics, args)

    # ---------- 控制台摘要 ----------
    print(f"✓ 可承受 CPC = ${affordable_cpc:.2f}  "
          f"({product['price']} × {product['cvr']:.0%} × {product['target_acos']:.0%})")
    print(f"✓ 原始 {len(raw_rows)} 条 → 去重 {total} 条 → 通过(主力+次级) {passed} 条 "
          f"({pass_rate:.1%})")
    print(f"  分桶 head/mid/long = {bucket_stat['head']}/{bucket_stat['mid']}/{bucket_stat['long']}"
          f"    dirty root = {dirty_n}   对标入选 = {included_n}/{len(asin_rows)}")
    print(f"  闸门结果: " + ", ".join(f"{k}={v}" for k, v in sorted(gate_stat.items())))
    print()
    for g, gm in zip(groups, gmeta):
        print(f"  {gm['name']:<34} {len(g['items'])} 词  {gm['match']}  "
              f"bid ${gm['bid']:.2f}  日预算 ${gm['daily']}  月 ${gm['monthly']}")
    total_daily = sum(g["daily"] for g in gmeta)
    print(f"\n  三组合计日预算 ${total_daily} / 月 ${total_daily * 30}")
    if product["monthly_budget"] and total_daily * 30 > product["monthly_budget"]:
        print(f"  ⚠ 超出月度预算上限 ${product['monthly_budget']:g}，需减组，不是减词")
    print(f"\n  产物目录: {os.path.abspath(args.out)}")

    # Excel 合并工作簿（默认开；--no-xlsx 可关）
    if not getattr(args, "no_xlsx", False):
        export_workbook(args.out, groups=groups, gmeta=gmeta,
                        product=product, affordable_cpc=affordable_cpc)

    # 通过率异常提示
    if not metrics:
        print("  ! 未提供 metrics.csv：D/C 两维走中性分，全部词最高只能到「次级」，"
              "通过率不与「20–30%」比较")
    elif pass_rate > CFG["pass_rate_high"]:
        print(f"  ⚠ 通过率 {pass_rate:.1%} > 40%，闸门可能太松或词表被污染")
    elif pass_rate < CFG["pass_rate_low"]:
        print(f"  ⚠ 通过率 {pass_rate:.1%} < 15%，回查词根表与对标 ASIN")
    if len(raw_rows) < CFG["min_raw_terms"]:
        print(f"  ⚠ 原始词仅 {len(raw_rows)} 条（建议 ≥ {CFG['min_raw_terms']}），三源采词未做透")
    if not asins:
        print("  ! 未提供 asins.csv：跳过对标池校验，结论无法说明「对标是谁」")
    elif included_n < 8:
        print(f"  ⚠ 对标 ASIN 入选 {included_n} 个（建议 8–12），结论置信度下降")
    if len(groups) < 3:
        print(f"  ⚠ 只组出 {len(groups)} 组，通过词不足，考虑放宽 G4 或补词")


def write_plan_md(path, product, affordable_cpc, groups, gmeta, negs, asin_warn, included_n, args):
    L = []
    L.append("# 投放方案（首轮）\n")
    L.append(f"- 产品：{product['name'] or product['asin'] or '(未填)'}")
    L.append(f"- ASIN：{product['asin'] or '(未填)'}")
    L.append(f"- 安装方式：{product['mount'] or '(未填)'}")
    L.append(f"- 定价：${product['price']:.2f}　预估 CVR：{product['cvr']:.1%}　"
             f"目标 ACOS：{product['target_acos']:.0%}")
    alt_cpc = product["price"] * product["cvr"] * product["alt_acos"]
    L.append(f"- **可承受 CPC = ${affordable_cpc:.2f}**（ACOS {product['target_acos']:.0%}）"
             f"　对照：ACOS {product['alt_acos']:.0%} 时 ${alt_cpc:.2f}")
    L.append(f"- 对标 ASIN 入选 {included_n} 个\n")

    L.append("## 一、三组结构\n")
    alt_pct = f"{product['alt_acos']:.0%}"
    L.append(f"| 组 | 词数 | 词根 | 匹配 | bid（ACOS {product['target_acos']:.0%}） | 日预算 "
             f"| bid（ACOS {alt_pct}） | 日预算（{alt_pct}） | 月预算 |")
    L.append("|---|---|---|---|---|---|---|---|---|")
    for g, gm in zip(groups, gmeta):
        alt_bid_s = f"${gm['bid_alt']:.2f}" if gm.get("bid_alt") else "—"
        alt_day_s = f"${gm['daily_alt']}" if gm.get("daily_alt") else "—"
        L.append(f"| {gm['name']} | {len(g['items'])} | {g['label']} | {gm['match']} "
                 f"| ${gm['bid']:.2f} | ${gm['daily']} "
                 f"| {alt_bid_s} | {alt_day_s} | ${gm['monthly']} |")
    tot_d = sum(g["daily"] for g in gmeta)
    tot_alt = sum(g.get("daily_alt", 0) for g in gmeta)
    L.append(f"| **合计** | {sum(len(g['items']) for g in groups)} | — | — | — "
             f"| **${tot_d}** | — | **${tot_alt}** | **${tot_d * 30}** |\n")
    if tot_alt:
        L.append(f"> ACOS {alt_pct} 那两列是**对照值**，不是本轮预算：目标 ACOS 仍是 "
                 f"{product['target_acos']:.0%}，放不放宽由你决定。")
        if tot_alt > tot_d:
            L.append(f"> 放宽到 {alt_pct} 后三组日预算从 ${tot_d} 变成 ${tot_alt}"
                     f"（+${tot_alt - tot_d}），多出来的是**买曝光的钱**，不是利润。\n")
        else:
            L.append(f"> 放宽到 {alt_pct} 后日预算**仍是 ${tot_d}**（三组都已触到 ${CFG['min_group_budget']} 下限），"
                     f"放宽只改变「能不能抢到量」，不加预算。\n")

    L.append("## 二、组内词表\n")
    L.append("> 组 bid 是**基准价**；亚马逊后台可对单词单独设 bid 与匹配方式。"
             "`决策=观察` 的词请按本表「建议 bid」单独压价、并改成词组匹配。\n")
    for g, gm in zip(groups, gmeta):
        L.append(f"### {gm['name']}（{gm['match']}匹配 / bid ${gm['bid']:.2f} / 日预算 ${gm['daily']}）\n")
        L.append("| 词 | 桶 | 分数 | 决策 | 建议 bid | 说明 |")
        L.append("|---|---|---|---|---|---|")
        for s in g["items"]:
            L.append(f"| {s['keyword']} | {s['bucket']} | {s['score']:.2f} | "
                     f"{s['decision']} | ${s['bid']:.2f} | {'; '.join(s['notes']) or '—'} |")
        L.append("")

    L.append("## 三、否定词清单（建活动第一件事）\n")
    if negs:
        L.append("| 词 | 类型 |")
        L.append("|---|---|")
        for kw, g in negs[:40]:
            L.append(f"| {kw} | {'Negative Phrase' if g == 'G2_fail' else 'Negative Exact'} |")
        if len(negs) > 40:
            L.append(f"| …共 {len(negs)} 条，见 05-闸门评分表.csv | — |")
    else:
        L.append("_无。但上线后仍需按 G2 规则持续补竞品品牌词。_")
    L.append("\n> 竞品品牌词/商标词/ASIN 词**严禁**写入 Listing 文案与后台 Search Terms。\n")

    L.append("## 四、上线检查清单\n")
    for item in [
        "三组词根不重叠（同词根拆两组会互相抢流量）",
        "每组 4–6 词，超出的词留在 05 表下次再加",
        "匹配方式按组内决策：主力+次级过半用精准，否则用词组",
        "否定词已全部加上（品牌/商标用 Phrase，其余用 Exact）",
        "竞品品牌词、商标词、ASIN 词不在任何组内",
        "bid 从低起（可承受 CPC × 系数），不要直接抄建议竞价",
        "日预算已按 词数 × 2 点击 × bid 核对",
    ]:
        L.append(f"- [ ] {item}")
    L.append("")

    L.append("## 五、复核节点\n")
    L.append("| 节点 | 看什么 | 动作 |")
    L.append("|---|---|---|")
    L.append("| 第 8 天 | 每组点击 ≥50、订单 ≥1 | 无单组 bid 降 20%，词不删 |")
    L.append("| 第 14 天 | 组级 ACOS vs 目标 ACOS | 超目标 1.5 倍的组停投，预算转给最优组 |")
    L.append("| 第 21 天 | 单词：点击 ≥20 且 0 单 | 该词加 Negative Exact 移出组 |")
    L.append("\n> 之后交 `amazon-ads-by-asin` / `amazon-ads-framework` 做持续调优。\n")

    if asin_warn:
        L.append("## 附：对标 ASIN 剔除记录\n")
        for w in asin_warn:
            L.append(f"- {w}")
        L.append("")

    with open(path, "w", encoding="utf-8") as f:
        f.write("\n".join(L))


def write_summary_md(path, product, affordable_cpc, total, passed, pass_rate,
                     bucket_stat, gate_stat, dirty_n, included_n, asin_total,
                     groups, gmeta, root_rows, asin_warn, metrics, args):
    L = []
    L.append("# 找词结论摘要\n")
    L.append(f"## 一句话\n")
    grouped = sum(len(g["items"]) for g in groups)
    L.append(f"共收 {total} 条去重词，通过 {passed} 条（通过率 {pass_rate:.1%}），"
             f"入组 {grouped} 条（每组上限 {CFG['group_size_max']}，其余留给下一轮），"
             f"共 {len(groups)} 个广告组，预计日预算 ${sum(g['daily'] for g in gmeta)}"
             f"（月 ${sum(g['daily'] for g in gmeta) * 30}）。\n")

    L.append("## 一、关键数字\n")
    L.append(f"- 可承受 CPC：**${affordable_cpc:.2f}** = ${product['price']:.2f} × "
             f"{product['cvr']:.1%} × {product['target_acos']:.0%}")
    alt_cpc2 = product["price"] * product["cvr"] * product["alt_acos"]
    L.append(f"- 对照：ACOS 放到 {product['alt_acos']:.0%} → 可承受 CPC ${alt_cpc2:.2f}"
             f"（+{(alt_cpc2 / affordable_cpc - 1):.0%} 出价空间）" if affordable_cpc else "")
    L.append(f"- 分桶：head {bucket_stat['head']} / mid {bucket_stat['mid']} / long {bucket_stat['long']}")
    L.append(f"- dirty root（车型偏斜，已降级处理）：{dirty_n} 条")
    L.append(f"- 对标 ASIN：入选 {included_n} / 共 {asin_total}")
    L.append(f"- 闸门分布：" + "，".join(f"{k} {v}" for k, v in sorted(gate_stat.items())))
    L.append("")

    L.append("## 二、词根覆盖\n")
    L.append("| 词根 | 类型 | 命中 | 通过 | 提示 |")
    L.append("|---|---|---|---|---|")
    for r in root_rows:
        L.append(f"| {r['root']} | {r['type']} | {r['hits']} | {r['passed']} | {r['note'] or '—'} |")
    L.append("")

    L.append("## 三、风险与偏差\n")
    risks = []
    if pass_rate > CFG["pass_rate_high"]:
        risks.append(f"通过率 {pass_rate:.1%} 偏高，闸门可能太松")
    if pass_rate < CFG["pass_rate_low"]:
        risks.append(f"通过率 {pass_rate:.1%} 偏低，词根或对标 ASIN 可能选错")
    if total and dirty_n / total > 0.15:
        risks.append("车型词占比 >15%，类目可能由车型驱动，需调整词根")
    if asin_total == 0:
        risks.append("未提供对标 ASIN 清单，无法校验词根是否来自同形态竞品")
    elif included_n < 8:
        risks.append(f"对标 ASIN 仅 {included_n} 个，少于 8 个，结论置信度下降")
    if not metrics:
        risks.append("未提供 metrics.csv，D/C 两维按中性分计算，同层区分度下降（全部词最高只到「次级」）")
    if not risks:
        risks.append("无显著偏差")
    for r in risks:
        L.append(f"- {r}")
    L.append("")

    L.append("## 四、假设清单（有推算值时必须核对）\n")
    L.append(f"- 预估 CVR：{product['cvr']:.0%}（来源：{product['raw'].get('cvr_note', '用户提供/类目均值')}）")
    L.append(f"- 目标 ACOS：{product['target_acos']:.0%}")
    if not metrics:
        L.append("- 搜索量与竞价：**缺失**，D/C 用中性分，bid 为可承受 CPC 推算值")
    else:
        miss = [k for k, v in metrics.items() if v.get("cpc_low") is None]
        if miss:
            L.append(f"- 竞价缺失 {len(miss)} 条，其 bid 为推算值")
    L.append("")

    L.append("## 五、下一步\n")
    L.append("1. 按 `06-投放方案.md` 建 3 组，先加否定词")
    L.append("2. 第 8 / 14 / 21 天按复核节点调 bid 与词")
    L.append("3. 把 P1（主力）词表交 `amazon-listing-copy` 检查标题/五点覆盖度")
    L.append("4. 第 21 天后交 `amazon-ads-by-asin` 做持续调优")
    L.append("")
    L.append("---")
    L.append(f"_由 amazon-asin-keyword-research v{VERSION} 生成 · "
             f"terms={os.path.basename(args.terms)} · roots={len(root_rows)}_")

    with open(path, "w", encoding="utf-8") as f:
        f.write("\n".join(L))


# ============================================================
# 自检 / 初始化
# ============================================================

def cmd_self_check(args):
    problems, warns = [], []
    if args.product:
        p = load_product(args.product)
        for k in ("price", "cvr", "target_acos"):
            if not p[k]:
                problems.append(f"product.csv 缺 {k}")
        if not p["mount"]:
            warns.append("product.csv 未填 mount_type，安装方式冲突无法判定")
        if p["price"] and p["cvr"] and p["target_acos"]:
            cpc = p["price"] * p["cvr"] * p["target_acos"]
            print(f"✓ 可承受 CPC = ${cpc:.2f}")
    if args.roots:
        roots = load_roots(args.roots)
        if not (6 <= len(roots) <= 8):
            warns.append(f"词根 {len(roots)} 个，应为 6–8 个")
        names = [r["root"] for r in roots]
        if len(set(names)) != len(names):
            problems.append("roots.txt 有重复词根")
        for r in roots:
            if len(r["tokens"]) > 3:
                warns.append(f"词根过长(>3词): {r['root']}")
            if all(t in STOPWORDS for t in r["tokens"]):
                problems.append(f"词根全是停用词: {r['root']}")
    if args.brands:
        b = load_brands(args.brands)
        if not b:
            warns.append("brands.txt 为空，竞品品牌词无法拦截（G2 会失效）")
        elif len(b) < 3:
            warns.append(f"brands.txt 只有 {len(b)} 个品牌，建议 ≥3")
    if args.terms:
        rows, _ = read_csv_rows(args.terms)
        if len(rows) < CFG["min_raw_terms"]:
            warns.append(f"原始词 {len(rows)} 条，建议 ≥ {CFG['min_raw_terms']}")
        srcs = {pick(r, "source", "unknown") for r in rows}
        if len(srcs) < 3:
            warns.append(f"采词源只有 {sorted(srcs)}，三源应齐全")

    print()
    if problems:
        for p in problems:
            print(f"✗ {p}")
    for w in warns:
        print(f"! {w}")
    if not problems and not warns:
        print("✓ 配置无问题")
    return 1 if problems else 0


def cmd_make_templates(profile_name, out_dir):
    """从类目档反向生成一份可填的输入模板（不再内置任何类目样例）。"""
    prof = PROFILE or {}
    fa = prof.get("form_axis") or {}
    forms = list(dict.fromkeys(
        list((fa.get("aliases") or {}).values()) + list((fa.get("words") or {}).values())))
    form_hint = forms[0] if forms else "<fill from profile>"
    ctx = "|".join(prof.get("context") or [])
    pname = prof.get("profile", "generic")

    os.makedirs(out_dir, exist_ok=True)
    files = {
        "product.csv": [
            ["key", "value"],
            ["asin", "B0XXXXXXXX"],
            ["product_name", "<replace with the real English title>"],
            ["form_value", form_hint],
            ["price", "19.99"],
            ["cvr", "0.08"],
            ["target_acos", "0.30"],
            ["alt_acos", "0.35"],
            ["monthly_budget", ""],
            ["context_words", ctx],
            ["profile", pname],
        ],
        "roots.txt": [["# 一行一个词根，6–8 个；第二个字段 primary/secondary"],
                      ["# 词根必须来自真实英文标题或下拉框，不要自己翻译"],
                      ["<root phrase 1>,primary"],
                      ["<root phrase 2>,primary"],
                      ["<root phrase 3>,secondary"]],
        "raw_terms.csv": [["keyword", "source", "root", "note"],
                          ["<exact keyword from autocomplete>", "dropdown", "<root phrase 1>", ""],
                          ["<keyword from competitor title>", "comp_title", "<root phrase 2>", "拆自 B0YYYYYYYY"]],
        "metrics.csv": [["keyword", "search_volume", "cpc_low", "cpc_high",
                         "same_form_count", "top3_reviews_median", "top3_min_price"],
                        ["<exact keyword>", "45000", "0.62", "1.10", "14", "3200", "15.99"]],
        "asins.csv": [["asin", "title", "price", "reviews", "listed_date",
                       "form_value", "score", "included", "reject_reason"],
                      ["B0YYYYYYYY", "<competitor title>", "19.99", "417", "2025-11",
                       form_hint, "20", "Y", ""]],
        "brands.txt": [["# 一行一个竞品品牌名（单词精确匹配，多词短语匹配）"],
                       ["<competitor brand 1>"], ["<competitor brand 2>"]],
        "titles.txt": [["# 一行一条标题；可用 \"ASIN<TAB>标题\" 格式"],
                       ["<your title>"], ["<competitor title 1>"], ["<competitor title 2>"]],
    }
    for name, lines in files.items():
        path = os.path.join(out_dir, name)
        if os.path.exists(path):
            print(f"  跳过（已存在）: {name}")
            continue
        with open(path, "w", encoding="utf-8-sig", newline="") as f:
            w = csv.writer(f)
            for ln in lines:
                w.writerow(ln)
        print(f"  创建: {name}")

    print(f"✓ 模板已生成于 {os.path.abspath(out_dir)}（类目档：{pname}）")
    if forms:
        print(f"  形态值可选：{', '.join(forms)}")
    print("  下一步：把 <...> 占位符换成真实内容 → --self-check → --build")


def die(msg):
    print(f"✗ {msg}", file=sys.stderr)
    sys.exit(2)


# ============================================================
# Excel 交付：填报表 + 结果工作簿
# ============================================================

def _openpyxl():
    try:
        import openpyxl
        return openpyxl
    except Exception:
        return None


HDR_FILL = "1F3864"      # 表头深蓝
SUB_FILL = "D9E2F3"      # 分区浅蓝
NOTE_FILL = "F2F2F2"     # 说明灰


def _sheet_title(ws, text, ncol, openpyxl):
    ws.merge_cells(start_row=1, start_column=1, end_row=1, end_column=ncol)
    c = ws.cell(row=1, column=1, value=text)
    c.font = openpyxl.styles.Font(bold=True, size=12, color="FFFFFF")
    c.fill = openpyxl.styles.PatternFill("solid", fgColor=HDR_FILL)
    c.alignment = openpyxl.styles.Alignment(vertical="center", horizontal="left", indent=1)
    ws.row_dimensions[1].height = 26


def _header_row(ws, row, cols, openpyxl):
    for i, h in enumerate(cols, start=1):
        c = ws.cell(row=row, column=i, value=h)
        c.font = openpyxl.styles.Font(bold=True, size=10)
        c.fill = openpyxl.styles.PatternFill("solid", fgColor=SUB_FILL)
        c.border = openpyxl.styles.Border(*([openpyxl.styles.Side(style="thin", color="A6A6A6")] * 4))
        c.alignment = openpyxl.styles.Alignment(vertical="center", horizontal="center")
    ws.row_dimensions[row].height = 20


def _fill_row(ws, row, vals, openpyxl, ncol, note_col_from=4):
    for i, v in enumerate(vals, start=1):
        c = ws.cell(row=row, column=i, value=v)
        c.border = openpyxl.styles.Border(*([openpyxl.styles.Side(style="thin", color="BFBFBF")] * 4))
        c.alignment = openpyxl.styles.Alignment(
            vertical="center", wrap_text=(i >= note_col_from))
        if i >= note_col_from:
            c.font = openpyxl.styles.Font(size=9, color="595959")
            c.fill = openpyxl.styles.PatternFill("solid", fgColor=NOTE_FILL)


# 填报表结构：区块 → 行（编号, 字段, 说明, 下拉选项）
FORM_SHEETS = [
    ("① 本品（必填）", "① 本品（必填）　不清楚的写「不知道」，不要留空", [
        ("A1", "ASIN", "10 位，如 B0XXXXXXXX", None),
        ("A2", "英文标题原文", "从 Listing 直接复制，不要翻译", None),
        ("A3", "形态一句话", "一句话说清结构，例：折叠布艺收纳箱，翻盖式，可叠放", None),
        ("A4", "形态轴取值", "本品最接近哪一款结构；可多选写成 A+B。取值见所填小类的类目档", None),
        ("A5", "售价（美元）", "数字，如 24.99", None),
        ("A6", "预估 CVR", "如 12%；不知道写「不知道」", None),
        ("A7", "目标 ACOS", "如 30%", None),
        ("A8", "月度广告预算上限", "美元；没上限写「无」", None),
    ]),
    ("② 词根素材（选填）", "② 词根素材（选填，有就填，能显著提高词根质量）", [
        ("B1", "3 个竞品标题或 ASIN", "标题原文优先；只给 ASIN 也可以", None),
        ("B2", "后台 Search Terms 已埋词", "直接粘贴，不用整理", None),
        ("B3", "你认定的核心卖点词 3–5 个", "例：washable / sticky pad / 360 rotation", None),
        ("C2", "允许我自动找对标 ASIN", "填「是」我才会去查竞品", ["是", "否"]),
    ]),
    ("③ 权限与边界", "③ 数据权限（默认否）与本次边界（必填）", [
        ("D1", "允许用 SIF 反查本品/竞品真实流量词", "会消耗查询额度", ["是", "否"]),
        ("D2", "有第三方反查工具导出", "卖家精灵 / H10 / 领星等", ["有", "无"]),
        ("D3", "采词范围", "默认仅英文", ["仅英文", "含西语", "含车型词"]),
        ("E1", "本次唯一目标", "目标不同，闸门松紧不同", ["冷启动起量", "抢细分长尾", "补词库"]),
        ("E2", "不能碰的词", "品牌词 / 认证词 / 竞品词", None),
        ("E3", "输出给谁看", "决定摘要详细程度", ["自己投", "给上级批预算"]),
        ("F1", "场景词（用 | 分隔）", "不填则取类目档里的默认场景词", None),
        ("F3", "单价 / 毛利", "只影响预算提醒，不影响 bid", None),
    ]),
]


def make_form(path):
    """生成 Excel 版《输入填报表》。"""
    openpyxl = _openpyxl()
    if openpyxl is None:
        die("导出 Excel 需要 openpyxl（WorkBuddy 自带 python 已安装）")

    from openpyxl.styles import Alignment, Font
    from openpyxl.worksheet.datavalidation import DataValidation

    wb = openpyxl.Workbook()
    wb.remove(wb.active)

    for idx, (title, subtitle, rows) in enumerate(FORM_SHEETS):
        ws = wb.create_sheet(title)
        if idx == 0:
            rows = [("A0", "小类名称", "填后台看到的小类名（中英文都行）；我会据此选或新建类目档", None)] + list(rows)
            # A4 形态值：按已加载的类目档生成下拉（中文别名优先）
            fa = (PROFILE or {}).get("form_axis") or {}
            opts = list(dict.fromkeys(
                list((fa.get("aliases") or {}).keys()) + list((fa.get("words") or {}).values())))
            if opts:
                rows = [(c, f, ("可多选，写成 A+B" if c == "A4" else n), opts if c == "A4" else o)
                        for (c, f, n, o) in rows]
        _sheet_title(ws, title, 4, openpyxl)
        ws.cell(row=2, column=1, value=subtitle).font = Font(size=9, italic=True, color="7F7F7F")
        ws.merge_cells(start_row=2, start_column=1, end_row=2, end_column=4)
        _header_row(ws, 3, ["编号", "字段", "你的填写（在这里输入）", "说明 / 示例"], openpyxl)

        r = 4
        for code, field, note, options in rows:
            _fill_row(ws, r, [code, field, "", note], openpyxl, 4)
            # C 列 = 输入区，浅黄底提示「就填这里」
            ic = ws.cell(row=r, column=3)
            ic.fill = openpyxl.styles.PatternFill("solid", fgColor="FFF2CC")
            ic.font = Font(bold=True, size=10)
            ic.alignment = Alignment(vertical="center", horizontal="left", indent=1)
            if options:
                dv = DataValidation(type="list", formula1='"' + ",".join(options) + '"',
                                    allow_blank=True, showDropDown=False)
                dv.promptTitle = code
                dv.prompt = " / ".join(options)
                ws.add_data_validation(dv)
                dv.add(f"C{r}")
            ws.row_dimensions[r].height = 30
            r += 1

        ws.column_dimensions["A"].width = 7
        ws.column_dimensions["B"].width = 30
        ws.column_dimensions["C"].width = 38
        ws.column_dimensions["D"].width = 46
        ws.freeze_panes = "A4"

    # ④ 候选对标ASIN
    ws = wb.create_sheet("④ 候选对标ASIN（选填）")
    _sheet_title(ws, "④ 候选对标 ASIN（选填，一行一个；我会按安装方式/价格/评论/上架月筛）", 5, openpyxl)
    _header_row(ws, 2, ["ASIN", "价格 $", "评论数", "上架月份", "安装方式"], openpyxl)
    dv_m = DataValidation(type="list", formula1='"吸盘,出风口,粘胶,仪表台,杯架,磁吸,后视镜,遮阳板"',
                          allow_blank=True, showDropDown=False)
    ws.add_data_validation(dv_m)
    for r in range(3, 23):
        for c in range(1, 6):
            cell = ws.cell(row=r, column=c)
            cell.border = openpyxl.styles.Border(*([openpyxl.styles.Side(style="thin", color="D9D9D9")] * 4))
        dv_m.add(f"E{r}")
    for col, w in (("A", 15), ("B", 11), ("C", 11), ("D", 13), ("E", 13)):
        ws.column_dimensions[col].width = w
    ws.freeze_panes = "A3"

    # ⑤ 候选词
    ws = wb.create_sheet("⑤ 候选词（选填）")
    _sheet_title(ws, "⑤ 已有候选词（选填，粘进来我直接跳过采词，从去重开始）", 4, openpyxl)
    _header_row(ws, 2, ["keyword", "source", "root", "note"], openpyxl)
    dv_s = DataValidation(type="list", formula1='"dropdown,related,also_viewed,sif,comp_title"',
                          allow_blank=True, showDropDown=False)
    ws.add_data_validation(dv_s)
    for r in range(3, 63):
        for c in range(1, 5):
            ws.cell(row=r, column=c).border = openpyxl.styles.Border(
                *([openpyxl.styles.Side(style="thin", color="D9D9D9")] * 4))
        dv_s.add(f"B{r}")
    for col, w in (("A", 46), ("B", 15), ("C", 26), ("D", 34)):
        ws.column_dimensions[col].width = w
    ws.freeze_panes = "A3"

    # ⑥ 示例
    ws = wb.create_sheet("⑥ 示例（照这样填）")
    _sheet_title(ws, "⑥ 示例：照这样填（虚构品类，仅示范格式）", 3, openpyxl)
    _header_row(ws, 2, ["字段", "示例填写", "备注"], openpyxl)
    demo = [
        ("A0 小类名称", "Storage Bins & Boxes", "填后台小类名，不用管档"),
        ("A1 ASIN", "B0XXXXXXXX", "10 位"),
        ("A2 标题", "Foldable Storage Bin with Lid, Collapsible Fabric Organizer for Closet", "英文原文"),
        ("A3 形态", "折叠布艺收纳箱，翻盖式，可叠放", "一句话说清结构"),
        ("A4 形态", "翻盖+折叠", "可多选，取值看类目档"),
        ("A5 售价", "24.99", "美元数字"),
        ("A6 预估 CVR", "12%", "不知道就写不知道"),
        ("A7 目标 ACOS", "30%", "自己定的线"),
        ("A8 月预算", "500", "没上限写无"),
        ("E1 目标", "冷启动起量", "三选一"),
        ("E3 给谁看", "自己投", "二选一"),
    ]
    r = 3
    for a, b, c in demo:
        _fill_row(ws, r, [a, b, c], openpyxl, 3, note_col_from=3)
        r += 1
    for col, w in (("A", 18), ("B", 62), ("C", 26)):
        ws.column_dimensions[col].width = w

    wb.save(path)
    print(f"✓ Excel 填报表已生成：{os.path.abspath(path)}")
    print("  用法：填 ① ② ③（④⑤ 选填）→ 保存 → 把文件发回来")


def _xl_val(s):
    """CSV 里的数字用真数字写进 Excel（否则 1174.0 会显示成文本）。"""
    t = (s or "").strip()
    if not t:
        return ""
    if re.fullmatch(r"-?\d+\.0+", t):
        return int(float(t))
    if re.fullmatch(r"-?\d+(\.\d+)?", t) and not re.match(r"^-?0\d", t):
        return float(t) if "." in t else int(t)
    return s


DECISION_FILL = {"主力": "E2EFDA", "次级": "DDEBF7", "观察": "FFF2CC", "淘汰": "F2F2F2"}
GATE_FILL = {"G1_fail": "FCE4D6", "G2_fail": "FFD7D7", "G3_fail": "FCE4D6",
             "G4_fail": "FCE4D6"}


def export_workbook(out_dir, path=None, groups=None, gmeta=None,
                    product=None, affordable_cpc=None):
    """把 01–05 的 CSV 与 06/07 的 Markdown 合并成一个 Excel 工作簿。"""
    openpyxl = _openpyxl()
    if openpyxl is None:
        print("! 未安装 openpyxl，跳过 Excel 导出（CSV/MD 仍已生成）")
        return None

    from openpyxl.styles import Alignment, Font, PatternFill, Border, Side

    path = path or os.path.join(out_dir, "找词结果.xlsx")
    wb = openpyxl.Workbook()
    wb.remove(wb.active)

    # ---- 方案速览（真表格，建广告时看这张） ----
    if groups and gmeta:
        ws = wb.create_sheet("方案速览")
        _sheet_title(ws, "三组投放方案（首轮）", 7, openpyxl)
        if product:
            info = (f"ASIN {product.get('asin','')}　定价 ${product.get('price',0):.2f}　"
                    f"CVR {product.get('cvr',0):.1%}　目标ACOS {product.get('target_acos',0):.0%}　"
                    f"可承受CPC ${affordable_cpc or 0:.2f}")
            c = ws.cell(row=2, column=1, value=info)
            c.font = Font(size=9, italic=True, color="404040")
            ws.merge_cells(start_row=2, start_column=1, end_row=2, end_column=7)
        alt_pct_x = f"{product.get('alt_acos',0):.0%}" if product.get('alt_acos') else "备选"
        _header_row(ws, 4, ["组别", "词数", "词根", "匹配",
                            f"组 bid (ACOS {product.get('target_acos',0):.0%})",
                            "日预算", f"bid (ACOS {alt_pct_x})", "月预算"], openpyxl)
        r = 5
        for g, gm in zip(groups, gmeta):
            _fill_row(ws, r, [gm["name"], len(g["items"]), g["label"], gm["match"],
                              gm["bid"], gm["daily"], gm.get("bid_alt") or "",
                              gm["monthly"]], openpyxl, 8, note_col_from=9)
            for j in range(1, 9):
                ws.cell(row=r, column=j).fill = PatternFill("solid", fgColor="FFFFFF")
            for j, fmt in ((5, '"$"#,##0.00'), (6, '"$"#,##0'),
                           (7, '"$"#,##0.00'), (8, '"$"#,##0')):
                ws.cell(row=r, column=j).number_format = fmt
            r += 1
        tot = sum(g["daily"] for g in gmeta)
        _fill_row(ws, r, ["合计", sum(len(g["items"]) for g in groups), "—", "—", "—",
                          tot, "—", tot * 30], openpyxl, 8, note_col_from=9)
        for j in range(1, 9):
            ws.cell(row=r, column=j).fill = PatternFill("solid", fgColor=SUB_FILL)
            ws.cell(row=r, column=j).font = Font(bold=True, size=10)
        for j, fmt in ((6, '"$"#,##0'), (8, '"$"#,##0')):
            ws.cell(row=r, column=j).number_format = fmt

        r += 2
        c = ws.cell(row=r, column=1, value="组内词明细（观察词请按「建议 bid」单独压价并改词组匹配）")
        c.font = Font(bold=True, size=10, color=HDR_FILL)
        r += 1
        _header_row(ws, r, ["组别", "关键词", "桶", "分数", "决策", "建议 bid",
                            f"bid (ACOS {alt_pct_x})", "说明"], openpyxl)
        r += 1
        for g, gm in zip(groups, gmeta):
            for s in g["items"]:
                _fill_row(ws, r, [gm["name"], s["keyword"], s["bucket"], s["score"],
                                  s["decision"], s["bid"] or "",
                                  s.get("alt_bid") or "", "; ".join(s["notes"])],
                          openpyxl, 8, note_col_from=8)
                dc = ws.cell(row=r, column=5)
                if s["decision"] in DECISION_FILL:
                    dc.fill = PatternFill("solid", fgColor=DECISION_FILL[s["decision"]])
                ws.cell(row=r, column=8).fill = PatternFill("solid", fgColor="FFFFFF")
                ws.cell(row=r, column=6).number_format = '"$"#,##0.00'
                ws.cell(row=r, column=7).number_format = '"$"#,##0.00'
                ws.cell(row=r, column=4).number_format = "0.00"
                r += 1
        for col, w in (("A", 30), ("B", 40), ("C", 8), ("D", 8), ("E", 11),
                       ("F", 10), ("G", 10), ("H", 52)):
            ws.column_dimensions[col].width = w
        ws.freeze_panes = "A5"

    plan = [
        ("07-结论摘要.md", "摘要"),
        ("06-投放方案.md", "投放方案"),
        ("05-闸门评分表.csv", "评分表"),
        ("04-清洗词表.csv", "清洗词表"),
        ("03-原始词表.csv", "原始词表"),
        ("02-对标ASIN池.csv", "对标ASIN池"),
        ("01-词根表.csv", "词根表"),
    ]
    thin = Side(style="thin", color="BFBFBF")
    for fname, sheet_name in plan:
        p = os.path.join(out_dir, fname)
        if not os.path.exists(p):
            continue
        ws = wb.create_sheet(sheet_name)
        if fname.endswith(".csv"):
            rows, headers = read_csv_rows(p)
            real_headers = headers
            # 用第一行原文做表头，保住大小写与中文
            with open(p, "r", encoding="utf-8-sig", newline="") as f:
                first = next(csv.reader(f), [])
            _sheet_title(ws, f"{fname}　{len(rows)} 行", max(1, len(first)), openpyxl)
            _header_row(ws, 2, first, openpyxl)
            dec_col = None
            gate_col = None
            for j, h in enumerate(real_headers, start=1):
                if h == "decision":
                    dec_col = j
                if h == "gate_result":
                    gate_col = j
            for i, r in enumerate(rows, start=3):
                for j, h in enumerate(real_headers, start=1):
                    c = ws.cell(row=i, column=j, value=_xl_val(r.get(h, "")))
                    c.border = Border(thin, thin, thin, thin)
                    c.alignment = Alignment(vertical="center", wrap_text=False)
                    c.font = Font(size=9)
                    if j == dec_col and str(r.get(h, "")) in DECISION_FILL:
                        c.fill = PatternFill("solid", fgColor=DECISION_FILL[str(r.get(h, ""))])
                    if j == gate_col and str(r.get(h, "")) in GATE_FILL:
                        c.fill = PatternFill("solid", fgColor=GATE_FILL[str(r.get(h, ""))])
            for j, h in enumerate(real_headers, start=1):
                width = max(10, min(46, int(len(str(h)) * 2.2) + 6))
                ws.column_dimensions[openpyxl.utils.get_column_letter(j)].width = width
            ws.freeze_panes = "A3"
            ws.auto_filter.ref = f"A2:{openpyxl.utils.get_column_letter(max(1, len(first)))}{max(2, len(rows) + 2)}"
        else:
            with open(p, "r", encoding="utf-8") as f:
                lines = f.read().splitlines()
            _sheet_title(ws, sheet_name, 2, openpyxl)
            for i, line in enumerate(lines, start=2):
                c = ws.cell(row=i, column=1, value=line)
                c.font = Font(size=10, bold=line.startswith("#"),
                              color=HDR_FILL if line.startswith("#") else "000000")
                c.alignment = Alignment(vertical="top", wrap_text=False)
            ws.column_dimensions["A"].width = 118
            ws.sheet_view.showGridLines = False

    wb.save(path)
    print(f"✓ Excel 结果工作簿：{os.path.abspath(path)}（{len(wb.sheetnames)} 个工作表）")
    return path



# ============================================================
# CLI
# ============================================================

def main():
    ap = argparse.ArgumentParser(
        description="亚马逊新品 ASIN 找词引擎 —— 去重/分桶/闸门/打分/组包")
    ap.add_argument("--terms", help="raw_terms.csv 路径")
    ap.add_argument("--roots", help="roots.txt 路径")
    ap.add_argument("--product", help="product.csv 路径")
    ap.add_argument("--metrics", help="metrics.csv 路径（可选）")
    ap.add_argument("--asins", help="asins.csv 路径（可选）")
    ap.add_argument("--brands", help="brands.txt 路径（可选但强烈建议）")
    ap.add_argument("--relax-asins", action="store_true",
                    help="对标池凑不满时放宽一档：价格±40%% / 评论 50–3000 / 上架 4–24 月")
    ap.add_argument("--out", default="kw_out", help="输出目录，默认 kw_out/")
    ap.add_argument("--no-xlsx", action="store_true", help="不导出 Excel 合并工作簿")
    ap.add_argument("--make-form", action="store_true", help="生成 Excel 版《输入填报表》")
    ap.add_argument("--form", default="输入填报表.xlsx", help="填报表输出路径，默认当前目录")
    ap.add_argument("--build", action="store_true", help="执行完整流程")
    ap.add_argument("--discover-roots", action="store_true", help="从标题发现词根候选")
    ap.add_argument("--titles", help="titles.txt 路径（配合 --discover-roots）")
    ap.add_argument("--self-check", action="store_true", help="只做配置体检")
    ap.add_argument("--make-templates", action="store_true",
                    help="按类目档反向生成输入模板（product/roots/raw_terms/...）")
    ap.add_argument("--profile", default="",
                    help="类目档：profiles/ 下的名字或 json 路径；缺省 generic")
    ap.add_argument("--list-profiles", action="store_true", help="列出可用类目档")
    ap.add_argument("--version", action="store_true", help="打印版本")
    args = ap.parse_args()

    if args.list_profiles:
        for n in list_profiles():
            try:
                p = load_profile_dict(os.path.join(PROFILE_DIR, n + ".json"))
                cat = "、".join(p.get("category") or []) or "—"
                print(f"  {n:<26} {p.get('label', '')}")
                print(f"  {'':<26} 小类：{cat}")
            except Exception:
                print(f"  {n:<26} (读取失败)")
        return 0

    apply_profile(args.profile)

    if args.version:
        print(f"amazon-asin-keyword-research v{VERSION}")
        return 0

    if args.make_templates:
        cmd_make_templates(args.profile, args.out)
        return 0

    if args.make_form:
        make_form(args.form)
        return 0

    if args.discover_roots:
        if not args.titles:
            die("--discover-roots 需要 --titles")
        cmd_discover_roots(args.titles, args.out)
        return 0

    if args.self_check:
        return cmd_self_check(args)

    if args.build:
        for req in ("terms", "roots", "product"):
            if not getattr(args, req):
                die(f"--build 需要 --{req}")
        cmd_build(args)
        return 0

    ap.print_help()
    return 0


if __name__ == "__main__":
    sys.exit(main())
