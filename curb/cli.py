#!/usr/bin/env python3
# -*- coding: utf-8 -*-
"""Curb Harness CLI

命令：
    curb init [目录]            初始化一个 Curb 项目骨架
    curb check <路径...>        静态检查：措辞 / 引用 / ID / 编号 / 术语，并估算 DEL
    curb gate <g0..g4>          执行门禁，返回退出码
    curb trace <src> <docs>     生成追溯矩阵，检查双向覆盖
    curb score <文件>           只给一份文档打 DEL 分

只依赖 Python 标准库。Python 3.9+。
"""

from __future__ import annotations

import argparse
import json
import re
import sys
from dataclasses import dataclass, field
from pathlib import Path

# Windows 控制台默认 GBK，强制 UTF-8 以免中文/符号输出崩溃
for _stream in (sys.stdout, sys.stderr):
    try:
        _stream.reconfigure(encoding="utf-8", errors="replace")
    except (AttributeError, ValueError):
        pass

# ----------------------------------------------------------------------------
# 常量
# ----------------------------------------------------------------------------

#: 不可判定措辞（出现即扣分，出现在规格正文即告警）
VAGUE_TERMS = [
    # 中文
    "适当", "酌情", "根据需要", "视情况", "必要时", "原则上",
    "尽量", "尽可能", "较好地", "友好", "完善", "合理", "大概",
    "等等", "以及其他类似", "通常", "一般来说", "灵活处理", "按常规",
    "体验好", "性能优", "足够快", "比较简单", "类似地",
    # 日文（翻译残留 / 原始文档）
    "適当", "適切", "必要に応じて", "など", "基本的に", "原則",
    "可能な限り", "柔軟に", "概ね", "等々",
]

#: 已知 ID 形态（用于采集与引用校验）
ID_PATTERNS = [
    r"[A-Z]{2,4}\d{6}[A-Z]\d{2,3}",            # GOR100010M10 / MOR100010A001
    r"[A-Z]{2,4}\d{6}",                        # FOR100010
    r"(?:T|M|S|W)\d{4}_[A-Z0-9_]{2,}",          # T2010_HATCHU_HEADER
    r"SC-[A-Z]{2,6}-\d{3,}",                   # SC-ORD-014
    r"MSG-[A-Z]{2,6}-\d{3,}",                  # MSG-ORD-001
    r"CHG-\d{3,}",                             # CHG-014
]
ID_RE = re.compile("|".join("(?:%s)" % p for p in ID_PATTERNS))

#: 显式引用语法 [[ID]] 或 [[ID#小节]]
REF_RE = re.compile(r"\[\[([^\]\|#]+)(?:#[^\]]*)?\]\]")

#: 隐式引用（日式交叉引用，需人工确认）
SOFT_REF_RE = re.compile(r"\(\d+(?:-\d+)?\)[^\n]{0,20}?No\.\s*\d+")

#: 编号步骤 (1) (2) ... —— 全局有效
#: 编号步骤 (1) (2) ... —— 允许前面带列表符号，如「- (1) ...」
STEP_RE = re.compile(r"^\s*(?:[-*+]\s+)?[\(（](\d+)[\)）]\s+")
#: markdown 有序列表步骤 1. 2. —— 只在流程/事件类章节里算，避免把参考列表当步骤
LIST_STEP_RE = re.compile(r"^ {0,4}(\d{1,2})[.．、)]\s+\S")
#: 章节标题里出现这些词，才把有序列表当作「处理流程」
PROC_HEADING_RE = re.compile(r"流程|フロー|事件|步骤|手順|处理|処理|校验|チェック|连动|連動|判断")
TRACE_RE = re.compile(r"Curb-Trace:\s*([^\n]+)")

EXCLUDE_DIRS = {".git", "node_modules", "dist", "build", "__pycache__", ".venv", "archive"}


# ----------------------------------------------------------------------------
# 数据结构
# ----------------------------------------------------------------------------

@dataclass
class Finding:
    path: str
    line: int
    level: str      # ERROR / WARN / INFO
    code: str
    message: str

    def fmt(self) -> str:
        mark = {"ERROR": "✗", "WARN": "!", "INFO": "·"}.get(self.level, "?")
        return "%s [%s] %s:%d  %s" % (mark, self.code, self.path, self.line, self.message)


@dataclass
class DocStat:
    path: str
    lines: int = 0
    steps: int = 0
    refs: int = 0
    refs_named: int = 0
    soft_refs: int = 0
    vague: int = 0
    ids: int = 0
    findings: list = field(default_factory=list)


#: 判断某个 ID 出现在该行，是「定义」还是「提及」
def is_definition(stripped: str, ident: str) -> bool:
    """定义 = 位于标题行，或位于表格行的第一列。其余一律视为提及。"""
    if stripped.startswith("#"):
        return True
    if stripped.startswith("|"):
        first_cell = stripped.lstrip("|").split("|")[0].strip().strip("`* ")
        return first_cell == ident
    return False


# ----------------------------------------------------------------------------
# 文件收集
# ----------------------------------------------------------------------------

def iter_markdown(paths):
    for raw in paths:
        p = Path(raw)
        if p.is_file():
            yield p
        elif p.is_dir():
            for f in sorted(p.rglob("*.md")):
                if any(part in EXCLUDE_DIRS for part in f.parts):
                    continue
                yield f


# ----------------------------------------------------------------------------
# 单文件检查
# ----------------------------------------------------------------------------

def check_file(path: Path, id_index: dict | None = None) -> DocStat:
    stat = DocStat(path=str(path))
    try:
        text = path.read_text(encoding="utf-8")
    except UnicodeDecodeError:
        stat.findings.append(Finding(str(path), 0, "ERROR", "E-ENC", "文件不是 UTF-8 编码"))
        return stat
    except OSError as exc:
        stat.findings.append(Finding(str(path), 0, "ERROR", "E-IO", str(exc)))
        return stat

    lines = text.splitlines()
    stat.lines = len(lines)

    seen_ids: dict[str, int] = {}
    step_seq: list[tuple[int, int]] = []   # (line_no, step_no)
    table_ok = False
    in_code = False
    cur_heading = ""

    for i, line in enumerate(lines, 1):
        stripped = line.strip()

        # --- 代码块开关：块内一律不检查 ---
        if stripped.startswith("```") or stripped.startswith("~~~"):
            in_code = not in_code
            continue

        # --- 不可判定措辞（跳过代码块、表格、引用块） ---
        if not in_code and not stripped.startswith(("|", ">")):
            for term in VAGUE_TERMS:
                if term in line:
                    stat.vague += 1
                    stat.findings.append(
                        Finding(str(path), i, "WARN", "W-VAGUE",
                                "不可判定措辞「%s」——请还原为阈值或记入课题一览" % term))
                    break

        # --- ID 采集：「定义」与「提及」分开处理 ---
        for m in ID_RE.finditer(line):
            ident = m.group(0)
            if is_definition(stripped, ident):
                stat.ids += 1
                if ident in seen_ids and seen_ids[ident] != i:
                    stat.findings.append(
                        Finding(str(path), i, "ERROR", "E-DUPID",
                                "ID 重复定义：%s（首次出现在第 %d 行）" % (ident, seen_ids[ident])))
                else:
                    seen_ids.setdefault(ident, i)
            else:
                stat.refs_named += 1

        # --- 显式引用 ---
        for m in REF_RE.finditer(line):
            stat.refs += 1
            target = m.group(1).strip()
            if id_index is not None and target not in id_index:
                stat.findings.append(
                    Finding(str(path), i, "ERROR", "E-XREF",
                            "引用目标不存在：[[%s]]" % target))

        # --- 隐式引用（提示人工确认） ---
        for _ in SOFT_REF_RE.finditer(line):
            stat.soft_refs += 1
            stat.findings.append(
                Finding(str(path), i, "INFO", "I-SOFTREF",
                        "隐式交叉引用，无法自动校验；建议改写为 [[ID#小节]]"))

        # --- 步骤编号 ---
        if stripped.startswith("#"):
            cur_heading = stripped
        m = STEP_RE.match(line)
        if not m and not in_code and PROC_HEADING_RE.search(cur_heading) \
                and not stripped.startswith(("|", ">")):
            m = LIST_STEP_RE.match(line)
        if m:
            step_seq.append((i, int(m.group(1))))
            stat.steps += 1

        if line.strip().startswith("|"):
            table_ok = True

    # --- 编号连续性 ---
    prev = None
    for line_no, num in step_seq:
        if prev is not None and num != prev + 1 and num != 1:
            stat.findings.append(
                Finding(str(path), line_no, "WARN", "W-NUMGAP",
                        "步骤编号跳号：%d → %d" % (prev, num)))
        prev = num

    # --- 结构完整性（只对规格/设计类文档强制） ---
    name = str(path).replace("\\", "/")
    is_spec = ("design/" in name or "规格书" in name or "仕様書" in name
               or "定义书" in name or "定義書" in name)
    if is_spec:
        if "变更履历" not in text and "変更履歴" not in text:
            stat.findings.append(Finding(str(path), 0, "WARN", "W-HIST", "缺少「变更履历」章节"))
        if "课题" not in text and "課題" not in text:
            stat.findings.append(Finding(str(path), 0, "WARN", "W-ISSUE",
                                         "缺少「课题一览」章节——未定义事项将无处登记"))
    if not table_ok:
        stat.findings.append(Finding(str(path), 0, "INFO", "I-NOTABLE", "文档中没有表格"))

    return stat


# ----------------------------------------------------------------------------
# DEL 评分
# ----------------------------------------------------------------------------

def score_doc(stat: DocStat, text: str) -> dict:
    """按 12 项打分卡给出 DEL 估算。仅覆盖可自动判定的部分。"""
    items = []
    errors = sum(1 for f in stat.findings if f.level == "ERROR")
    warns = sum(1 for f in stat.findings if f.level == "WARN")

    def add(name, score, note=""):
        items.append({"item": name, "score": score, "note": note})

    add("1 目的与范围明确", 5 if ("范围" in text and ("不做" in text or "范围外" in text)) else 2)
    add("2 术语一致性", 5 if stat.vague == 0 else max(0, 5 - stat.vague))
    add("3 每条可写成会失败的测试", 20 if stat.vague == 0 else (10 if stat.vague <= 3 else 0),
        "不可判定措辞 %d 处" % stat.vague)
    add("4 处理流程编号到步", 10 if stat.steps >= 3 else (5 if stat.steps >= 1 else 0),
        "检出编号步骤 %d 个" % stat.steps)
    add("5 异常分支独立定义", 10 if re.search(r"\((\d+)-\d+\)|异常|例外|【异常】", text) else 0)
    add("6 数据访问逐条定义", 10 if re.search(r"\b(?:T|M|S)\d{4}_[A-Z0-9_]+", text) else 0)
    add("7 界面/接口逐格定义", 10 if stat.lines > 60 else 5, "文档规模 %d 行" % stat.lines)
    add("8 交叉引用闭合", 10 if errors == 0 else max(0, 10 - errors * 3), "引用 %d 处" % stat.refs)
    add("9 后置条件与副作用", 5 if ("后置条件" in text or "副作用" in text) else 0)
    add("10 可追溯标记", 5 if stat.ids >= 3 else 0, "ID %d 个" % stat.ids)
    add("11 无不可判定措辞", 5 if stat.vague == 0 else 0)
    add("12 验收场景或可执行校验", 5 if re.search(r"Given|假定|验收|断言", text) else 0)

    total = sum(i["score"] for i in items)
    # 硬约束：不可判定 → 封顶 69
    capped = stat.vague > 0
    if capped:
        total = min(total, 69)

    if total >= 98:
        delv = 5
    elif total >= 90:
        delv = 4
    elif total >= 70:
        delv = 3
    elif total >= 40:
        delv = 2
    elif total >= 20:
        delv = 1
    else:
        delv = 0

    return {
        "path": stat.path,
        "lines": stat.lines,
        "score": total,
        "del": delv,
        "capped_by_decidability": capped,
        "items": items,
        "errors": errors,
        "warns": warns,
        "infos": len(stat.findings) - errors - warns,
    }


# ----------------------------------------------------------------------------
# 追溯
# ----------------------------------------------------------------------------

# 文档自身的 ID 声明行，例如 | 文档ID | GOR100010M10 |
DOC_DECL_RE = re.compile(
    r"^\|\s*(?:文档ID|文書ID|文檔ID|画面ID|機能ID|帳票ID|帐票ID|"
    r"バッチID|批处理ID|表ID|接口ID|条目ID)\s*\|\s*`?([A-Za-z][A-Za-z0-9_\-]{3,})`?\s*\|",
    re.M)

HEADING_RE = re.compile(r"^(#{1,6})\s+(.*\S)\s*$")
NUM_SEC_RE = re.compile(r"^(\d+(?:\.\d+)*)\.?(?:\s|$)")
NO_SEC_RE = re.compile(r"^(No\.\d+)\.?(?:\s|$)")
ENTRY_RE = re.compile(r"^([A-Za-z][A-Za-z0-9_\-]*)/(\d+(?:\.(?:No\.\d+|\d+))*(?:-\d+)?)$")


def _doc_own_id(path: Path, text: str) -> str:
    """文档自身 ID：优先声明行，其次文件名里的 ID 形态。"""
    m = DOC_DECL_RE.search(text)
    if m:
        return m.group(1)
    for cand in ID_RE.finditer(path.stem):
        return cand.group(0)
    return path.stem


def _collect_entries(doc_paths) -> tuple:
    """返回 (declared, headings)。

    declared —— 「追溯索引」表格里声明的、需要被实现的条目（正向口径，严）
    headings —— 文档里所有带编号的章节（反向口径，宽：代码指向的条目只要存在即可）
    """
    declared, headings = {}, {}
    for f in iter_markdown(doc_paths):
        try:
            text = f.read_text(encoding="utf-8")
        except (UnicodeDecodeError, OSError):
            continue
        doc_id = _doc_own_id(f, text)
        top = None
        in_trace_table = False
        for i, line in enumerate(text.splitlines(), 1):
            stripped = line.strip()

            hm = HEADING_RE.match(stripped)
            if hm:
                body = hm.group(2)
                in_trace_table = "追溯索引" in body or "トレーサビリティ" in body
                nm = NUM_SEC_RE.match(body)
                if nm:
                    sec = nm.group(1)
                    if "." not in sec:
                        top = sec
                    headings.setdefault("%s/%s" % (doc_id, sec), (str(f), i))
                    continue
                nom = NO_SEC_RE.match(body)
                if nom and top:
                    headings.setdefault("%s/%s.%s" % (doc_id, top, nom.group(1)), (str(f), i))
                continue

            if in_trace_table and stripped.startswith("|"):
                cells = [c.strip().strip("`* ") for c in stripped.strip("|").split("|")]
                if not cells:
                    continue
                em = ENTRY_RE.match(cells[0])
                if em:
                    declared.setdefault("%s/%s" % (em.group(1), em.group(2)), (str(f), i))
    return declared, headings


def collect_code_traces(paths) -> dict:
    traces = {}
    for raw in paths:
        root = Path(raw)
        files = [root] if root.is_file() else [
            p for p in root.rglob("*")
            if p.is_file() and p.suffix in {".ts", ".tsx", ".js", ".jsx", ".py", ".java",
                                            ".cs", ".go", ".rs", ".vue", ".sql", ".kt"}
            and not any(part in EXCLUDE_DIRS for part in p.parts)
        ]
        for f in files:
            try:
                text = f.read_text(encoding="utf-8", errors="replace")
            except OSError:
                continue
            for i, line in enumerate(text.splitlines(), 1):
                m = TRACE_RE.search(line)
                if not m:
                    continue
                for ref in re.split(r"[,，\s]+", m.group(1).strip()):
                    ref = ref.strip("`*()（）[]")
                    if ENTRY_RE.match(ref):
                        traces.setdefault(ref, []).append((str(f), i))
    return traces


def _split_entry(ref: str):
    m = ENTRY_RE.match(ref)
    if not m:
        return None, None
    doc, sec = m.group(1), m.group(2)
    # 允许「/5.1-5」这类行级后缀：归并到所在小节
    sec = re.sub(r"-\d+$", "", sec)
    return doc, sec


def _matches(a: str, b: str) -> bool:
    """a 与 b 是同一节或互为祖先。"""
    return a == b or a.startswith(b + ".") or b.startswith(a + ".")


def build_trace_report(doc_paths, code_paths) -> dict:
    declared, headings = _collect_entries(doc_paths)
    traces = collect_code_traces(code_paths)

    exist = dict(headings)
    exist.update(declared)

    # 正向：声明的条目必须被某个代码标记覆盖（标记可以是条目本身或其上级小节）
    orphan_docs = []
    covered = 0
    for entry, loc in sorted(declared.items()):
        doc, sec = _split_entry(entry)
        hit = False
        for ref in traces:
            rdoc, rsec = _split_entry(ref)
            if rdoc == doc and _matches(rsec, sec):
                hit = True
                break
        if hit:
            covered += 1
        else:
            orphan_docs.append(entry)

    # 反向：代码标记必须指向文档里真实存在的条目
    orphan_code = []
    for ref in sorted(traces):
        doc, sec = _split_entry(ref)
        ok = False
        for entry in exist:
            edoc, esec = _split_entry(entry)
            if edoc == doc and _matches(esec, sec):
                ok = True
                break
        if not ok:
            orphan_code.append(ref)

    total = max(len(declared), 1)
    return {
        "doc_entries": len(declared),
        "code_refs": len(traces),
        "covered": covered,
        "doc_coverage": round(covered / total * 100, 1) if declared else 0.0,
        "reverse_coverage": round(
            (1 - len(orphan_code) / max(len(traces), 1)) * 100, 1) if traces else 0.0,
        "orphan_docs": orphan_docs,
        "orphan_code": orphan_code,
    }


def print_trace_report(rep: dict) -> None:
    print("文档声明条目：%d ｜ 代码追溯标记：%d ｜ 已覆盖：%d"
          % (rep["doc_entries"], rep["code_refs"], rep["covered"]))
    print("正向覆盖率（文档→代码）：%.1f%%" % rep["doc_coverage"])
    print("反向覆盖率（代码→文档）：%.1f%%" % rep["reverse_coverage"])

    if rep["orphan_docs"]:
        print("\n未被实现的文档条目（%d）：" % len(rep["orphan_docs"]))
        for e in rep["orphan_docs"]:
            print("  - " + e)
    if rep["orphan_code"]:
        print("\n无出处的代码标记（%d）：" % len(rep["orphan_code"]))
        for e in rep["orphan_code"]:
            print("  - " + e)
    if not rep["orphan_docs"] and not rep["orphan_code"] and rep["doc_entries"]:
        print("\n双向闭环。")


# ----------------------------------------------------------------------------
# 门禁
# ----------------------------------------------------------------------------

GATE_DEFS = {
    "g0": "立项门：范围有界、成功标准可量化、术语表存在",
    "g1": "规格冻结门：L1 全部 ≥ DEL2",
    "g2": "详设冻结门：全部将动工节点 ≥ DEL3（硬门）",
    "g3": "实现门：代码带追溯标记且不修改上游",
    "g4": "验收门：追溯双向 100%",
}


def layer_of(path: str) -> str:
    """按路径判断文档所在层。"""
    p = str(path).replace("\\", "/")
    if "/evidence/" in p or "/archive/" in p:
        return "L4"
    if "/design/" in p or any(k in p for k in ("仕様書", "设计书", "設計書", "表定义", "定義書")):
        return "L2"
    return "L1"


# 门禁 × 层 的最低分要求；None 表示该门不检查该层
GATE_THRESHOLDS = {
    "g0": {"L1": None, "L2": None},
    "g1": {"L1": 40, "L2": None},
    "g2": {"L1": 40, "L2": 70},
    "g3": {"L1": 40, "L2": 70},
    "g4": {"L1": 40, "L2": 70},
}


def _gate_g0(doc_paths) -> list:
    """立项门：范围有界、成功标准可量化、术语表存在。"""
    failures = []
    root = Path(str(doc_paths[0])).resolve() if doc_paths else Path(".").resolve()
    while root.parent != root and not (root / "CURB.md").exists():
        root = root.parent
    curb = root / "CURB.md"
    if not curb.exists():
        failures.append("缺少 CURB.md（项目约束契约）")
        return failures
    text = curb.read_text(encoding="utf-8", errors="replace")
    if "范围" not in text:
        failures.append("CURB.md 缺少「范围」")
    if "不做" not in text and "范围外" not in text:
        failures.append("CURB.md 缺少「明确不做 / 范围外」")
    if "成功标准" not in text and "验收标准" not in text:
        failures.append("CURB.md 缺少「成功标准」")
    gl = list(iter_markdown(doc_paths))
    has_glossary = any("术语表" in str(p) for p in gl)
    if not has_glossary:
        failures.append("缺少 docs/01-术语表.md")
    print("  立项检查：CURB.md %s ｜ 术语表 %s"
          % ("存在" if curb.exists() else "缺失", "存在" if has_glossary else "缺失"))
    return failures


def run_gate(name: str, doc_paths, code_paths, strict: bool) -> int:
    print("== 门禁 %s — %s ==" % (name.upper(), GATE_DEFS.get(name, "")))

    if name == "trace-check":
        rep = build_trace_report(doc_paths, code_paths)
        print_trace_report(rep)
        return 0 if (rep["doc_coverage"] >= 100 and rep["reverse_coverage"] >= 100) else 1

    failures = []
    if name == "g0":
        failures.extend(_gate_g0(doc_paths))

    need_map = GATE_THRESHOLDS.get(name, {"L1": 40, "L2": 70})
    for f in iter_markdown(doc_paths):
        layer = layer_of(str(f))
        need = need_map.get(layer)
        if need is None:
            print("  [SKIP] %-3s             %s" % (layer, f))
            continue
        st = check_file(f)
        text = Path(st.path).read_text(encoding="utf-8", errors="replace")
        r = score_doc(st, text)
        ok = r["score"] >= need
        print("  [%s] %-3s DEL%d %3d 分（门槛 %d）  %s"
              % ("OK " if ok else "LOW", layer, r["del"], r["score"], need, f))
        if not ok:
            failures.append("%s（%s）得分 %d < 门槛 %d" % (st.path, layer, r["score"], need))

    if name in ("g3", "g4") and code_paths:
        rep = build_trace_report(doc_paths, code_paths)
        print("  追溯：文档覆盖率 %.1f%% / 反向覆盖率 %.1f%%"
              % (rep["doc_coverage"], rep["reverse_coverage"]))
        floor = 90.0 if name == "g3" else 100.0
        if rep["code_refs"] == 0:
            failures.append("代码中没有任何 Curb-Trace 标记")
        elif rep["doc_coverage"] < floor or rep["reverse_coverage"] < floor:
            failures.append("追溯未达标（%s 要求 %.0f%%，见 curb trace）" % (name.upper(), floor))

    if failures:
        print("\n结果：未通过（%d 项）" % len(failures))
        for f in failures:
            print("  ✗ " + f)
        return 1
    print("\n结果：通过")
    return 0


# ----------------------------------------------------------------------------
# init 脚手架
# ----------------------------------------------------------------------------

SCAFFOLD = {
    "CURB.md": """# 项目宪法

## 目的

## 范围

### 明确不做
-

## 成功标准（可量化）

| 指标 | 阈值 | 测量方式 |
|---|---|---|

## 术语表入口
见 `docs/01-术语表.md`

## 门禁状态
- [ ] G0 立项
- [ ] G1 规格冻结
- [ ] G2 详设冻结
- [ ] G3 实现
- [ ] G4 验收
- [ ] G5 归档

## 角色
| 角色 | 负责人 |
|---|---|
| 主编 | |
| 规格师 | |
| 详设师 | |
| 建造者 | |
| 校验者 | |
| 档案员 | |
""",
    "docs/01-术语表.md": """# 术语表

| 术语 | 定义 | 同义词 | 易混辨析 |
|---|---|---|---|
""",
    "docs/spec/功能一览.md": """# 功能一览

| 功能ID | 功能名 | 说明 | 角色 | 优先级 | 依赖 |
|---|---|---|---|---|---|
""",
    "docs/evidence/追溯矩阵.md": """# 追溯矩阵

> 由 `curb trace` 生成，不要手工维护。

| 文档条目 | 代码位置 | 测试位置 |
|---|---|---|
""",
}


def cmd_init(args) -> int:
    root = Path(args.dir).resolve()
    root.mkdir(parents=True, exist_ok=True)
    created = []
    for rel, content in SCAFFOLD.items():
        p = root / rel
        if p.exists():
            print("  跳过（已存在）: %s" % rel)
            continue
        p.parent.mkdir(parents=True, exist_ok=True)
        p.write_text(content, encoding="utf-8")
        created.append(rel)
    for rel in ["docs/spec/验收场景", "docs/design", "docs/evidence/验收记录",
                "proposals", "archive", "src"]:
        (root / rel).mkdir(parents=True, exist_ok=True)
    print("已初始化 Curb 项目：%s" % root)
    for c in created:
        print("  + " + c)
    print("\n下一步：填写 CURB.md 的「明确不做」，然后运行 `curb gate g0`")
    return 0


# ----------------------------------------------------------------------------
# 入口
# ----------------------------------------------------------------------------

def main(argv=None) -> int:
    ap = argparse.ArgumentParser(prog="curb", description="Curb Harness — 文档可执行性检查")
    ap.add_argument("--version", action="version", version="curb 1.0.0")
    sub = ap.add_subparsers(dest="cmd")

    p_init = sub.add_parser("init", help="初始化项目骨架")
    p_init.add_argument("dir", nargs="?", default=".")

    p_check = sub.add_parser("check", help="静态检查并估算 DEL")
    p_check.add_argument("paths", nargs="+")
    p_check.add_argument("--json", action="store_true", help="输出 JSON")
    p_check.add_argument("--min-del", type=int, default=None,
                         help="低于该 DEL 时退出码为 1")

    p_gate = sub.add_parser("gate", help="执行门禁")
    p_gate.add_argument("name", choices=["g0", "g1", "g2", "g3", "g4", "trace-check"])
    p_gate.add_argument("--docs", nargs="+", default=["docs"])
    p_gate.add_argument("--code", nargs="+", default=["src"])
    p_gate.add_argument("--strict", action="store_true")

    p_trace = sub.add_parser("trace", help="生成追溯矩阵")
    p_trace.add_argument("--docs", nargs="+", default=["docs"])
    p_trace.add_argument("--code", nargs="+", default=["src"])
    p_trace.add_argument("--json", action="store_true")

    p_score = sub.add_parser("score", help="给单份文档打分")
    p_score.add_argument("file")
    p_score.add_argument("--json", action="store_true")

    args = ap.parse_args(argv)

    if args.cmd == "init":
        return cmd_init(args)

    if args.cmd == "check":
        stats = [check_file(f) for f in iter_markdown(args.paths)]
        results = []
        bad = 0
        for st in stats:
            text = Path(st.path).read_text(encoding="utf-8", errors="replace")
            r = score_doc(st, text)
            r["findings"] = [
                {"line": f.line, "level": f.level, "code": f.code, "message": f.message}
                for f in st.findings
            ]
            results.append(r)
            if args.min_del is not None and r["del"] < args.min_del:
                bad += 1
        if args.json:
            print(json.dumps(results, ensure_ascii=False, indent=2))
        else:
            for r in results:
                print("\n== %s ==" % r["path"])
                for f in r["findings"]:
                    print(Finding(r["path"], f["line"], f["level"],
                                  f["code"], f["message"]).fmt())
                print("  --- 打分：%d / 100 → DEL%d%s" % (
                    r["score"], r["del"], "（被可判定性封顶）" if r["capped_by_decidability"] else ""))
                for it in r["items"]:
                    if it["score"] < 5 and "可写成" not in it["item"]:
                        print("      失分：%s %d 分 %s" % (it["item"], it["score"], it["note"]))
        return 1 if bad else 0

    if args.cmd == "gate":
        return run_gate(args.name, args.docs, args.code, args.strict)

    if args.cmd == "trace":
        rep = build_trace_report(args.docs, args.code)
        if args.json:
            print(json.dumps(rep, ensure_ascii=False, indent=2))
        else:
            print_trace_report(rep)
        return 0 if (rep["doc_coverage"] == 100 and rep["reverse_coverage"] == 100) else 1

    if args.cmd == "score":
        f = Path(args.file)
        st = check_file(f)
        text = f.read_text(encoding="utf-8", errors="replace")
        r = score_doc(st, text)
        if args.json:
            print(json.dumps(r, ensure_ascii=False, indent=2))
        else:
            print("%s → %d / 100 → DEL%d" % (r["path"], r["score"], r["del"]))
            for it in r["items"]:
                bar = "█" * it["score"] if it["score"] else "·"
                print("  %-28s %2d  %s" % (it["item"], it["score"], bar))
        return 0

    ap.print_help()
    return 0


if __name__ == "__main__":
    sys.exit(main())