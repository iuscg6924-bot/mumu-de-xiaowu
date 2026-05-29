# -*- coding: utf-8 -*-
"""Excel 读写 + 机械性检查模块。

职责（全部用代码完成，不耗 API）：
  - 读取 .xlsx，自动识别表头列
  - 重名检测、自动改名并同步到该行的 greeting/scenario/角色 prompt
  - greeting 的双引号删除、$segment$ 两侧换行清理
  - 空字段检测
  - 把 Claude 的改写结果写回，未提到的列原样保留
  - scenario：真名版写回 scenario 列；{{char}} 版替换“角色 prompt”里的 scenario 段
  - 生成「AI 推断补充清单」

创作性改写交给 claude_processor.py。
"""
import io
import re
from typing import Dict, List, Optional, Tuple

from openpyxl import load_workbook

from claude_processor import SEGMENT, RowResult

# 各逻辑字段的表头候选关键词（小写匹配，包含即可）
COLUMN_CANDIDATES = {
    "name": ["name", "角色名", "名字", "姓名", "角色"],
    "scenario": ["scenario", "场景", "情景"],
    "greeting": ["greeting", "开场", "开场白", "问候"],
    "intro": ["intro", "简介", "介绍", "描述"],
    "character_prompt": ["character prompt", "角色prompt", "角色 prompt", "人设", "prompt"],
    "zodiac": ["zodiac", "星座"],
    "mbti": ["mbti", "性格"],
    "birthday": ["birthday", "生日", "出生"],
}

DOUBLE_QUOTES = ['"', "“", "”", "＂"]


def detect_columns(headers: List[str]) -> Dict[str, Optional[int]]:
    """根据表头自动推断每个逻辑字段对应的列索引（0-based）。

    返回 {logical_field: col_index or None}。
    """
    mapping: Dict[str, Optional[int]] = {k: None for k in COLUMN_CANDIDATES}
    norm = [(h or "").strip().lower() for h in headers]
    for field, keywords in COLUMN_CANDIDATES.items():
        for idx, h in enumerate(norm):
            if not h:
                continue
            if any(kw.lower() in h for kw in keywords):
                # 避免把 "角色prompt" 抢成 name="角色"，prompt 优先精确些
                mapping[field] = idx
                break
    return mapping


def clean_greeting(text: str) -> str:
    """删除双引号；清理 $segment$ 两侧换行；规范化。"""
    if not text:
        return text
    for q in DOUBLE_QUOTES:
        text = text.replace(q, "")
    # 把 $segment$ 两侧的换行/空白清掉，使其紧贴
    seg = re.escape(SEGMENT)
    text = re.sub(r"\s*" + seg + r"\s*", SEGMENT, text)
    # 折叠多余空行
    text = re.sub(r"\n{2,}", "\n", text).strip()
    return text


def replace_scenario_in_prompt(
    character_prompt: str, original_scenario: str, scenario_char: str
) -> Tuple[str, bool]:
    """把角色 prompt 里属于 scenario 的那一段替换成 {{char}} 版。

    策略：若原始 scenario 文本能在 prompt 中找到（整段或较长子串），就替换；
    否则不动 prompt，返回 placed=False，交由报告提示人工放置。
    """
    if not character_prompt:
        return character_prompt, False
    orig = (original_scenario or "").strip()
    if orig and orig in character_prompt:
        return character_prompt.replace(orig, scenario_char), True
    # 退而求其次：尝试用原 scenario 的前 20 个字符做锚点
    if len(orig) >= 20:
        anchor = orig[:20]
        pos = character_prompt.find(anchor)
        if pos != -1:
            # 找不到结尾边界时，仅在锚点处插入提示，保守起见不替换
            return character_prompt, False
    return character_prompt, False


class ProcessReport:
    """收集处理过程中的问题、改名记录、推断清单。"""

    def __init__(self):
        self.renames: List[dict] = []
        self.empty_fields: List[dict] = []
        self.inferences: List[dict] = []
        self.scenario_not_placed: List[dict] = []
        self.errors: List[dict] = []


def read_rows(file_bytes: bytes, mapping: Dict[str, Optional[int]]):
    """读取工作簿，返回 (workbook, worksheet, header_row_idx, rows)。

    rows 为 [{logical_field: value, "_row": excel_row_number}]。
    """
    wb = load_workbook(io.BytesIO(file_bytes))
    ws = wb.active
    rows = []
    # 第 1 行为表头
    for r in range(2, ws.max_row + 1):
        row_data = {"_row": r}
        empty = True
        for field, col in mapping.items():
            if col is None:
                row_data[field] = ""
                continue
            val = ws.cell(row=r, column=col + 1).value
            val = "" if val is None else str(val)
            if val.strip():
                empty = False
            row_data[field] = val
        if not empty:
            rows.append(row_data)
    return wb, ws, rows


def dedup_names(rows: List[dict], report: ProcessReport):
    """检测重名并自动改名（后出现者加序号），同步到该行字段。"""
    seen: Dict[str, int] = {}
    for row in rows:
        name = (row.get("name") or "").strip()
        if not name:
            continue
        if name in seen:
            seen[name] += 1
            new_name = f"{name}{seen[name]}"
            old_name = name
            # 同步替换该行的相关字段
            for f in ("greeting", "scenario", "character_prompt"):
                if row.get(f):
                    row[f] = row[f].replace(old_name, new_name)
            row["name"] = new_name
            report.renames.append(
                {"row": row["_row"], "from": old_name, "to": new_name}
            )
        else:
            seen[name] = 1


def detect_empty_fields(rows: List[dict], mapping: Dict[str, Optional[int]], report: ProcessReport):
    """记录关键字段为空的情况。"""
    key_fields = ["name", "scenario", "greeting", "intro"]
    for row in rows:
        for f in key_fields:
            if mapping.get(f) is not None and not (row.get(f) or "").strip():
                report.empty_fields.append({"row": row["_row"], "field": f})


def write_back(
    ws,
    mapping: Dict[str, Optional[int]],
    row: dict,
    result: RowResult,
    report: ProcessReport,
):
    """把单行的改写结果写回工作表。未提到的列不动。"""
    r = row["_row"]

    # 名字（重名时已被 dedup 改过）-> 写回 name 列，保证与表格一致
    if mapping.get("name") is not None:
        ws.cell(row=r, column=mapping["name"] + 1).value = row.get("name", "")

    # scenario 真名版 -> scenario 列
    if mapping.get("scenario") is not None:
        ws.cell(row=r, column=mapping["scenario"] + 1).value = result.scenario_real

    # greeting -> 机械清理后写回
    if mapping.get("greeting") is not None:
        ws.cell(row=r, column=mapping["greeting"] + 1).value = clean_greeting(result.greeting)

    # intro -> intro 列
    if mapping.get("intro") is not None:
        ws.cell(row=r, column=mapping["intro"] + 1).value = result.intro

    # {{char}} 版 -> 替换角色 prompt 里的 scenario 段
    # 用 row 里的（已经过 dedup 改名同步的）prompt 作为基底，而不是重读原 cell
    if mapping.get("character_prompt") is not None:
        col = mapping["character_prompt"] + 1
        original_prompt = row.get("character_prompt") or ""
        new_prompt, placed = replace_scenario_in_prompt(
            str(original_prompt), row.get("scenario", ""), result.scenario_char
        )
        ws.cell(row=r, column=col).value = new_prompt
        if not placed:
            report.scenario_not_placed.append(
                {
                    "row": r,
                    "name": row.get("name", ""),
                    "scenario_char": result.scenario_char,
                }
            )

    # 推断字段：写回原列（若有该列且原值为空），并记入清单
    for field, attr in (
        ("zodiac", "inferred_zodiac"),
        ("mbti", "inferred_mbti"),
        ("birthday", "inferred_birthday"),
    ):
        inferred = getattr(result, attr)
        if inferred and not (row.get(field) or "").strip():
            if mapping.get(field) is not None:
                ws.cell(row=r, column=mapping[field] + 1).value = inferred
            report.inferences.append(
                {
                    "row": r,
                    "name": row.get("name", ""),
                    "field": field,
                    "value": inferred,
                }
            )


def build_inference_workbook(report: ProcessReport) -> bytes:
    """生成「AI 推断补充清单」工作簿（含推断、改名、未放置、空字段、错误几张表）。"""
    from openpyxl import Workbook

    wb = Workbook()

    ws1 = wb.active
    ws1.title = "AI推断补充"
    ws1.append(["行号", "角色名", "字段", "推断值"])
    for it in report.inferences:
        ws1.append([it["row"], it["name"], it["field"], it["value"]])

    ws2 = wb.create_sheet("自动改名")
    ws2.append(["行号", "原名", "改为"])
    for it in report.renames:
        ws2.append([it["row"], it["from"], it["to"]])

    ws3 = wb.create_sheet("scenario未自动放置")
    ws3.append(["行号", "角色名", "{{char}}版scenario(请人工放入角色prompt)"])
    for it in report.scenario_not_placed:
        ws3.append([it["row"], it["name"], it["scenario_char"]])

    ws4 = wb.create_sheet("空字段")
    ws4.append(["行号", "字段"])
    for it in report.empty_fields:
        ws4.append([it["row"], it["field"]])

    ws5 = wb.create_sheet("处理错误")
    ws5.append(["行号", "错误信息"])
    for it in report.errors:
        ws5.append([it["row"], it["error"]])

    buf = io.BytesIO()
    wb.save(buf)
    return buf.getvalue()


def workbook_to_bytes(wb) -> bytes:
    buf = io.BytesIO()
    wb.save(buf)
    return buf.getvalue()
