# -*- coding: utf-8 -*-
"""Claude 创作性改写模块。

负责把单行角色数据发给 Claude（claude-opus-4-7），用结构化 JSON 输出拿回：
  - 压缩后的 scenario（真名版）
  - scenario 的 {{char}} 版本（去人称代词）
  - 改写后的 greeting
  - 凝练后的 intro
  - 推断的 星座 / MBTI / 生日（仅当缺失时）

机械性的检查（重名、引号、$segment$、换行、空字段）放在 excel_processor.py 里用代码做，
这里只做创作性工作。共享规范用 prompt 缓存（cache_control: ephemeral）以省钱省时。
"""
from typing import Optional
from pydantic import BaseModel, Field
import anthropic

MODEL = "claude-opus-4-7"

# $segment$ 分隔符，作为常量避免在 prompt 里被误处理
SEGMENT = "$" + "segment" + "$"


class RowResult(BaseModel):
    """Claude 对单行角色的结构化改写结果。"""

    scenario_real: str = Field(
        description="压缩后的 scenario，真名版本，1-2 句，动作驱动，抓住核心冲突/关系/处境。"
    )
    scenario_char: str = Field(
        description="scenario 的 {{char}} 版本：所有角色名替换为 {{char}}，删除所有人称代词，与真名版一一对应。"
    )
    greeting: str = Field(
        description=(
            "改写后的 greeting：模板为 动作描述" + SEGMENT + "对话内容；"
            + SEGMENT + " 前后不得有换行，使用真名，删除所有双引号，2-3 句，保留情绪张力。"
        )
    )
    intro: str = Field(
        description="凝练后的 intro：一句话甚至半句，有高级感，避免油腻夸张，尽量不出现真名。"
    )
    inferred_zodiac: Optional[str] = Field(
        default=None, description="若原始星座缺失，则根据人设推断的星座；否则留空。"
    )
    inferred_mbti: Optional[str] = Field(
        default=None, description="若原始 MBTI 缺失，则根据人设推断的 MBTI；否则留空。"
    )
    inferred_birthday: Optional[str] = Field(
        default=None, description="若原始生日缺失，则根据人设推断的生日；否则留空。"
    )


def build_system_blocks(rules: str):
    """构造带 prompt 缓存的 system 提示。

    稳定内容（规范）放前面并打 cache_control，省钱省时。
    """
    preamble = (
        "你是一个严谨的中文角色卡格式规范助手。"
        "你会收到一个角色的原始字段，请严格按下面的规范改写，并以结构化 JSON 返回。\n\n"
    )
    return [
        {
            "type": "text",
            "text": preamble + rules,
            "cache_control": {"type": "ephemeral"},
        }
    ]


def build_user_content(row: dict) -> str:
    """把单行的原始字段拼成发给 Claude 的用户消息。

    row 里期望的键：name, scenario, greeting, intro, character_prompt,
    zodiac, mbti, birthday（缺失则为空字符串）。
    """
    def show(v):
        v = (v or "").strip()
        return v if v else "(空)"

    missing = []
    if not (row.get("zodiac") or "").strip():
        missing.append("星座")
    if not (row.get("mbti") or "").strip():
        missing.append("MBTI")
    if not (row.get("birthday") or "").strip():
        missing.append("生日")
    missing_note = ("，".join(missing) + " 缺失，请推断补充。") if missing else "无缺失字段。"

    return (
        f"角色名: {show(row.get('name'))}\n"
        f"原 scenario:\n{show(row.get('scenario'))}\n\n"
        f"原 greeting:\n{show(row.get('greeting'))}\n\n"
        f"原 intro:\n{show(row.get('intro'))}\n\n"
        f"角色 prompt（仅供参考人设，不要整段返回）:\n{show(row.get('character_prompt'))}\n\n"
        f"已有 星座/MBTI/生日: {show(row.get('zodiac'))} / {show(row.get('mbti'))} / {show(row.get('birthday'))}\n"
        f"缺失情况: {missing_note}\n\n"
        f"请只对本角色进行改写，按结构化 JSON 返回。"
    )


def process_row(client: anthropic.Anthropic, rules: str, row: dict) -> RowResult:
    """调用 Claude 改写单行，返回结构化结果。"""
    response = client.messages.parse(
        model=MODEL,
        max_tokens=8000,
        thinking={"type": "adaptive"},
        output_config={"effort": "high"},
        system=build_system_blocks(rules),
        messages=[{"role": "user", "content": build_user_content(row)}],
        output_format=RowResult,
    )
    return response.parsed_output
