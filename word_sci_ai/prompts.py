# -*- coding: utf-8 -*-
"""SCI academic writing prompts and structured response parsers."""

from __future__ import annotations

import json
import re
from typing import Dict, List, Tuple

POLISH_LEVELS: Dict[str, Tuple[str, str]] = {
    "minimal": (
        "轻度纠错",
        "Fix only grammar, spelling, punctuation, subject-verb agreement, articles, and obvious Chinglish errors. Preserve the original sentence structure and vocabulary as much as possible.",
    ),
    "standard": (
        "标准 SCI",
        "Polish the text into natural, publication-ready SCI academic English. Improve flow, collocations, precision, and academic tone while preserving the exact scientific meaning.",
    ),
    "deep": (
        "深度母语精修",
        "Comprehensively rewrite for top-tier journal publication (Nature/Science/IEEE Transactions level): enhance sentence variety, cohesion, clarity, and idiomatic native academic phrasing without altering any scientific claims or data.",
    ),
    "concise": (
        "精简压缩",
        "Tighten wordiness and redundancy by 15-25% while keeping every scientific fact, quantitative result, and logical link intact.",
    ),
}

SECTION_CONTEXTS: Dict[str, Tuple[str, str]] = {
    "general": ("通用正文", "General SCI manuscript prose."),
    "abstract": (
        "Abstract",
        "Abstract section: compact, high-density, clear problem-method-result-significance arc.",
    ),
    "introduction": (
        "Introduction",
        "Introduction section: establish context in present tense, identify research gap clearly, state objectives precisely.",
    ),
    "methods": (
        "Methods (过去时)",
        "Methods/Materials section: consistently use past tense for experimental procedures and passive or objective active voice as appropriate.",
    ),
    "results": (
        "Results (客观陈述)",
        "Results section: use past tense for observed findings, present tense for referring to figures/tables, strictly objective without over-interpretation.",
    ),
    "discussion": (
        "Discussion",
        "Discussion section: interpret findings, compare with prior literature, acknowledge limitations, avoid overclaiming.",
    ),
    "conclusion": (
        "Conclusion",
        "Conclusion section: summarize key contributions concisely without repeating raw numbers verbatim.",
    ),
}

REVIEW_FOCUSES: Dict[str, str] = {
    "comprehensive": "Comprehensive SCI peer-review check (logic, overclaiming, tense/style, clarity, missing justification).",
    "logic": "Focus on logical gaps, unsupported claims (overclaiming), missing causal links, and contradictions.",
    "tense": "Focus on academic tense consistency, voice, hedging language, and SCI writing conventions.",
    "clarity": "Focus on ambiguous pronouns, overly long convoluted sentences, and readability issues.",
}

CHANGES_DELIMITER = "---CHANGES---"


def _strip_code_fence(text: str) -> str:
    s = text.strip()
    if s.startswith("```"):
        s = re.sub(r"^```[a-zA-Z0-9_-]*\s*\n?", "", s)
        s = re.sub(r"\n?```\s*$", "", s)
    return s.strip()


def build_polish_messages(
    tokenized_text: str,
    level: str = "standard",
    section: str = "general",
    glossary: List[str] | None = None,
    extra_instruction: str = "",
) -> List[Dict[str, str]]:
    """Build chat messages for SCI polishing with strict placeholder preservation."""
    _, level_desc = POLISH_LEVELS.get(level, POLISH_LEVELS["standard"])
    _, section_desc = SECTION_CONTEXTS.get(section, SECTION_CONTEXTS["general"])

    glossary_block = ""
    if glossary:
        terms = "\n".join(f"- {t}" for t in glossary if t.strip())
        if terms:
            glossary_block = (
                "\n\nPROTECTED DOMAIN GLOSSARY (never translate, alter, or expand/abbreviate these terms differently):\n"
                + terms
            )

    extra_block = ""
    if extra_instruction and extra_instruction.strip():
        extra_block = f"\n\nUSER EXTRA INSTRUCTION:\n{extra_instruction.strip()}"

    system_prompt = (
        "You are an expert native-English SCI journal editor.\n"
        f"TASK LEVEL: {level_desc}\n"
        f"SECTION CONTEXT: {section_desc}\n\n"
        "CRITICAL PLACEHOLDER RULES (MUST OBEY 100%):\n"
        "1. The input contains immutable tokens like [[CITE_0: ...]], [[FIELD_0: ...]], [[EQ_0]], [[OBJ_0]], [[PARA_0]].\n"
        "2. You MUST keep EVERY single [[...]] token verbatim, with exact spelling, exact count, and exact relative order.\n"
        "3. Do NOT delete, rename, renumber, translate, or add any [[...]] token.\n"
        "4. Do NOT wrap the output in markdown code blocks.\n"
        "5. Preserve exact leading/trailing spacing around [[...]] tokens.\n\n"
        "OUTPUT FORMAT (follow strictly):\n"
        "<polished English text containing all exact [[...]] tokens>\n"
        f"{CHANGES_DELIMITER}\n"
        "- <concise Chinese bullet points summarizing the key improvements made>"
        f"{glossary_block}{extra_block}"
    )

    return [
        {"role": "system", "content": system_prompt},
        {"role": "user", "content": tokenized_text},
    ]


def parse_polish_response(raw_text: str) -> Tuple[str, str]:
    """Split streaming or completed LLM output into (polished_body, changes_notes)."""
    cleaned = _strip_code_fence(raw_text)
    if CHANGES_DELIMITER in cleaned:
        body, notes = cleaned.split(CHANGES_DELIMITER, 1)
        return body.strip("\r\n"), notes.strip()
    return cleaned.strip("\r\n"), ""


def build_review_messages(
    plain_text: str,
    focus: str = "comprehensive",
    glossary: List[str] | None = None,
) -> List[Dict[str, str]]:
    """Build chat messages for Reviewer-style native Word Comments."""
    focus_desc = REVIEW_FOCUSES.get(focus, REVIEW_FOCUSES["comprehensive"])
    glossary_hint = ""
    if glossary:
        terms = ", ".join(t for t in glossary if t.strip())
        if terms:
            glossary_hint = f"\nDomain glossary terms to respect: {terms}"

    system_prompt = (
        "You are a rigorous SCI peer reviewer.\n"
        f"REVIEW FOCUS: {focus_desc}{glossary_hint}\n\n"
        "Analyze the user's manuscript excerpt and return 1 to 6 actionable, specific comments.\n"
        "Each comment MUST quote an exact substring from the input text (`quote`) so it can be anchored as a Word Comment.\n"
        "Return ONLY a valid JSON array (no markdown fences, no extra prose) with this exact schema:\n"
        '[\n'
        '  {\n'
        '    "quote": "exact short substring from the input text (5-15 words)",\n'
        '    "category": "逻辑|时态|表达|Overclaim|结构",\n'
        '    "comment": "具体的中文审稿意见与英文修改建议"\n'
        '  }\n'
        ']'
    )

    return [
        {"role": "system", "content": system_prompt},
        {"role": "user", "content": plain_text},
    ]


def parse_review_response(raw_text: str) -> List[Dict[str, str]]:
    """Parse JSON array of reviewer comments robustly."""
    cleaned = _strip_code_fence(raw_text)
    start = cleaned.find("[")
    end = cleaned.rfind("]")
    if start != -1 and end != -1 and end > start:
        cleaned = cleaned[start : end + 1]

    data = json.loads(cleaned)
    if not isinstance(data, list):
        raise ValueError("审稿结果不是 JSON 数组")

    results: List[Dict[str, str]] = []
    for item in data:
        if not isinstance(item, dict):
            continue
        quote = str(item.get("quote") or "").strip()
        category = str(item.get("category") or "建议").strip()
        comment = str(item.get("comment") or "").strip()
        if comment:
            results.append({"quote": quote, "category": category, "comment": comment})
    return results
