"""docx_kit.doc_normalizer — 确定性司法公文格式规整器与模型面/展示面解耦器 (SSOT)

职责：
  1. 纯函数式零 Token 极速规整（典型耗时 ≤10ms）；
  2. 生成【展示面 Client-Facing】：标准居中大标题、当事人对齐容器、下划线填空留白及中文大写日期落款；
  3. 生成【模型面 Model-Facing】：提取纯净语义骨架与关键要素（原被告、诉求要点、纯净 Markdown），
     彻底剥离所有 HTML 排版标签，供下游 Agent 与主脑推理消费，防止上下文膨胀与 KV Cache 击穿；
  4. 消除双重标题与机械占位符（X年X月、待补充等）。
"""

import re
import time
from typing import Any, Optional

from pydantic import BaseModel, Field


class DocumentFormatOptions(BaseModel):
    """文书格式规整选项。"""

    normalize_headings: bool = Field(default=True, description="是否自动包裹居中公文大标题")
    normalize_placeholders: bool = Field(default=True, description="是否清洗机械占位符为合规留白")
    normalize_closings: bool = Field(default=True, description="是否规整文末右对齐落款与中文大写日期")
    compress_blank_lines: bool = Field(default=True, description="是否压缩连续空行")
    normalize_parties: bool = Field(default=True, description="是否规范化当事人信息排版")


class DocumentNormalizationResult(BaseModel):
    """文书格式规整与双轨解耦输出契约。"""

    client_facing: str = Field(
        description="【展示面 Client-Facing】：带有标准居中大标题、对齐容器与大写落款的公文 Markdown",
    )
    model_facing: dict[str, Any] = Field(
        description="【模型面 Model-Facing】：供下游 Agent / 主脑推理消费的纯净语义摘要（零 HTML / 零排版代码）",
    )
    is_normalized: bool = Field(
        default=True,
        description="是否已执行实质性格式规整",
    )
    elapsed_ms: float = Field(
        default=0.0,
        description="规整管道执行耗时（毫秒）",
    )

    @property
    def cleaned_content(self) -> str:
        """向后兼容属性别名：映射到 client_facing"""
        return self.client_facing


# 阿拉伯数字转中文公文大写数字映射
CN_NUM_MAP = {
    "0": "〇",
    "1": "一",
    "2": "二",
    "3": "三",
    "4": "四",
    "5": "五",
    "6": "六",
    "7": "七",
    "8": "八",
    "9": "九",
}


def _int_to_chinese_number(num: int) -> str:
    """将 1~31 的月份或日期转为中文大写（如 11 -> 十一，25 -> 二十五）。"""
    if num <= 10:
        return ["〇", "一", "二", "三", "四", "五", "六", "七", "八", "九", "十"][num]
    if num < 20:
        return "十" + (CN_NUM_MAP[str(num % 10)] if num % 10 != 0 else "")
    tens = CN_NUM_MAP[str(num // 10)]
    ones = CN_NUM_MAP[str(num % 10)] if num % 10 != 0 else ""
    return f"{tens}十{ones}"


_HEAD_SCAN_LINE_LIMIT = 40
_PARTY_SCAN_CHAR_LIMIT = 3000

_RE_DATE_YMD = re.compile(r"(\d{4})\s*年\s*(\d{1,2})\s*月\s*(\d{1,2})\s*日")
_RE_LEADING_HASHES = re.compile(r"^#+\s*")
_RE_OUTER_STARS = re.compile(r"^\*+|\*+$")
_RE_TRAILING_COLON = re.compile(r"[：:]\s*$")
_RE_LEADING_HASH_OR_SPACE = re.compile(r"^[#\s]+")

_RE_PLACEHOLDER_YMD = re.compile(r"[Xx×]{1,4}年[Xx×]{1,2}月[Xx×]{1,2}日?")
_RE_PLACEHOLDER_YM = re.compile(r"[Xx×]{1,4}年[Xx×]{1,2}月")
_RE_PLACEHOLDER_YEAR = re.compile(r"202[Xx×]年")
_RE_PLACEHOLDER_YEAR_BRACKET = re.compile(r"〔202[Xx×]〕")
_RE_PLACEHOLDER_SUPPLEMENT = re.compile(r"\[待补充[^\]]*\]|【待补充[^】]*】|待补充")
_RE_PLACEHOLDER_UNFILLED = re.compile(r"\[未填写[^\]]*\]|【未填写[^】]*】|未填写")

_RE_PLAINTIFF = re.compile(r"(?:\*\*)?(?:原告|申请人|上诉人)(?:\*\*)?[：:]\s*([^\s,，。；;\n]+)")
_RE_DEFENDANT = re.compile(r"(?:\*\*)?(?:被告|被申请人|被上诉人)(?:\*\*)?[：:]\s*([^\s,，。；;\n]+)")

_RE_CLAIMS_SECTION = re.compile(
    r"(?:^|\n)\s*(?:#+\s*)?(?:\*\*)?(?:诉讼请求|答辩请求|仲裁请求)(?:\*\*)?[：:]?\s*\n(.*?)(?=\n\s*(?:#+\s*)?(?:\*\*)?(?:事实与理由|事实和理由|抗辩理由|此致)|\Z)",
    re.DOTALL,
)
_RE_CLAIM_ITEM = re.compile(r"^(?:[\d一二三四五六七八九十]+[、.．]|\([0-9]+\)|（[0-9]+）)\s*(.+)")

_RE_SINGLE_WRAP = re.compile(
    r"^<(?:div\b[^>]*align\s*=\s*['\"]?center['\"]?[^>]*|center\b[^>]*)>(.*?)</(?:div|center)>$",
    re.IGNORECASE,
)
_RE_OPEN_WRAP = re.compile(
    r"^<(?:div\b[^>]*align\s*=\s*['\"]?center['\"]?[^>]*|center\b[^>]*)>$",
    re.IGNORECASE,
)
_RE_CLOSE_WRAP = re.compile(r"^</(?:div|center)>$", re.IGNORECASE)
_RE_HTML_TAGS = re.compile(r"</?[^>]+>")
_RE_MULTIPLE_NEWLINES = re.compile(r"\n{3,}")
_RE_CENTERED_H1 = re.compile(r'<div[^>]*align=["\']center["\'][^>]*>\s*(?:#|<h1)', re.IGNORECASE)
_RE_H1_LINE = re.compile(r"^[ \t]*#\s+(.+)$", re.MULTILINE)
_RE_CICI_START = re.compile(r"(?:此致|此呈|特此申请|特此立案)[^\n]*\n")
_RE_CLOSING_BLOCK = re.compile(
    r"""(?P<block>(?:^[ \t]*(?:具状人|申请人|起诉人|答辩人|代理人|上诉人|原告|被告|法定代表人|负责人|具状单位|起诉单位|申请单位)[：:][^\n]{1,50}\n){1,5}"""
    r"""(?:^[ \t]*[^\n]{1,40}\n){0,2}?"""
    r"""^[ \t]*(?P<date>\d{4}\s*年\s*\d{1,2}\s*月\s*\d{1,2}\s*日)[ \t]*$)""",
    re.MULTILINE,
)


def _convert_date_to_chinese(date_str: str) -> str:
    """将形如 2026年11月11日 转换为 二〇二六年十一月十一日。"""
    m = _RE_DATE_YMD.search(date_str)
    if not m:
        return date_str
    year_digits, month_digits, day_digits = m.groups()
    year_cn = "".join(CN_NUM_MAP.get(d, d) for d in year_digits)
    month_cn = _int_to_chinese_number(int(month_digits))
    day_cn = _int_to_chinese_number(int(day_digits))
    return f"{year_cn}年{month_cn}月{day_cn}日"


def _sanitize_placeholders(text: str) -> str:
    """清洗机械占位符，转换为公文规范下划线留白。"""
    # 1. X年X月 / XX年XX月 -> ____年__月
    text = _RE_PLACEHOLDER_YMD.sub("____年__月__日", text)
    text = _RE_PLACEHOLDER_YM.sub("____年__月", text)
    text = _RE_PLACEHOLDER_YEAR.sub("202_年", text)
    text = _RE_PLACEHOLDER_YEAR_BRACKET.sub("〔202_〕", text)
    # 2. 机械提示符清洗（支持括号占位符与独立占位符，保护红色高亮标签）
    text = _RE_PLACEHOLDER_SUPPLEMENT.sub("________", text)
    text = _RE_PLACEHOLDER_UNFILLED.sub("________", text)
    return text


def _extract_parties(text: str) -> dict[str, str]:
    """从正文抽取原被告主体。"""
    parties: dict[str, str] = {}
    m_p = _RE_PLAINTIFF.search(text)
    if m_p:
        parties["plaintiff"] = m_p.group(1).strip()
    m_d = _RE_DEFENDANT.search(text)
    if m_d:
        parties["defendant"] = m_d.group(1).strip()
    return parties


def _extract_claims(text: str) -> list[str]:
    """从正文诉讼请求段落提取各项诉求。"""
    claims: list[str] = []
    # 匹配诉讼请求/答辩请求段落（兼容加粗与无加粗）
    m_sec = _RE_CLAIMS_SECTION.search(text)
    if m_sec:
        sec_text = m_sec.group(1)
        for line in sec_text.splitlines():
            line = line.strip()
            if not line:
                continue
            # 匹配 1. 或 （1） 或 一、 开头的项目
            m_item = _RE_CLAIM_ITEM.match(line)
            if m_item:
                claims.append(m_item.group(1).strip())
            elif len(line) > 5 and not line.startswith("#"):
                claims.append(line)
    return claims


# 法定文书正文大标题集合（严格收敛诉讼请求与事实理由，与 docx_parse_helpers.py 保持 SSOT 一致）
LEGAL_SECTION_TITLES = (
    "诉讼请求",
    "事实与理由",
    "事实和理由",
    "答辩请求",
    "反诉请求",
    "仲裁请求",
)


def _clean_inner_section_title(text: str) -> str | None:
    """提取并清洗单行或容器内部的法定段落大标题。

    贯彻“宁可少转，也不能转错”原则：
    1. 绝不剥离“一、”、“（一）”、“1.”等序号前缀（若带有序号，保留作者原有大纲列表结构，绝不强行抹除居中）；
    2. 仅允许去除前缀 Markdown 标题符（#）、加粗符号（*）与尾部全/半角冒号（：/:）；
    3. 清洗后的纯文本必须完全且严格等于法定大标题之一，长度严格受限，杜绝误伤正文叙述。
    """
    cleaned = text.strip()
    # 排除表格行与引用块
    if cleaned.startswith("|") or cleaned.endswith("|") or cleaned.startswith(">"):
        return None
    # 剥除前缀 # 与 空白
    cleaned = _RE_LEADING_HASHES.sub("", cleaned).strip()
    # 剥除外层加粗符号
    cleaned = _RE_OUTER_STARS.sub("", cleaned).strip()
    # 剥除尾部冒号及可能残留的空白
    cleaned = _RE_TRAILING_COLON.sub("", cleaned).strip()
    # 再次剥除内部可能残留的加粗符号（如 **诉讼请求：** 中的内部 **）
    cleaned = _RE_OUTER_STARS.sub("", cleaned).strip()

    # 严格校验：实质文本必须完全等于法定大标题之一
    if cleaned in LEGAL_SECTION_TITLES:
        return cleaned
    return None


def _normalize_section_headings(lines: list[str]) -> list[str]:
    """单遍扫描规整正文法定段落大标题（诉讼请求/事实与理由等）：居中加粗无冒号。

    贯彻“宁可少转，也不能转错”原则：
    1. 代码块围栏（``` 或 ~~~）内部所有行一律原样跳过，绝对不转；
    2. 表格行（|开头）与引用块（>开头）一律原样跳过，绝对不转；
    3. 仅对独立成行且语义完全确定的法定大标题包裹 <div align="center">\n**标题**\n</div>；
    4. 保证多次连续调用严格幂等。
    """
    out: list[str] = []
    i = 0
    n = len(lines)
    in_code_block = False

    while i < n:
        line = lines[i]
        stripped = line.strip()

        # 0. 代码块围栏状态识别（进入或离开代码块）
        if stripped.startswith("```") or stripped.startswith("~~~"):
            in_code_block = not in_code_block
            out.append(line)
            i += 1
            continue

        if in_code_block:
            out.append(line)
            i += 1
            continue

        # 1. 检查单行已包含完整的居中容器 <div align="center">...</div> 或 <center>...</center>
        m_single_wrap = _RE_SINGLE_WRAP.match(stripped)
        if m_single_wrap:
            inner_t = _clean_inner_section_title(m_single_wrap.group(1).strip())
            if inner_t:
                out.append('<div align="center">')
                out.append(f"**{inner_t}**")
                out.append("</div>")
                i += 1
                continue

        # 2. 检查多行开标签 <div align="center"> 或 <center>
        m_open = _RE_OPEN_WRAP.match(stripped)
        if m_open:
            j = i + 1
            inner_lines: list[str] = []
            while j < n and len(inner_lines) <= 5 and not _RE_CLOSE_WRAP.match(lines[j].strip()):
                inner_lines.append(lines[j])
                j += 1
            if j < n and len(inner_lines) <= 5 and _RE_CLOSE_WRAP.match(lines[j].strip()):
                inner_combined = " ".join(line_item.strip() for line_item in inner_lines if line_item.strip())
                inner_t = _clean_inner_section_title(inner_combined)
                if inner_t:
                    out.append('<div align="center">')
                    out.append(f"**{inner_t}**")
                    out.append("</div>")
                    i = j + 1
                    continue

        # 3. 检查独立成行的普通文本标题（如 ### 诉讼请求：、事实与理由：）
        t = _clean_inner_section_title(stripped)
        if t:
            out.append('<div align="center">')
            out.append(f"**{t}**")
            out.append("</div>")
            i += 1
            continue

        out.append(line)
        i += 1

    return out


def format_party_blocks(
    parties: Optional[list[dict[str, Any]]],
    role_label: str,
    default_name: str,
) -> str:
    """按最高法规范排版当事人信息，支持单当事人与多当事人分行法定公文排版。

    Args:
        parties: 规范当事人字典列表。
        role_label: 角色标签（如“原告”、“被告”、“申请人”）。
        default_name: 兜底当事人名称。

    Returns:
        排版后的当事人 Markdown 文本。
    """
    if not parties:
        return f"**{role_label}**：{default_name}，具体身份信息及送达地址详见卷宗档案。"

    valid_parties = [p for p in parties if isinstance(p, dict) and p.get("name")]
    if not valid_parties:
        return f"**{role_label}**：{default_name}，具体身份信息及送达地址详见卷宗档案。"

    is_multi = len(valid_parties) > 1
    num_chars = ["一", "二", "三", "四", "五", "六", "七", "八", "九", "十"]
    blocks: list[str] = []

    for idx, p in enumerate(valid_parties):
        num_str = num_chars[idx] if idx < len(num_chars) else str(idx + 1)
        prefix = f"{role_label}{num_str}" if is_multi else role_label
        name = str(p.get("name", "")).strip()
        lines = [f"{prefix}：{name}"]

        id_code = p.get("id_card_or_code") or p.get("id_number") or p.get("credit_code")
        entity_type = str(p.get("entity_type") or p.get("identity_type") or "").lower()
        company_field = p.get("company")
        is_company = (
            entity_type in ("company", "enterprise", "organization", "legal_person", "法人", "企业", "单位")
            or bool(company_field)
            or any(k in name for k in ("公司", "有限", "厂", "集团", "行", "合伙", "中心", "社", "店", "局", "院", "商行"))
        )

        if is_company:
            lines.append(f"统一社会信用代码：{id_code}" if id_code else "统一社会信用代码：____________________________________")
            legal_rep = p.get("legal_representative") or p.get("legal_rep")
            rep_title = p.get("legal_rep_title") or "法定代表人"
            lines.append(f"{rep_title}：{legal_rep}" if legal_rep else f"{rep_title}：______")
        else:
            lines.append(f"公民身份号码：{id_code}" if id_code else "公民身份号码：____________________________________")
            gender = p.get("gender")
            if gender:
                lines.append(f"性别：{gender}")
            nation = p.get("nation")
            if nation:
                lines.append(f"民族：{nation}")

        domicile = p.get("domicile") or p.get("address")
        lines.append(f"住所地：{domicile}" if domicile else "住所地：________________________________")

        contact = p.get("contact_phone") or p.get("phone")
        lines.append(f"联系电话：{contact}" if contact else "联系电话：______________________")

        blocks.append("\n".join(lines))

    return "\n\n".join(blocks)


def normalize_document_markdown(
    content: str,
    doc_title: str | None = None,
    options: DocumentFormatOptions | None = None,
) -> DocumentNormalizationResult:
    """对文书 Markdown 进行格式规整，并分离模型面与展示面产物。

    Args:
        content (str): 大模型产出的原始文书 Markdown。
        doc_title (Optional[str]): 可选的外部文书标题。
        options (Optional[DocumentFormatOptions]): 格式化选项。

    Returns:
        DocumentNormalizationResult: 双轨输出结果（client_facing + model_facing）。
    """
    t0 = time.perf_counter()
    opts = options or DocumentFormatOptions()

    if not content or not content.strip():
        empty_mf = {
            "doc_title": doc_title or "文书草稿",
            "parties": {},
            "claims_summary": [],
            "word_count": 0,
            "clean_markdown": "",
        }
        return DocumentNormalizationResult(
            client_facing="",
            model_facing=empty_mf,
            is_normalized=True,
            elapsed_ms=round((time.perf_counter() - t0) * 1000, 2),
        )

    # 1. 占位符清洗
    sanitized = _sanitize_placeholders(content) if opts.normalize_placeholders else content
    lines = sanitized.splitlines()

    # 2. 识别与提取主标题（仅扫描首部窗口）
    detected_title = doc_title or ""
    heading_indices: list[int] = []

    for i, line in enumerate(lines[:_HEAD_SCAN_LINE_LIMIT]):
        clean_l = _RE_HTML_TAGS.sub("", line).strip()
        if not clean_l:
            continue
        if clean_l.startswith("# "):
            title_text = clean_l[2:].strip()
            heading_indices.append(i)
            if not detected_title:
                detected_title = title_text
        elif "<h1" in line.lower():
            title_text = clean_l
            heading_indices.append(i)
            if not detected_title:
                detected_title = title_text

    if not detected_title and doc_title:
        detected_title = doc_title

    # 3. 剥离文首紧邻的重复主标题（贯彻“宁可少转，也不能转错”：仅限文首前 4 行且文本完全相同的标题，严禁子串模糊匹配或跨正文误删）
    if opts.normalize_headings and len(heading_indices) >= 2:
        first_idx = heading_indices[0]
        first_clean = _RE_LEADING_HASH_OR_SPACE.sub("", _RE_HTML_TAGS.sub("", lines[first_idx])).strip()
        to_del = []
        for subsequent_idx in heading_indices[1:]:
            # 仅限文首紧邻行（前 4 行以内），且必须文本完全相等
            if subsequent_idx <= first_idx + 4:
                sub_clean = _RE_LEADING_HASH_OR_SPACE.sub("", _RE_HTML_TAGS.sub("", lines[subsequent_idx])).strip()
                if sub_clean == first_clean:
                    to_del.append(subsequent_idx)
        for idx in reversed(to_del):
            del lines[idx]

    # 3.5 规整法定段落大标题（诉讼请求/事实与理由等）：居中加粗无冒号
    if opts.normalize_headings:
        lines = _normalize_section_headings(lines)

    # 4. 重新组装标题居中容器 (Client-Facing)
    joined_text = "\n".join(lines).strip()
    if opts.normalize_headings:
        has_centered_h1 = bool(_RE_CENTERED_H1.search(joined_text))
        if not has_centered_h1 and detected_title:
            m_h1 = _RE_H1_LINE.search(joined_text)
            if m_h1:
                h1_full = m_h1.group(0)
                target_centered = f'<div align="center">\n{h1_full.strip()}\n</div>'
                joined_text = joined_text.replace(h1_full, target_centered, 1)
            else:
                joined_text = f'<div align="center">\n# {detected_title}\n</div>\n\n' + joined_text

    # 5. 规整文末落款 (此致 / 受诉法院 / 具状人与大写日期)
    # 贯彻“宁可少转，也不能转错”：
    # 1. 严格保留原文角色标签（具状人/申请人/答辩人/代理人），严禁硬编码篡改；
    # 2. 100% 保留多当事人及署名说明，严禁贪婪吞噬；
    # 3. 仅对结构确信的紧凑落款块右对齐，其余情况仅转换日期为大写，绝不破坏正文结构。
    if opts.normalize_closings:
        closing_search_text = joined_text
        closing_start_offset = 0

        m_cici = _RE_CICI_START.search(joined_text)
        if m_cici:
            closing_start_offset = m_cici.start()
            closing_search_text = joined_text[closing_start_offset:]
        else:
            tail_lines = joined_text.splitlines()[-15:]
            closing_search_text = "\n".join(tail_lines)
            closing_start_offset = max(0, len(joined_text) - len(closing_search_text))

        # 匹配紧凑相连的落款块：1~5 行落款相关短行 + 0~2 行附注短行 + 1 行成文日期
        m_closing = _RE_CLOSING_BLOCK.search(closing_search_text)
        if m_closing:
            raw_block = m_closing.group("block")
            raw_date = m_closing.group("date")
            cn_date = _convert_date_to_chinese(raw_date)
            block_with_cn_date = raw_block.replace(raw_date, cn_date)

            if '<div align="right">' not in closing_search_text:
                closing_block = f'<div align="right">\n{block_with_cn_date.strip()}\n</div>'
                replaced_tail = closing_search_text.replace(raw_block, closing_block, 1)
                joined_text = joined_text[:closing_start_offset] + replaced_tail
            else:
                joined_text = joined_text.replace(raw_date, cn_date)
        else:
            # 未形成紧凑落款块时：仅安全规范日期，绝不强行包裹破坏排版
            m_simple_date = _RE_DATE_YMD.search(closing_search_text)
            if m_simple_date:
                raw_date = m_simple_date.group(0)
                cn_date = _convert_date_to_chinese(raw_date)
                joined_text = joined_text[:closing_start_offset] + closing_search_text.replace(raw_date, cn_date, 1)

    # 6. 连续空行压缩 (确保连续空行不超过 2 个换行)
    if opts.compress_blank_lines:
        joined_text = _RE_MULTIPLE_NEWLINES.sub("\n\n", joined_text)

    # 生成展示面正文
    client_facing = joined_text.strip()

    # 7. 生成模型面纯净语义结构 (Model-Facing)
    clean_md = _RE_HTML_TAGS.sub("", client_facing)
    clean_md = _RE_MULTIPLE_NEWLINES.sub("\n\n", clean_md).strip()

    parties = _extract_parties(clean_md[:_PARTY_SCAN_CHAR_LIMIT])
    claims = _extract_claims(clean_md)

    model_facing = {
        "doc_title": detected_title or "法律文书",
        "parties": parties,
        "claims_summary": claims,
        "word_count": len(clean_md),
        "clean_markdown": clean_md,
    }

    elapsed_ms = round((time.perf_counter() - t0) * 1000, 2)

    return DocumentNormalizationResult(
        client_facing=client_facing,
        model_facing=model_facing,
        is_normalized=True,
        elapsed_ms=elapsed_ms,
    )
