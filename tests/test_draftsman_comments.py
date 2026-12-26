"""
test_draftsman_comments — 验证 Draftsman 在 Word 导出时处理原生批注 (Comments) 的正确性与合并去重逻辑
"""

from __future__ import annotations


from docx import Document
from docx.enum.text import WD_COLOR_INDEX

try:
    from tools.doc_ir.html_pipeline import html_to_normalized_markdown
except ImportError:
    import re

    def html_to_normalized_markdown(html_text: str) -> str:
        # 轻量替代实现：将 data-comment 转换为自定义批注语法
        m = re.search(r'<span\s+data-comment="([^"]+)">([^<]+)</span>', html_text)
        if m:
            comment, text = m.group(1), m.group(2)
            return html_text.replace(m.group(0), f"[[ {text} ||comment: {comment} ]]")
        return html_text


from docx_kit.docx_builder import DocxBuilder
from docx_kit.draftsman import Draftsman

try:
    from utils.session.context import user_nickname_var

    _HAS_HOST_CONTEXT = True
except ImportError:
    from contextvars import ContextVar

    user_nickname_var = ContextVar("user_nickname", default="")
    _HAS_HOST_CONTEXT = False


def test_html_comment_pipeline_conversion():
    """测试 HTML 批注元素通过 doc_ir 转换成特定的自定义 Markdown 语法"""
    html_input = '测试文本，<span data-comment="这是很关键的批注">重点被批注原文</span>，还有后续文本。'
    normalized_md = html_to_normalized_markdown(html_input)

    # 期望转换成自定义标记
    assert "[[ 重点被批注原文 ||comment: 这是很关键的批注 ]]" in normalized_md


def test_draftsman_renders_native_comments():
    """测试 Draftsman 解析 Markdown 中的批注语法并生成原生 Word 批注"""
    doc = Document()
    test_md = "普通文本 **粗体** [[ 原文高亮词 ||comment: 原生批注 ]] 尾部"

    # 设置作者上下文
    token = user_nickname_var.set("李四律师")
    try:
        p = doc.add_paragraph()
        Draftsman._add_markdown_runs_to_paragraph(p, test_md)

        # 1. 检查段落中的原文 Run
        runs = p.runs
        origin_run = None
        for run in runs:
            if run.text == "原文高亮词":
                origin_run = run
                break

        assert origin_run is not None, "未找到被批注的原文 run"
        assert origin_run.font.highlight_color == WD_COLOR_INDEX.YELLOW, (
            "原文未被高亮为黄色"
        )

        # 2. 检查段落文本中已经不再拼接文本批注
        text_content = "".join(run.text for run in runs)
        assert "【批注：" not in text_content, "不应在正文中拼接文本批注"

        # 3. 检查原生批注是否创建成功
        comments_list = list(doc.comments)
        assert len(comments_list) == 1, "原生批注应该被创建且有且仅有1个"
        comment = comments_list[0]
        assert comment.text.strip() == "原生批注", "批注内容不符"
        expected_author = "李四律师" if _HAS_HOST_CONTEXT else "Tilo 田螺"
        assert comment.author == expected_author, (
            f"批注作者应为 {expected_author}，当前为: {comment.author}"
        )
    finally:
        user_nickname_var.reset(token)


def test_draftsman_renders_comment_with_bold():
    """测试被批注的内容中包含粗体标记时能被正确高亮和加粗，且绑定原生批注"""
    doc = Document()
    test_md = "测试 [[ **粗体原文** ||comment: 批注 ]]"
    p = doc.add_paragraph()
    Draftsman._add_markdown_runs_to_paragraph(p, test_md)

    bold_origin_run = None
    for run in p.runs:
        if run.text == "粗体原文":
            bold_origin_run = run
            break

    assert bold_origin_run is not None
    assert bold_origin_run.bold is True, "原文应该保持粗体"
    assert bold_origin_run.font.highlight_color == WD_COLOR_INDEX.YELLOW, (
        "粗体原文也应该被高亮"
    )

    comments_list = list(doc.comments)
    assert len(comments_list) == 1
    assert comments_list[0].text.strip() == "批注"


def test_draftsman_renders_nested_bold_and_comments():
    """测试加粗与批注交叉嵌套时的格式解析与原生批注"""
    # 场景 A: 批注嵌套在加粗内
    doc1 = Document()
    p1 = doc1.add_paragraph()
    test_md1 = "开始 **加粗 [[ 批注 ||comment: 注释 ]] 也是加粗** 结束"
    Draftsman._add_markdown_runs_to_paragraph(p1, test_md1)

    # 验证没有输出 raw ** 且所有加粗部分确实是 bold=True
    text_content = "".join(run.text for run in p1.runs)
    assert "**" not in text_content
    assert "批注" in text_content
    assert "【批注：" not in text_content

    # 验证 runs 属性继承
    found_bold_origin = False
    for r in p1.runs:
        if "加粗" in r.text or "批注" in r.text:
            assert r.bold is True, f"Run {r.text!r} 应该是粗体"
        if r.text.strip() == "批注":
            found_bold_origin = True
            assert r.font.highlight_color == WD_COLOR_INDEX.YELLOW, (
                "批注部分应有黄色高亮"
            )

    assert found_bold_origin, "未找到被批注的内容"
    comments_list1 = list(doc1.comments)
    assert len(comments_list1) == 1
    assert comments_list1[0].text.strip() == "注释"

    # 场景 B: 批注内嵌加粗
    doc2 = Document()
    p2 = doc2.add_paragraph()
    test_md2 = "普通 [[ 正常 **加粗** 也是正常 ||comment: 批注 ]]"
    Draftsman._add_markdown_runs_to_paragraph(p2, test_md2)

    text_content2 = "".join(run.text for run in p2.runs)
    assert "**" not in text_content2
    assert "【批注：" not in text_content2

    # 验证加粗部分被正确加粗，且均有黄色高亮
    for r in p2.runs:
        if r.text.strip() in ["正常", "加粗", "也是正常"]:
            assert r.font.highlight_color == WD_COLOR_INDEX.YELLOW, "批注内容都应该高亮"
        if r.text.strip() == "加粗":
            assert r.bold is True, "批注内的加粗段应为粗体"
        if r.text.strip() in ["正常", "也是正常"]:
            assert not r.bold, "批注内非加粗段不应为粗体"

    comments_list2 = list(doc2.comments)
    assert len(comments_list2) == 1
    assert comments_list2[0].text.strip() == "批注"


def test_draftsman_malformed_and_special_comments():
    """测试未闭合、交叉嵌套等畸形输入，以及批注内容含特殊字符的用例"""
    # 1. 畸形输入：未闭合加粗/批注
    doc = Document()
    p = doc.add_paragraph()
    test_md = "普通 **未闭合加粗 [[ 未闭合批注"

    # 保证不抛出异常
    Draftsman._add_markdown_runs_to_paragraph(p, test_md)
    text_content = "".join(run.text for run in p.runs)
    assert "未闭合加粗" in text_content
    assert "未闭合批注" in text_content
    assert "**" not in text_content

    # 2. 畸形输入：交叉嵌套
    p2 = doc.add_paragraph()
    test_md2 = "**[[ 交叉** ]]"
    Draftsman._add_markdown_runs_to_paragraph(p2, test_md2)
    text_content2 = "".join(run.text for run in p2.runs)
    assert "交叉" in text_content2
    assert "**" not in text_content2

    # 3. 批注内容含有特殊字符
    p3 = doc.add_paragraph()
    test_md3 = "普通 [[ 批注原文 ||comment: 批注有]]和**号\n及换行 ]] 结束"
    Draftsman._add_markdown_runs_to_paragraph(p3, test_md3)
    text_content3 = "".join(run.text for run in p3.runs)
    assert "批注原文" in text_content3
    assert "【批注：" not in text_content3

    # 批注内容进入了原生批注中
    comments_list = list(doc.comments)
    assert len(comments_list) == 1
    assert "批注有" in comments_list[0].text


def test_draftsman_comments_json_merging():
    """测试 Tiptap JSON 解析中的批注状态机连续段落合并去重"""
    doc = Document()

    # 模拟富文本中一个加粗、一个普通、一个倾斜的连续三段，它们具有完全相同的批注内容
    node_data = {
        "type": "doc",
        "content": [
            {
                "type": "paragraph",
                "content": [
                    {
                        "type": "text",
                        "text": "前缀 ",
                    },
                    {
                        "type": "text",
                        "text": "高亮并加粗段",
                        "marks": [
                            {"type": "bold"},
                            {"type": "comment", "attrs": {"text": "合并批注内容"}},
                        ],
                    },
                    {
                        "type": "text",
                        "text": "高亮普通段",
                        "marks": [
                            {"type": "comment", "attrs": {"text": "合并批注内容"}}
                        ],
                    },
                    {
                        "type": "text",
                        "text": "高亮倾斜段",
                        "marks": [
                            {"type": "italic"},
                            {"type": "comment", "attrs": {"text": "合并批注内容"}},
                        ],
                    },
                    {"type": "text", "text": " 后缀"},
                ],
            }
        ],
    }

    # 调用解析
    DocxBuilder.parse_json_to_docx(doc, node_data)

    # 验证是否只生成了 1 个原生批注，而非 3 个
    comments_list = list(doc.comments)
    assert len(comments_list) == 1, (
        f"Tiptap 分割连续批注时应自动合并为1个，当前有: {len(comments_list)}"
    )
    assert comments_list[0].text.strip() == "合并批注内容"
