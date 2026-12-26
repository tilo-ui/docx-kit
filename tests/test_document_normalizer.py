"""test_document_normalizer — 文书格式规整器与模型面/展示面解耦单元测试。

验证：
1. client_facing: 包含居中大标题、当事人对齐容器、占位符清洗与中文大写日期落款；
2. model_facing: 提取纯净语义骨架，严禁携带 <div align> 等 HTML 容器，保留结构化关键要素；
3. 标题去重与安全保真。
"""

from docx_kit.doc_normalizer import (
    DocumentFormatOptions,
    DocumentNormalizationResult,
    format_party_blocks,
    normalize_document_markdown,
)


def test_normalizer_heading_centering_and_model_facing():
    """验证标题居中包裹与模型面纯净解耦。"""
    raw_md = (
        "# 民事起诉状\n\n"
        "原告：张三，男，1980年1月1日出生，住北京市朝阳区。\n"
        "被告：李四，男，1985年5月2日出生，住上海市浦东新区。\n\n"
        "诉讼请求：\n"
        "1. 判令被告返还借款本金人民币 100,000 元；\n"
        "2. 判令被告承担本案全部诉讼费用。\n\n"
        "事实与理由：\n"
        "2023年3月1日，被告因资金周转向原告借款 100,000 元，双方签订了借条...\n\n"
        "此致\n"
        "北京市朝阳区人民法院\n\n"
        "具状人：张三\n"
        "2026年11月11日\n"
    )

    res: DocumentNormalizationResult = normalize_document_markdown(raw_md, doc_title="民事起诉状")

    # 1. client_facing 必须包含居中公文大标题
    assert '<div align="center">' in res.client_facing
    assert "# 民事起诉状" in res.client_facing
    assert "</div>" in res.client_facing

    # 2. client_facing 文末必须包含靠右落款与大写日期
    assert '<div align="right">' in res.client_facing
    assert "具状人：张三" in res.client_facing
    assert "二〇二六年十一月十一日" in res.client_facing

    # 3. model_facing 必须完全纯净（零 HTML 标签），并提取关键要素
    mf = res.model_facing
    assert mf["doc_title"] == "民事起诉状"
    assert "div" not in mf["clean_markdown"].lower()
    assert "<" not in mf["clean_markdown"] and ">" not in mf["clean_markdown"]
    assert mf["word_count"] > 50
    assert len(mf["claims_summary"]) >= 1
    assert "返还借款本金" in mf["claims_summary"][0]
    assert mf["parties"].get("plaintiff") == "张三"
    assert mf["parties"].get("defendant") == "李四"


def test_normalizer_strip_redundant_heading():
    """验证重复标题安全剥离。"""
    raw_md = (
        "<div align=\"center\">\n# 民事起诉状\n</div>\n\n"
        "# 民事起诉状\n\n"
        "原告：王五\n"
        "被告：赵六\n\n"
        "事实与理由：略..."
    )

    res = normalize_document_markdown(raw_md)
    # 标题只保留 1 处（若正文首行引用不算大标题）
    assert res.client_facing.count("# 民事起诉状") == 1
    assert res.model_facing["doc_title"] == "民事起诉状"


def test_normalizer_placeholder_sanitization():
    """验证机械占位符转换为公文合规下划线。"""
    raw_md = (
        "# 答辩状\n\n"
        "答辩人：某公司\n\n"
        "答辩人于X年X月收到起诉状，关于合同编号〔202X〕未填写部分，待补充证据...\n"
    )

    res = normalize_document_markdown(raw_md)
    # X年X月 应该被规整为 ____年__月
    assert "X年X月" not in res.client_facing
    assert "____年__月" in res.client_facing
    # 待补充 应被转换为规范留白或删除开发者占位符
    assert "待补充" not in res.client_facing


def test_normalizer_idempotent_and_empty():
    """验证空文本容错与二次规整幂等性。"""
    # 1. 空文本容错
    res_empty = normalize_document_markdown("", doc_title="空文书")
    assert res_empty.client_facing == ""
    assert res_empty.model_facing["doc_title"] == "空文书"
    assert res_empty.model_facing["word_count"] == 0

    # 2. 二次规整幂等性
    raw = (
        "<div align=\"center\">\n# 财产保全申请书\n</div>\n\n"
        "申请人：张三\n"
        "被申请人：李四\n\n"
        "请求事项：查封被申请人名下银行存款。\n\n"
        "此致\n"
        "某某区人民法院\n\n"
        "<div align=\"right\">\n具状人：张三\n二〇二六年十一月十一日\n</div>"
    )
    res1 = normalize_document_markdown(raw, doc_title="财产保全申请书")
    res2 = normalize_document_markdown(res1.client_facing, doc_title="财产保全申请书")

    assert res1.client_facing == res2.client_facing
    assert res1.client_facing.count("<div align=\"center\">") == 1
    assert res1.client_facing.count("<div align=\"right\">") == 1
    assert res1.model_facing["doc_title"] == "财产保全申请书"
    assert res1.cleaned_content == res1.client_facing
    assert res1.elapsed_ms >= 0.0


def test_normalizer_parties_formatting():
    """验证当事人公文规范排版函数 format_party_blocks。"""
    # 1. 空当事人兜底
    empty_block = format_party_blocks([], role_label="原告", default_name="待定当事人")
    assert "**原告**：待定当事人" in empty_block

    # 2. 单当事人（个人）
    single_p = [
        {
            "name": "张三",
            "id_card_or_code": "110101199001011234",
            "gender": "男",
            "nation": "汉族",
            "domicile": "北京市朝阳区建国门外大街1号",
            "contact_phone": "13800138000",
        }
    ]
    p_text = format_party_blocks(single_p, role_label="原告", default_name="")
    assert "原告：张三" in p_text
    assert "公民身份号码：110101199001011234" in p_text
    assert "性别：男" in p_text
    assert "民族：汉族" in p_text
    assert "住所地：北京市朝阳区建国门外大街1号" in p_text
    assert "联系电话：13800138000" in p_text

    # 3. 多当事人（企业 + 个人）
    multi_p = [
        {
            "name": "北京科技有限公司",
            "id_card_or_code": "91110105MA0012345X",
            "legal_representative": "李四",
            "legal_rep_title": "法定代表人",
            "domicile": "北京市海淀区中关村南大街2号",
        },
        {
            "name": "王五",
            "id_card_or_code": "",
            "domicile": "",
        },
    ]
    multi_text = format_party_blocks(multi_p, role_label="被告", default_name="")
    assert "被告一：北京科技有限公司" in multi_text
    assert "统一社会信用代码：91110105MA0012345X" in multi_text
    assert "法定代表人：李四" in multi_text
    assert "被告二：王五" in multi_text
    assert "公民身份号码：____________________________________" in multi_text


def test_normalizer_blank_line_compression():
    """验证连续空行压缩逻辑。"""
    raw_md = (
        "# 民事起诉状\n\n\n\n\n"
        "原告：张三\n\n\n\n"
        "诉讼请求：\n\n\n"
        "1. 判决还款。\n\n\n\n\n"
        "事实与理由：\n\n\n"
        "借款事实明确。\n"
    )
    res = normalize_document_markdown(raw_md)
    # 不应该存在连续 3 个以上的换行
    assert "\n\n\n" not in res.client_facing
    assert "\n\n\n" not in res.model_facing["clean_markdown"]


def test_normalizer_format_options():
    """验证 DocumentFormatOptions 开关控制。"""
    raw_md = (
        "# 民事起诉状\n\n"
        "原告：张三\n\n"
        "事实与理由：于202[X]年发生。\n\n"
        "具状人：张三\n2026年11月11日\n"
    )

    # 关闭居中大标题与落款转换
    opts = DocumentFormatOptions(
        normalize_headings=False,
        normalize_closings=False,
        normalize_placeholders=False,
    )
    res = normalize_document_markdown(raw_md, options=opts)

    # 不生成居中容器
    assert '<div align="center">' not in res.client_facing
    # 不生成右对齐容器
    assert '<div align="right">' not in res.client_facing
    # 占位符不被替换
    assert "202[X]年" in res.client_facing


def test_normalizer_performance_and_large_doc():
    """验证 1 万字大文本在 15ms 内完成规整，且满足幂等性。"""
    # 构造 1 万字大文本
    paragraph = "原告张三与被告李四于2023年签订借款合同，被告向原告借款并承诺于2024年偿还本息，但到期后被告未履行还款义务。" * 200
    large_md = (
        "# 民事起诉状\n\n"
        "原告：张三，住北京市朝阳区。\n"
        "被告：李四，住上海市浦东新区。\n\n"
        "诉讼请求：\n"
        "1. 判令被告偿还本金100万元及利息；\n"
        "2. 本案诉讼费由被告承担。\n\n"
        "事实与理由：\n\n"
        f"{paragraph}\n\n"
        "此致\n"
        "北京市朝阳区人民法院\n\n"
        "具状人：张三\n"
        "2026年11月11日\n"
    )

    assert len(large_md) > 5000

    # 首次执行
    res1 = normalize_document_markdown(large_md, doc_title="民事起诉状")
    assert res1.elapsed_ms < 15.0, f"规整耗时应小于 15ms，当前为 {res1.elapsed_ms}ms"

    # 二次执行幂等性
    res2 = normalize_document_markdown(res1.client_facing, doc_title="民事起诉状")
    assert res1.client_facing == res2.client_facing
    assert res1.model_facing["word_count"] == res2.model_facing["word_count"]


def test_normalizer_section_subheadings_centering_and_strip_colon():
    """验证法定正文大标题（诉讼请求/事实与理由）的确定性居中规整、冒号剥离与二次幂等。"""
    raw_md = (
        "# 民事起诉状\n\n"
        "原告：张三\n"
        "被告：李四\n\n"
        "### 诉讼请求：\n"
        "1. 判令被告清偿借款本金 50,000 元。\n\n"
        "事实与理由：\n"
        "被告于2023年向原告借款，出具借条一份...\n\n"
        "此致\n"
        "朝阳区人民法院\n\n"
        "具状人：张三\n"
        "2026年11月11日\n"
    )

    res1 = normalize_document_markdown(raw_md, doc_title="民事起诉状")

    # 1. 验证诉讼请求与事实与理由均被居中容器包裹
    assert '<div align="center">\n**诉讼请求**\n</div>' in res1.client_facing
    assert '<div align="center">\n**事实与理由**\n</div>' in res1.client_facing

    # 2. 验证冒号与 Markdown 井号已被彻底剥除
    assert "### 诉讼请求" not in res1.client_facing
    assert "诉讼请求：" not in res1.client_facing
    assert "事实与理由：" not in res1.client_facing

    # 3. 验证模型面依然能提取出诉讼请求要素
    assert len(res1.model_facing["claims_summary"]) == 1
    assert "清偿借款本金" in res1.model_facing["claims_summary"][0]

    # 4. 验证严格幂等性（重复规整不产生多余标签与格式漂移）
    res2 = normalize_document_markdown(res1.client_facing, doc_title="民事起诉状")
    assert res1.client_facing == res2.client_facing
    assert res2.client_facing.count('<div align="center">\n**诉讼请求**\n</div>') == 1
    assert res2.client_facing.count('<div align="center">\n**事实与理由**\n</div>') == 1


def test_normalizer_section_subheadings_safe_guards():
    """验证“宁可少转，也不能转错”：代码块/表格/引用块/序号大纲/正文非标题语句绝对不被误转。"""
    raw_md = (
        "# 民事起诉状\n\n"
        "原告：张三\n"
        "被告：李四\n\n"
        "```python\n"
        "# 这是一个代码块\n"
        "诉讼请求：\n"
        "```\n\n"
        "| 栏目 | 诉讼请求 |\n"
        "| --- | --- |\n"
        "| 1 | 事实与理由 |\n\n"
        "> 诉讼请求：引用块内容\n\n"
        "一、诉讼请求：\n"
        "带序号的大纲结构保持原样。\n\n"
        "<center>**诉讼请求**</center>\n"
        "1. 判令被告还款。\n\n"
        "原告特此说明，诉讼请求合理合法，借款事实清楚。\n\n"
        "<div align=\"center\">\n**事实与理由：**\n</div>\n"
        "双方于2023年建立合作关系，根据事实与理由提出赔偿。\n\n"
        "此致\n"
        "某某法院\n\n"
        "具状人：张三\n"
        "2026年11月11日\n"
    )

    res = normalize_document_markdown(raw_md, doc_title="民事起诉状")

    # 1. <center> 被规范化为 <div align="center">
    assert "<center>" not in res.client_facing
    assert "</center>" not in res.client_facing
    assert '<div align="center">\n**诉讼请求**\n</div>' in res.client_facing

    # 2. 已有 <div align="center"> 内部冒号被剥除
    assert '<div align="center">\n**事实与理由**\n</div>' in res.client_facing

    # 3. 正文普通陈述语句未被破坏
    assert "原告特此说明，诉讼请求合理合法，借款事实清楚。" in res.client_facing
    assert "双方于2023年建立合作关系，根据事实与理由提出赔偿。" in res.client_facing

    # 4. 宁可少转，也不能转错：代码块/表格/引用块/序号大纲原样保留，绝对未被加上居中容器
    assert "```python\n# 这是一个代码块\n诉讼请求：\n```" in res.client_facing
    assert "| 栏目 | 诉讼请求 |" in res.client_facing
    assert "> 诉讼请求：引用块内容" in res.client_facing
    assert "一、诉讼请求：" in res.client_facing


def test_normalizer_closing_conservative_no_loss():
    """验证落款规整保守性：多当事人与代理人绝不被吞噬，身份标签绝不被篡改。"""
    raw_md = (
        "# 民事起诉状\n\n"
        "原告：张三\n"
        "原告：李四\n"
        "被告：王五\n\n"
        "<div align=\"center\">\n**诉讼请求**\n</div>\n"
        "1. 判令被告还款。\n\n"
        "<div align=\"center\">\n**事实与理由**\n</div>\n"
        "借款事实清楚。\n\n"
        "此致\n"
        "北京市朝阳区人民法院\n\n"
        "具状人：张三\n"
        "具状人：李四\n"
        "代理人：北京市某某律师事务所 王律师\n"
        "2026年11月11日\n"
    )

    res = normalize_document_markdown(raw_md, doc_title="民事起诉状")

    # 1. 验证落款块被包裹为右对齐
    assert '<div align="right">' in res.client_facing

    # 2. 宁可少转，也不能转错：多当事人 100% 完整保留，绝未被单一具状人覆盖
    assert "具状人：张三" in res.client_facing
    assert "具状人：李四" in res.client_facing
    assert "代理人：北京市某某律师事务所 王律师" in res.client_facing

    # 3. 日期被正确转换为中文大写公文日期
    assert "二〇二六年十一月十一日" in res.client_facing



