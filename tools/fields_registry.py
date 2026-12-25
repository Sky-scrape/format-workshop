"""补录字段、首页脚注字段与语义块映射的单一真源（Single Source of Truth）。

以前这组映射分别硬编码在 4 个模块里：
  - details_helper.py：DETAIL_FIELDS / FOOTER_FIELDS / MISSING_TO_FIELD
  - apply_details.py：FIELD_SPEC / FOOTER_FIELDS / FOOTER_PLACEMENT / LABEL_KEY
  - render_from_ir.py：SEMANTIC
  - preflight.py：SEMANTIC（手动复制）

新增或调整任一要件时，只需改本文件的声明表，各下游视图（网页补录、注入锚点、
标签查表、渲染与体检语义）自动同步派生。
"""

from __future__ import annotations

from dataclasses import dataclass


@dataclass(frozen=True)
class DetailFieldSpec:
    """可由用户补录并注入正文的要件定义。"""

    key: str                                    # 表单字段键（details.json）
    ir_type: str                                # 注入后的 Paper IR block.type
    lang: str                                   # "zh" | "en"
    label: str                                  # 补录页中文标签
    hint: str                                   # 补录页输入提示
    rule_block: tuple[str, str | None]          # 规则集 blocks[] 中的 (type, lang)
    anchors: tuple[tuple[str, str], ...]        # apply_details 插入锚点候选 (ir_type, lang)


@dataclass(frozen=True)
class FooterFieldSpec:
    """首页脚注（或作者页）个人信息字段定义。"""

    key: str                                    # 表单字段键（details.json）
    label: str                                  # 补录页中文标签
    prefix: str                                 # 注入脚注时使用的中文前缀
    hint: str                                   # 补录页输入提示
    personal_field_id: str                      # 规则集 personal_fields[].id


# 展示顺序即注入顺序。
DETAIL_FIELD_SPECS: tuple[DetailFieldSpec, ...] = (
    DetailFieldSpec(
        key="affiliation_zh",
        ir_type="affiliations",
        lang="zh",
        label="作者单位",
        hint="多位作者用分号分隔，按署名顺序",
        rule_block=("affiliations", None),
        anchors=(("front_matter", "zh"),),
    ),
    DetailFieldSpec(
        key="classification",
        ir_type="classification",
        lang="zh",
        label="分类号",
        hint="按该刊要求填写，例如 JEL: E62; O17; D22",
        rule_block=("classification_code", None),
        anchors=(("keywords", "zh"), ("abstract", "zh")),
    ),
    DetailFieldSpec(
        key="english_title",
        ir_type="english_title",
        lang="en",
        label="英文标题",
        hint="",
        rule_block=("title", "en"),
        anchors=(("classification", "zh"), ("keywords", "zh"), ("abstract", "zh")),
    ),
    DetailFieldSpec(
        key="english_authors",
        ir_type="english_authors",
        lang="en",
        label="英文作者",
        hint="按署名顺序，通常用拼音姓大写或全拼",
        rule_block=("authors", "en"),
        anchors=(("english_title", "en"), ("front_matter", "zh")),
    ),
    DetailFieldSpec(
        key="english_affiliation",
        ir_type="english_affiliations",
        lang="en",
        label="英文单位",
        hint="",
        rule_block=("affiliations", "en"),
        anchors=(("english_authors", "en"), ("english_title", "en")),
    ),
    DetailFieldSpec(
        key="english_abstract",
        ir_type="english_abstract",
        lang="en",
        label="英文摘要",
        hint="请粘贴你已确定的译文；工具不会替你翻译或改写",
        rule_block=("abstract", "en"),
        anchors=(("english_affiliations", "en"), ("english_title", "en")),
    ),
    DetailFieldSpec(
        key="english_keywords",
        ir_type="english_keywords",
        lang="en",
        label="英文关键词",
        hint="分号分隔，与该刊英文摘要配套",
        rule_block=("keywords", "en"),
        anchors=(("english_abstract", "en"), ("english_title", "en")),
    ),
    DetailFieldSpec(
        key="english_classification",
        ir_type="classification",
        lang="en",
        label="英文分类号",
        hint="个别刊要求与中文分类号并列的英文分类号，例如 JEL: E62; O17; D22",
        rule_block=("classification_code", "en"),
        anchors=(("english_keywords", "en"), ("english_abstract", "en"), ("english_title", "en")),
    ),
)

FOOTER_FIELD_SPECS: tuple[FooterFieldSpec, ...] = (
    FooterFieldSpec(
        key="funding",
        label="基金项目",
        prefix="基金项目：",
        hint="写在首页脚注，例：国家自然科学基金青年项目（72003012）",
        personal_field_id="funding_info",
    ),
    FooterFieldSpec(
        key="author_bio",
        label="作者简介",
        prefix="作者简介：",
        hint="写在首页脚注，例：作者姓名，男，经济学博士，研究方向……",
        personal_field_id="author_bio",
    ),
    FooterFieldSpec(
        key="corresponding",
        label="通讯作者",
        prefix="通讯作者：",
        hint="如需在首页注明，例：作者姓名，邮箱 xxx@example.com",
        personal_field_id="corresponding_author",
    ),
)

# ---- 派生视图：保持与各模块既有契约完全一致 ----

# 供 details_helper / app 使用：(key, ir_type, lang, label, hint)
DETAIL_FIELDS: list[tuple[str, str, str, str, str]] = [
    (f.key, f.ir_type, f.lang, f.label, f.hint) for f in DETAIL_FIELD_SPECS
]

# 供 details_helper 使用：(key, label, hint)
FOOTER_FIELDS_UI: list[tuple[str, str, str]] = [
    (f.key, f.label, f.hint) for f in FOOTER_FIELD_SPECS
]

# 供 apply_details 使用：(key, prefix)
FOOTER_FIELDS_INJECT: list[tuple[str, str]] = [
    (f.key, f.prefix) for f in FOOTER_FIELD_SPECS
]

# 供 apply_details 使用：首页脚注字段 → personal_fields[].id
FOOTER_PLACEMENT: dict[str, str] = {
    f.key: f.personal_field_id for f in FOOTER_FIELD_SPECS
}

# 供 apply_details 使用：(key, ir_type, lang, anchors_list)
FIELD_SPEC: list[tuple[str, str, str, list[tuple[str, str]]]] = [
    (f.key, f.ir_type, f.lang, list(f.anchors)) for f in DETAIL_FIELD_SPECS
]

# 供 apply_details 使用：(ir_type, lang) → 规则集 blocks[] 的 (type, lang)
LABEL_KEY: dict[tuple[str, str], tuple[str, str | None]] = {
    (f.ir_type, f.lang): f.rule_block for f in DETAIL_FIELD_SPECS
}

# 供 details_helper 缺件判定使用：规则集 (block_type, lang) → 补录字段 key
# 注意：affiliations 中文版在 compliance_report 中带 lang="zh"，其余沿用 rule_block；
# 另补两条不落正文块的特殊字段（corresponding_author / author_note）。
MISSING_TO_FIELD: dict[tuple[str, str | None], str] = {
    (
        ("affiliations", "zh") if f.key == "affiliation_zh" else f.rule_block
    ): f.key
    for f in DETAIL_FIELD_SPECS
}
MISSING_TO_FIELD.update({
    ("corresponding_author", None): "corresponding",
    ("author_note", None): "author_bio",
})

# 用户补录后注入的语义块 → (规则集 typography 键, 对齐, 加粗)
# 渲染器（render_from_ir）与版式体检（preflight）共用同一份映射，杜绝口径漂移。
SEMANTIC: dict[str, tuple[str, str, bool]] = {
    "affiliations": ("authors", "center", False),
    "english_authors": ("authors", "center", False),
    "english_affiliations": ("abstract", "center", False),
    "classification": ("abstract", "left", False),
    "english_title": ("title", "center", False),
    "english_abstract": ("abstract", "both", False),
    "english_keywords": ("abstract", "both", False),
}
