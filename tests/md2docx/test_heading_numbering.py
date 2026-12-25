"""Multi-level heading numbering option."""

from __future__ import annotations

import pytest
from docx.oxml.ns import qn

from docx_helpers import assert_document_integrity, load
from skills.md2docx.scripts.markdown_to_word import main


def _num_pr(paragraph):
    pPr = paragraph._p.pPr
    if pPr is None:
        return None
    numPr = pPr.find(qn("w:numPr"))
    if numPr is None:
        return None
    ilvl = numPr.find(qn("w:ilvl"))
    numId = numPr.find(qn("w:numId"))
    assert ilvl is not None and numId is not None
    return int(ilvl.get(qn("w:val"))), int(numId.get(qn("w:val")))


def _heading_paragraphs(document):
    return [
        paragraph
        for paragraph in document.paragraphs
        if paragraph.style.name.startswith("Heading")
    ]


def test_heading_numbering_adds_hierarchical_num_pr(convert):
    result = convert(
        "# 概述\n\n## 背景\n\n### 目标\n",
        multi_level_headings=True,
    )
    document = load(result.output_path)
    headings = _heading_paragraphs(document)

    assert [paragraph.text for paragraph in headings] == ["概述", "背景", "目标"]
    assert [_num_pr(paragraph)[0] for paragraph in headings] == [0, 1, 2]
    assert len({_num_pr(paragraph)[1] for paragraph in headings}) == 1
    assert_document_integrity(result.output_path)


def test_heading_numbering_defines_decimal_levels_without_indent(convert):
    result = convert(
        "# 一\n\n## 二\n\n### 三\n",
        multi_level_headings=True,
    )
    document = load(result.output_path)
    numbering = document.part.numbering_part.element

    num_id = _num_pr(_heading_paragraphs(document)[0])[1]
    num = next(
        element
        for element in numbering.findall(qn("w:num"))
        if int(element.get(qn("w:numId"))) == num_id
    )
    abstract_id = int(num.find(qn("w:abstractNumId")).get(qn("w:val")))
    abstract = next(
        element
        for element in numbering.findall(qn("w:abstractNum"))
        if int(element.get(qn("w:abstractNumId"))) == abstract_id
    )

    levels = abstract.findall(qn("w:lvl"))
    level_texts = [
        level.find(qn("w:lvlText")).get(qn("w:val")) for level in levels
    ]
    assert level_texts == [
        "%1.",
        "%1.%2.",
        "%1.%2.%3.",
        "%1.%2.%3.%4.",
        "%1.%2.%3.%4.%5.",
        "%1.%2.%3.%4.%5.%6.",
    ]
    for level in levels:
        indent = level.find(qn("w:pPr")).find(qn("w:ind"))
        assert indent.get(qn("w:left")) == "0"
        assert indent.get(qn("w:firstLine")) == "0"


@pytest.mark.parametrize(
    ("heading", "expected"),
    [
        ("## 1.1 背景", "背景"),
        ("## 1.1. 背景", "背景"),
        ("## 1.1.1 背景", "背景"),
        ("## 1 后端接入", "后端接入"),
        ("## 12 授权", "授权"),
        ("## 1、背景", "背景"),
        ("## 一、背景", "背景"),
        ("## （一）背景", "背景"),
        ("## 第1章 背景", "背景"),
        ("## 第一章：背景", "背景"),
        ("## A. 背景", "背景"),
    ],
)
def test_heading_prefix_is_stripped(convert, heading, expected):
    result = convert(f"{heading}\n\n正文\n", multi_level_headings=True)
    document = load(result.output_path)
    heading_paragraph = _heading_paragraphs(document)[0]

    assert heading_paragraph.text == expected
    assert _num_pr(heading_paragraph) is not None


def test_year_like_heading_is_not_stripped(convert):
    result = convert("## 2026 年规划\n\n正文\n", multi_level_headings=True)
    heading = _heading_paragraphs(load(result.output_path))[0]

    assert heading.text == "2026 年规划"


def test_cover_heading_keeps_prefix_and_is_not_numbered(convert):
    result = convert(
        "# 1. 文档标题\n\n## 1.1 章节\n\n正文\n",
        cover=True,
        multi_level_headings=True,
    )
    document = load(result.output_path)

    assert document.paragraphs[0].text == "1. 文档标题"
    assert _num_pr(document.paragraphs[0]) is None

    heading = _heading_paragraphs(document)[0]
    assert heading.text == "章节"
    assert _num_pr(heading)[0] == 0


def test_numbering_is_disabled_by_default(convert):
    result = convert("# 1.1 标题\n\n正文\n")
    document = load(result.output_path)
    heading = _heading_paragraphs(document)[0]

    assert heading.text == "1.1 标题"
    assert _num_pr(heading) is None


def test_cli_multi_level_headings(tmp_path):
    output = tmp_path / "numbered.docx"
    exit_code = main(
        [
            "--markdown-content",
            "# 1. 标题\n\n## 1.1 小节\n\n正文\n",
            "--output",
            str(output),
            "--multi-level-headings",
            "--mermaid",
            "skip",
        ]
    )

    assert exit_code == 0
    document = load(output)
    headings = _heading_paragraphs(document)
    assert [paragraph.text for paragraph in headings] == ["标题", "小节"]
    assert [_num_pr(paragraph)[0] for paragraph in headings] == [0, 1]
