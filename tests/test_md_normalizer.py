# -*- coding: utf-8 -*-
"""Markdown 规范化回归测试：块引用内的列表需要空行分隔。"""

import shutil
import subprocess

import pytest

from pastemd.utils.md_normalizer import normalize_markdown

PANDOC = shutil.which("pandoc")


def test_blockquote_list_gets_blank_quote_line():
    md = "> **标题**\n> - 第一项\n> - 第二项\n"
    out = normalize_markdown(md)
    assert out == "> **标题**\n>\n> - 第一项\n> - 第二项\n"


def test_blockquote_ordered_list_gets_blank_quote_line():
    md = "> 说明文字\n> 1. 第一项\n> 2. 第二项\n"
    out = normalize_markdown(md)
    assert out == "> 说明文字\n>\n> 1. 第一项\n> 2. 第二项\n"


def test_nested_blockquote_list_gets_blank_quote_line():
    md = "> > 说明文字\n> > - 第一项\n"
    out = normalize_markdown(md)
    assert out == "> > 说明文字\n> >\n> > - 第一项\n"


def test_blockquote_list_with_blank_line_unchanged():
    md = "> **标题**\n>\n> - 第一项\n> - 第二项\n"
    assert normalize_markdown(md) == md


def test_blockquote_plain_lines_unchanged():
    md = "> 第一行\n> 第二行\n"
    assert normalize_markdown(md) == md


@pytest.mark.skipif(PANDOC is None, reason="pandoc 不可用")
def test_blockquote_list_parsed_as_list_by_pandoc():
    md = normalize_markdown("> **标题**\n> - 第一项\n> - 第二项\n")
    result = subprocess.run(
        [
            PANDOC,
            "-f",
            "markdown+tex_math_dollars+raw_tex+tex_math_double_backslash+tex_math_single_backslash",
            "-t",
            "native",
        ],
        input=md.encode("utf-8"),
        capture_output=True,
    )
    assert result.returncode == 0
    native = result.stdout.decode("utf-8", "ignore")
    assert "BlockQuote" in native
    assert "BulletList" in native
