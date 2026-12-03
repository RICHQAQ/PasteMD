# -*- coding: utf-8 -*-
"""HTML 公式恢复与 LaTeX 编号/简写改写回归测试"""

from __future__ import annotations

import io
import shutil
import subprocess
import zipfile
from pathlib import Path

import pytest

PROJECT_ROOT = Path(__file__).resolve().parent.parent
LUA_LATEX_REPLACEMENTS = PROJECT_ROOT / "pastemd" / "lua" / "latex-replacements.lua"
LUA_RECOVER_HTML_MATH = PROJECT_ROOT / "pastemd" / "lua" / "recover-html-math.lua"

PANDOC = shutil.which("pandoc")

MD_INPUT_FORMAT = "markdown+tex_math_dollars+raw_tex+tex_math_double_backslash+tex_math_single_backslash"
HTML_INPUT_FORMAT = "html+tex_math_dollars+raw_tex+tex_math_double_backslash+tex_math_single_backslash"


def _run_pandoc(
    content: str,
    *,
    input_format: str,
    output_format: str,
    lua_filters: list[Path],
) -> tuple[bytes, str]:
    cmd = [PANDOC, "-f", input_format, "-t", output_format, "-o", "-"]
    for lua_filter in lua_filters:
        cmd.extend(["--lua-filter", str(lua_filter)])
    result = subprocess.run(
        cmd,
        input=content.encode("utf-8"),
        capture_output=True,
        check=True,
    )
    stderr = result.stderr.decode("utf-8", "ignore")
    return result.stdout, stderr


def _docx_xml(docx_bytes: bytes) -> str:
    with zipfile.ZipFile(io.BytesIO(docx_bytes)) as zf:
        return zf.read("word/document.xml").decode("utf-8")


@pytest.mark.skipif(PANDOC is None, reason="pandoc 不可用")
def test_docx_preserves_tag_and_normalizes_unbraced_frac():
    md = (
        "$$\n"
        r"H^{(l+1)}=\sigma\!\left(\widetilde D^{-\frac12}" "\n"
        r"\widetilde A\widetilde D^{-\frac12}H^{(l)}W^{(l)}\right)," "\n"
        r"\quad \widetilde A=A+I,\quad" "\n"
        r"\widetilde D_{ii}=\sum_j\widetilde A_{ij}." "\n"
        r"\tag{2}" "\n"
        "$$\n"
    )
    stdout, stderr = _run_pandoc(
        md,
        input_format=MD_INPUT_FORMAT,
        output_format="docx",
        lua_filters=[LUA_LATEX_REPLACEMENTS],
    )
    assert "Could not convert" not in stderr
    xml = _docx_xml(stdout)
    assert "<m:oMathPara>" in xml
    assert "<m:oMath>" in xml
    assert "(2)" in xml


@pytest.mark.skipif(PANDOC is None, reason="pandoc 不可用")
def test_docx_preserves_starred_tag_without_extra_parens():
    md = "$$x + y = z \\tag*{Eq-A}$$\n"
    stdout, stderr = _run_pandoc(
        md,
        input_format=MD_INPUT_FORMAT,
        output_format="docx",
        lua_filters=[LUA_LATEX_REPLACEMENTS],
    )
    assert "Could not convert" not in stderr
    xml = _docx_xml(stdout)
    assert "<m:oMathPara>" in xml
    assert "Eq-A" in xml
    assert "(Eq-A)" not in xml


@pytest.mark.skipif(PANDOC is None, reason="pandoc 不可用")
def test_latex_output_keeps_native_tag_command():
    md = "$$x + y = z \\tag{2}$$\n"
    stdout, stderr = _run_pandoc(
        md,
        input_format=MD_INPUT_FORMAT,
        output_format="latex",
        lua_filters=[LUA_LATEX_REPLACEMENTS],
    )
    assert "Could not convert" not in stderr
    latex_out = stdout.decode("utf-8")
    assert r"\tag{2}" in latex_out


@pytest.mark.skipif(PANDOC is None, reason="pandoc 不可用")
def test_html_multidiv_display_math_is_recovered():
    html = (
        "<div>$$</div>"
        r"<div>H^{(l+1)}=\sigma\!\left(\widetilde D^{-\frac12}</div>"
        r"<div>\widetilde A\widetilde D^{-\frac12}H^{(l)}W^{(l)}\right),</div>"
        r"<div>\quad \widetilde A=A+I,\quad</div>"
        r"<div>\widetilde D_{ii}=\sum_j\widetilde A_{ij}.</div>"
        r"<div>\tag{2}</div>"
        "<div>$$</div>"
    )
    stdout, stderr = _run_pandoc(
        html,
        input_format=HTML_INPUT_FORMAT,
        output_format="docx",
        lua_filters=[LUA_RECOVER_HTML_MATH, LUA_LATEX_REPLACEMENTS],
    )
    assert "Could not convert" not in stderr
    xml = _docx_xml(stdout)
    assert "<m:oMathPara>" in xml
    assert "<m:oMath>" in xml
    assert "(2)" in xml
    assert "$$" not in xml


@pytest.mark.skipif(PANDOC is None, reason="pandoc 不可用")
def test_html_cross_span_and_spaced_inline_math_are_recovered():
    html = (
        '<p><span lang="ZH-CN">第$</span><span lang="EN-US">l</span><span lang="ZH-CN">$层</span></p>'
        '<p><span class="a">$</span><span class="b">l+1</span><span class="c">$</span></p>'
        '<p>带空格公式：第 $ l $ 层与 $ l + 1 $ 层，分数 $\\frac12$。</p>'
    )
    stdout, stderr = _run_pandoc(
        html,
        input_format=HTML_INPUT_FORMAT,
        output_format="docx",
        lua_filters=[LUA_RECOVER_HTML_MATH, LUA_LATEX_REPLACEMENTS],
    )
    assert "Could not convert" not in stderr
    xml = _docx_xml(stdout)
    assert xml.count("<m:oMath>") == 5
    assert "$l$" not in xml
    assert "$l+1$" not in xml


@pytest.mark.skipif(PANDOC is None, reason="pandoc 不可用")
def test_html_currency_text_is_not_converted_to_math():
    html = "<p>价格 $100 和 $200，以及 $ 100 和 $ 200，单价 $50。</p>"
    stdout, stderr = _run_pandoc(
        html,
        input_format=HTML_INPUT_FORMAT,
        output_format="docx",
        lua_filters=[LUA_RECOVER_HTML_MATH, LUA_LATEX_REPLACEMENTS],
    )
    assert "Could not convert" not in stderr
    xml = _docx_xml(stdout)
    assert "<m:oMath>" not in xml
    assert "$100" in xml
    assert "$200" in xml
