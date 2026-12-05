# -*- coding: utf-8 -*-
"""HTML 公式恢复与 LaTeX 编号/简写改写回归测试"""

from __future__ import annotations

import html as htmllib
import io
import re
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


def _docx_text(xml: str) -> str:
    return "".join(htmllib.unescape(t) for t in re.findall(r"<w:t[^>]*>([^<]*)</w:t>", xml))


def _docx_math_text(xml: str) -> str:
    return "".join(htmllib.unescape(t) for t in re.findall(r"<m:t[^>]*>([^<]*)</m:t>", xml))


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


# 高风险 R1：英文技术正文中成对字面 $ 不得被转成行内公式
@pytest.mark.skipif(PANDOC is None, reason="pandoc 不可用")
def test_html_english_dollar_variables_are_not_converted_to_math():
    html = (
        "<p>Set $HOME and $PATH before running.</p>"
        "<p>Use ${name} and ${id} placeholders.</p>"
        "<p>Bought $AAPL, $MSFT and $GOOG today.</p>"
        "<p>Run $ npm install $ to set up.</p>"
    )
    stdout, stderr = _run_pandoc(
        html,
        input_format=HTML_INPUT_FORMAT,
        output_format="docx",
        lua_filters=[LUA_RECOVER_HTML_MATH, LUA_LATEX_REPLACEMENTS],
    )
    assert "Could not convert" not in stderr
    xml = _docx_xml(stdout)
    text = _docx_text(xml)
    assert "<m:oMath>" not in xml
    assert "$HOME and $PATH" in text
    assert "${name} and ${id}" in text
    assert "$AAPL, $MSFT" in text
    assert "$ npm install $" in text


# 高风险 R2a：装饰性 $$ 包裹的正文必须保持正文
@pytest.mark.skipif(PANDOC is None, reason="pandoc 不可用")
def test_html_decorative_display_dollars_keep_wrapping_prose():
    html = (
        "<div><p>$$</p>"
        "<div><p>这是 WordSection1 的说明文字。</p><p>正文不应被当成公式。</p></div>"
        "<p>$$</p></div>"
    )
    stdout, stderr = _run_pandoc(
        html,
        input_format=HTML_INPUT_FORMAT,
        output_format="docx",
        lua_filters=[LUA_RECOVER_HTML_MATH],
    )
    assert "Could not convert" not in stderr
    xml = _docx_xml(stdout)
    text = _docx_text(xml)
    assert "<m:oMath>" not in xml
    assert "WordSection1" in text
    assert "正文不应被当成公式" in text


# 高风险 R2b：未配对 $$ 级联不得吞掉正文，也不得错位配对
@pytest.mark.skipif(PANDOC is None, reason="pandoc 不可用")
def test_html_unpaired_display_dollars_do_not_swallow_prose():
    html = "<p>$$</p><p>a=1$$</p><p>正文段落。</p><p>$$</p><p>b=2</p><p>$$</p>"
    stdout, stderr = _run_pandoc(
        html,
        input_format=HTML_INPUT_FORMAT,
        output_format="docx",
        lua_filters=[LUA_RECOVER_HTML_MATH],
    )
    assert "Could not convert" not in stderr
    xml = _docx_xml(stdout)
    text = _docx_text(xml)
    assert "正文段落。" in text
    assert "a=1$$" in text
    assert "b=2" in text
    assert xml.count("<m:oMath>") == 0


# 高风险 R2 配套：被拒的 $$ 对整体跳过后，后续完整公式仍能按原配对恢复
@pytest.mark.skipif(PANDOC is None, reason="pandoc 不可用")
def test_html_display_pair_rejection_keeps_parity():
    html = (
        "<div>$$</div><div>以下数据仅供参考。</div><div>$$</div>"
        "<div>2023</div>"
        "<div>$$</div><div>\\alpha=\\beta</div><div>$$</div>"
    )
    stdout, stderr = _run_pandoc(
        html,
        input_format=HTML_INPUT_FORMAT,
        output_format="docx",
        lua_filters=[LUA_RECOVER_HTML_MATH],
    )
    assert "Could not convert" not in stderr
    xml = _docx_xml(stdout)
    assert "2023" in _docx_text(xml)
    assert xml.count("<m:oMath>") == 1
    assert "α=β" in _docx_math_text(xml)


# 校验不得误杀常见教材公式（含 = / 运算符 / 反斜杠命令）
@pytest.mark.skipif(PANDOC is None, reason="pandoc 不可用")
def test_html_display_math_common_formulas_are_recovered():
    html = (
        "<div>$$</div><div>E = mc^2</div><div>$$</div>"
        "<div>$$</div><div>F = ma</div><div>$$</div>"
        "<div>$$</div><div>\\int_0^1 x^2 dx</div><div>$$</div>"
        "<div>$$</div><div>\\frac{1}{2}mv^2</div><div>$$</div>"
        "<p>函数 $ ax^2+bx+c $ 的图像。</p>"
    )
    stdout, stderr = _run_pandoc(
        html,
        input_format=HTML_INPUT_FORMAT,
        output_format="docx",
        lua_filters=[LUA_RECOVER_HTML_MATH],
    )
    assert "Could not convert" not in stderr
    xml = _docx_xml(stdout)
    assert xml.count("<m:oMath>") == 5


# R1 加固：被拒配对整对跳过后，闭合 $ 不得与后续 $ 移位配对
@pytest.mark.skipif(PANDOC is None, reason="pandoc 不可用")
def test_html_rejected_pair_does_not_shift_to_later_dollars():
    html = (
        "<p>Use $HOME and $PATH=/bin for $x.</p>"
        "<p>Take $ max $ and site/a here $page.</p>"
    )
    stdout, stderr = _run_pandoc(
        html,
        input_format=HTML_INPUT_FORMAT,
        output_format="docx",
        lua_filters=[LUA_RECOVER_HTML_MATH],
    )
    assert "Could not convert" not in stderr
    xml = _docx_xml(stdout)
    text = _docx_text(xml)
    assert "<m:oMath>" not in xml
    assert "$PATH=/bin for $x" in text
    assert "and site/a here $page" in text


# R2 加固：单段落 span 拆分的装饰性 $$ 包裹正文必须保持正文
@pytest.mark.skipif(PANDOC is None, reason="pandoc 不可用")
def test_html_single_paragraph_split_display_dollars_keep_prose():
    html = (
        "<p><span>$$</span>本节要点不是公式<span>$$</span></p>"
        "<p><span>$$</span><span>注</span><span>$$</span></p>"
    )
    stdout, stderr = _run_pandoc(
        html,
        input_format=HTML_INPUT_FORMAT,
        output_format="docx",
        lua_filters=[LUA_RECOVER_HTML_MATH],
    )
    assert "Could not convert" not in stderr
    xml = _docx_xml(stdout)
    text = _docx_text(xml)
    assert "<m:oMath>" not in xml
    assert "本节要点不是公式" in text
    assert "$$注$$" in text


# R2 加固：单段落 span 拆分的合法公式仍能恢复，分隔词不被卷入
@pytest.mark.skipif(PANDOC is None, reason="pandoc 不可用")
def test_html_single_paragraph_split_display_math_still_recovered():
    html = (
        "<p><span>$$</span>E = mc^2<span>$$</span></p>"
        "<p><span>$$</span><span>a</span><span>$$</span> 与 "
        "<span>$$</span><span>b</span><span>$$</span></p>"
    )
    stdout, stderr = _run_pandoc(
        html,
        input_format=HTML_INPUT_FORMAT,
        output_format="docx",
        lua_filters=[LUA_RECOVER_HTML_MATH],
    )
    assert "Could not convert" not in stderr
    xml = _docx_xml(stdout)
    assert xml.count("<m:oMath>") == 3
    assert "与" in _docx_text(xml)
