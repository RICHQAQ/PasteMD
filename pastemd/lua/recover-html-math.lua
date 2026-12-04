-- 恢复 HTML 输入中未被 Pandoc html+tex_math_dollars 解析的 LaTeX 公式节点。
--
-- 常见场景：
-- 1. 块级 $$ ... $$ 被拆分在多个 <div>/<p> 块中（如 <div>$$</div><div>...</div><div>$$</div>）
-- 2. 行内 $ ... $ 被带属性的 <span> 拆开（如 <span lang="ZH-CN">第$</span><span lang="EN-US">l</span><span lang="ZH-CN">$层</span>）
-- 3. 行内 $ ... $ 内侧带有多余空格（如 $ l $、$ l + 1 $），与 Markdown 预处理的空格修复保持一致

local function trim(s)
  return (s:gsub("^%s+", ""):gsub("%s+$", ""))
end

-- 将仅由纯文本、Span 和换行组成的行内列表还原为原始字符串；若含其他富文本节点则返回 nil
local function inlines_to_plain_text(inlines)
  local parts = {}
  for _, inl in ipairs(inlines) do
    if inl.t == "Str" then
      parts[#parts + 1] = inl.text
    elseif inl.t == "Space" then
      parts[#parts + 1] = " "
    elseif inl.t == "SoftBreak" or inl.t == "LineBreak" then
      parts[#parts + 1] = "\n"
    elseif inl.t == "Span" then
      local sub = inlines_to_plain_text(inl.content)
      if not sub then
        return nil
      end
      parts[#parts + 1] = sub
    else
      return nil
    end
  end
  return table.concat(parts)
end

-- 将仅由纯文本组成的 Para/Plain/Div 还原为原始字符串；若含其他富文本节点则返回 nil
local function block_to_plain_text(blk)
  if blk.t == "Para" or blk.t == "Plain" then
    return inlines_to_plain_text(blk.content)
  elseif blk.t == "Div" then
    local parts = {}
    for _, sub in ipairs(blk.content) do
      local txt = block_to_plain_text(sub)
      if not txt then
        return nil
      end
      parts[#parts + 1] = txt
    end
    return table.concat(parts, "\n")
  end
  return nil
end

-- 将普通文本拆回 Pandoc 行内节点（保留空格与换行）
local function append_plain_text(out, s)
  if s == "" then
    return
  end
  local i = 1
  local len = #s
  while i <= len do
    local c = s:sub(i, i)
    if c == "\n" then
      out[#out + 1] = pandoc.SoftBreak()
      i = i + 1
    elseif c == " " or c == "\t" then
      local j = i
      while j <= len and (s:sub(j, j) == " " or s:sub(j, j) == "\t") do
        j = j + 1
      end
      out[#out + 1] = pandoc.Space()
      i = j
    else
      local j = i
      while j <= len do
        local ch = s:sub(j, j)
        if ch == " " or ch == "\t" or ch == "\n" then
          break
        end
        j = j + 1
      end
      out[#out + 1] = pandoc.Str(s:sub(i, j - 1))
      i = j
    end
  end
end

-- 判断位置 idx 处的字符是否被奇数个反斜杠转义
local function is_escaped(s, idx)
  local bs = 0
  local k = idx - 1
  while k >= 1 and s:sub(k, k) == "\\" do
    bs = bs + 1
    k = k - 1
  end
  return (bs % 2) == 1
end

-- 判断是否包含非 ASCII 中日韩字符（UTF-8 首字节 0xE4-0xE9）
local function has_cjk(s)
  for i = 1, #s do
    local b = s:byte(i)
    if b >= 0xE4 and b <= 0xE9 then
      return true
    end
  end
  return false
end

-- 判断内容是否像 LaTeX 公式，防止成对 $ 包裹的正文被误转公式（R1/R2）：
-- 含反斜杠命令或数学运算符视为公式；否则不得含汉字或 2+ 字母的英文单词。
-- 拦截 $HOME and $PATH、${name} and、$ npm install $、装饰性 $$ 包裹的正文等
local function looks_like_math(t)
  if t == "" then
    return false
  end
  if t:find("\\", 1, true) then
    return true
  end
  if t:find("[=+*/^<>]") then
    return true
  end
  if has_cjk(t) then
    return false
  end
  return t:match("%a%a+") == nil
end

-- 从连续纯文本中解析未转换的 $$ ... $$ 和 $ ... $ 公式
local function parse_inline_math_from_text(s)
  local out = {}
  local buf = {}
  local i = 1
  local len = #s

  local function flush_buf()
    if #buf > 0 then
      append_plain_text(out, table.concat(buf))
      buf = {}
    end
  end

  while i <= len do
    local c = s:sub(i, i)
    if c == "$" and not is_escaped(s, i) then
      -- 优先尝试段内出现的 $$ ... $$
      if s:sub(i, i + 1) == "$$" then
        local close_pos = nil
        local j = i + 2
        while j <= len - 1 do
          if s:sub(j, j + 1) == "$$" and not is_escaped(s, j) then
            close_pos = j
            break
          end
          j = j + 1
        end
        if close_pos then
          local inner = trim(s:sub(i + 2, close_pos - 1))
          if inner ~= "" and looks_like_math(inner) then
            flush_buf()
            out[#out + 1] = pandoc.Math("DisplayMath", inner)
            i = close_pos + 2
          else
            -- 内容不像公式（如 span 拆分的 $$正文$$）：整对 $$ 原文保留并跳过，
            -- 避免闭合 $$ 与后续 $$ 错位配对（R2 单段落场景）
            buf[#buf + 1] = s:sub(i, close_pos + 1)
            i = close_pos + 2
          end
        else
          buf[#buf + 1] = "$$"
          i = i + 2
        end
      else
        -- 尝试单美元行内公式 $ ... $（兼容 $l$、$ l $，同时避免误伤金额）
        local matched = false
        local j = i + 1
        while j <= len do
          if s:sub(j, j) == "$" and not is_escaped(s, j) then
            -- 跳过 $$（不作为单 $ 闭合符）
            if s:sub(j, j + 1) == "$$" then
              j = j + 2
            else
              local raw_inner = s:sub(i + 1, j - 1)
              local inner = trim(raw_inner)
              local after_ch = s:sub(j + 1, j + 1)
              local starts_with_space = raw_inner:sub(1, 1):match("%s") ~= nil
              local ends_with_space = raw_inner:sub(-1, -1):match("%s") ~= nil
              local has_edge_space = starts_with_space or ends_with_space
              -- 防误伤规则：
              -- 1. 闭合 $ 后不能紧跟数字（如 $100 和 $200）
              -- 2. 内容非空且不含段落空行
              -- 3. 若含中文且不含反斜杠 LaTeX 命令，则不视为公式
              -- 4. 若首尾带空格（如 $ l $），额外要求不以数字开头（防止 $ 100 ... $ 误判）
              -- 5. 内容需像公式（排除 $HOME and $PATH、$ npm install $ 等英文正文）
              local edge_space_ok = (not has_edge_space) or (not inner:match("^%d"))
              local guards_ok = inner ~= ""
                and not after_ch:match("%d")
                and not raw_inner:find("\n\n", 1, true)
                and (not has_cjk(inner) or inner:find("\\", 1, true))
                and edge_space_ok
              if guards_ok and looks_like_math(inner) then
                flush_buf()
                out[#out + 1] = pandoc.Math("InlineMath", inner)
                i = j + 1
                matched = true
              elseif guards_ok then
                -- 内容不像公式：整对 $...$ 原文保留并跳过闭合符，
                -- 避免闭合 $ 变成新开符与后续 $ 移位配对（R1）
                flush_buf()
                buf[#buf + 1] = s:sub(i, j)
                i = j + 1
                matched = true
              end
              break
            end
          else
            j = j + 1
          end
        end
        if not matched then
          buf[#buf + 1] = "$"
          i = i + 1
        end
      end
    else
      buf[#buf + 1] = c
      i = i + 1
    end
  end

  flush_buf()
  return out
end

-- 判断 Span 是否带有需要保留的 Word 自定义样式
local function has_custom_style(attr)
  return attr.attributes["custom-style"] ~= nil
end

-- 第一遍：恢复被拆分为多个块或整段未解析的 $$ ... $$ 块级公式
local function recover_display_math_blocks(blocks)
  local result = {}
  local i = 1
  local n = #blocks

  while i <= n do
    local txt = block_to_plain_text(blocks[i])
    if txt then
      local trimmed = trim(txt)

      -- 情况 1：单个段落以 $$ 开头且以 $$ 结尾
      local inner = trimmed:match("^%$%$(.+)%$%$$")
      if inner and not inner:find("%$%$", 1, true) and looks_like_math(trim(inner)) then
        result[#result + 1] = pandoc.Para({ pandoc.Math("DisplayMath", trim(inner)) })
        i = i + 1

      -- 情况 2：跨多块的 $$ 块（如 <div>$$</div><div>公式...</div><div>$$</div>）
      elseif trimmed == "$$" then
        local close_idx = nil
        local lines = {}
        for j = i + 1, n do
          local jtxt = block_to_plain_text(blocks[j])
          if not jtxt then
            break
          end
          if trim(jtxt) == "$$" then
            close_idx = j
            break
          end
          lines[#lines + 1] = jtxt
        end

        if close_idx and #lines > 0 then
          local combined = trim(table.concat(lines, "\n"))
          if looks_like_math(combined) and not combined:find("$$", 1, true) then
            result[#result + 1] = pandoc.Para({ pandoc.Math("DisplayMath", combined) })
            i = close_idx + 1
          else
            -- 中间内容不像公式（如装饰性 $$ 包裹的正文）：连同配对的 $$ 整体保留，
            -- 避免旧的闭合 $$ 与后续 $$ 错位配对（R2）
            for k = i, close_idx do
              result[#result + 1] = blocks[k]
            end
            i = close_idx + 1
          end
        else
          result[#result + 1] = blocks[i]
          i = i + 1
        end
      else
        result[#result + 1] = blocks[i]
        i = i + 1
      end
    else
      result[#result + 1] = blocks[i]
      i = i + 1
    end
  end

  return result
end

-- 第二遍：恢复跨 Span 或内侧带空格的行内 $ ... $（及段内 $$ ... $$）公式
local function recover_inline_math(inlines)
  local result = {}
  local run_tokens = {}
  local run_parts = {}
  local run_has_dollar = false

  local function flush_run()
    if #run_tokens == 0 then
      return
    end
    if not run_has_dollar then
      for _, tok in ipairs(run_tokens) do
        result[#result + 1] = tok
      end
    else
      local parsed = parse_inline_math_from_text(table.concat(run_parts))
      for _, tok in ipairs(parsed) do
        result[#result + 1] = tok
      end
    end
    run_tokens = {}
    run_parts = {}
    run_has_dollar = false
  end

  for _, inl in ipairs(inlines) do
    if inl.t == "Str" then
      run_tokens[#run_tokens + 1] = inl
      run_parts[#run_parts + 1] = inl.text
      if inl.text:find("$", 1, true) then
        run_has_dollar = true
      end
    elseif inl.t == "Space" then
      run_tokens[#run_tokens + 1] = inl
      run_parts[#run_parts + 1] = " "
    elseif inl.t == "SoftBreak" then
      run_tokens[#run_tokens + 1] = inl
      run_parts[#run_parts + 1] = "\n"
    elseif inl.t == "Span" and not has_custom_style(inl.attr) then
      local sub = inlines_to_plain_text(inl.content)
      if sub then
        run_tokens[#run_tokens + 1] = inl
        run_parts[#run_parts + 1] = sub
        if sub:find("$", 1, true) then
          run_has_dollar = true
        end
      else
        flush_run()
        result[#result + 1] = inl
      end
    else
      flush_run()
      result[#result + 1] = inl
    end
  end

  flush_run()
  return result
end

return {
  {
    Blocks = recover_display_math_blocks
  },
  {
    Inlines = recover_inline_math
  }
}
