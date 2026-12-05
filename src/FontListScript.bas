Attribute VB_Name = "FontListScript"
Option Explicit

' GENERATED from resources\fontlist.lua by tools\gen_fontlist_module.py - do not edit

Public Function FontListLuaScript() As String
    Dim s As String
    s = s & "-- IguanaTex: list the font families installed on this PC that LuaLaTeX (luaotfload) can use." & vbLf
    s = s & "-- usage: texlua fontlist.lua <output file> [luaotfload-tool command]" & vbLf
    s = s & "-- output (UTF-16LE with BOM): one line per family:" & vbLf
    s = s & "--   <japanese 0/1> TAB <math 0/1> TAB <family name> TAB <display name> TAB <Windows face name>" & vbLf
    s = s & "-- <family name> is the name given to LuaLaTeX; <display name> is the name shown in the list" & vbLf
    s = s & "-- (the Japanese name of the font when it has one, as in Office); <Windows face name> is the" & vbLf
    s = s & "-- GDI family name of the regular face, used to draw the preview of the name in its own font." & vbLf
    s = s & "-- The math fonts that come with TeX Live follow, with a sixth column: the path of the font" & vbLf
    s = s & "-- file, which the add-in loads privately (for PowerPoint only) to draw their previews." & vbLf
    s = s & "local out_path = arg[1]" & vbLf
    s = s & "local lot = arg[2] or ""luaotfload-tool""" & vbLf
    s = s & "if not out_path then io.stderr:write(""usage: texlua fontlist.lua <out> [luaotfload-tool]\n"") os.exit(2) end" & vbLf
    s = s & "" & vbLf
    s = s & "local function u16(s, p) local a, b = s:byte(p, p + 1) return a * 256 + b end" & vbLf
    s = s & "local function u32(s, p) local a, b, c, d = s:byte(p, p + 3) return ((a * 256 + b) * 256 + c) * 256 + d end" & vbLf
    s = s & "" & vbLf
    s = s & "-- UTF-16BE (sfnt name records of platform 3) -> UTF-16LE" & vbLf
    s = s & "local function be_to_le(s)" & vbLf
    s = s & "  local t = {}" & vbLf
    s = s & "  for i = 1, #s - 1, 2 do t[#t + 1] = s:sub(i + 1, i + 1) .. s:sub(i, i) end" & vbLf
    s = s & "  return table.concat(t)" & vbLf
    s = s & "end" & vbLf
    s = s & "" & vbLf
    s = s & "-- ASCII/UTF-8 -> UTF-16LE" & vbLf
    s = s & "local function utf8_to_le(s)" & vbLf
    s = s & "  local t = {}" & vbLf
    s = s & "  for _, c in utf8.codes(s) do" & vbLf
    s = s & "    if c >= 0x10000 then" & vbLf
    s = s & "      c = c - 0x10000" & vbLf
    s = s & "      local hi, lo = 0xD800 + c // 0x400, 0xDC00 + c % 0x400" & vbLf
    s = s & "      t[#t + 1] = string.char(hi % 256, hi // 256, lo % 256, lo // 256)" & vbLf
    s = s & "    else" & vbLf
    s = s & "      t[#t + 1] = string.char(c % 256, c // 256)" & vbLf
    s = s & "    end" & vbLf
    s = s & "  end" & vbLf
    s = s & "  return table.concat(t)" & vbLf
    s = s & "end" & vbLf
    s = s & "" & vbLf
    s = s & "-- Reads the sfnt tables of a font (subfont of a .ttc) and returns a table:" & vbLf
    s = s & "--   ja    : OS/2 code page bit JIS/Japan" & vbLf
    s = s & "--   math  : has a MATH table" & vbLf
    s = s & "--   names : names[nameID][languageID] = UTF-16LE string (platform 3 = Windows only)" & vbLf
    s = s & "local function inspect(path, subfont)" & vbLf
    s = s & "  local res = { ja = false, math = false, names = {} }" & vbLf
    s = s & "  local f = io.open(path, ""rb"")" & vbLf
    s = s & "  if not f then return res end" & vbLf
    s = s & "  local function read(pos, len) f:seek(""set"", pos) return f:read(len) or """" end" & vbLf
    s = s & "  local base = 0" & vbLf
    s = s & "  local tag = read(0, 4)" & vbLf
    s = s & "  if tag == ""ttcf"" then" & vbLf
    s = s & "    local n = u32(read(8, 4), 1)" & vbLf
    s = s & "    local i = (tonumber(subfont) or 1) - 1  -- luaotfload numbers subfonts from 1" & vbLf
    s = s & "    if i < 0 or i >= n then i = 0 end" & vbLf
    s = s & "    base = u32(read(12 + 4 * i, 4), 1)" & vbLf
    s = s & "  end" & vbLf
    s = s & "  local hdr = read(base, 12)" & vbLf
    s = s & "  if #hdr < 12 then f:close() return res end" & vbLf
    s = s & "  local ntables = u16(hdr, 5)" & vbLf
    s = s & "  local dir = read(base + 12, 16 * ntables)" & vbLf
    s = s & "  for t = 0, ntables - 1 do" & vbLf
    s = s & "    local p = 16 * t + 1" & vbLf
    s = s & "    local name = dir:sub(p, p + 3)" & vbLf
    s = s & "    if name == ""MATH"" then res.math = true end" & vbLf
    s = s & "    if name == ""OS/2"" then" & vbLf
    s = s & "      local off = u32(dir, p + 8)" & vbLf
    s = s & "      local os2 = read(off, 86)" & vbLf
    s = s & "      if #os2 >= 86 then" & vbLf
    s = s & "        local version = u16(os2, 1)" & vbLf
    s = s & "        -- ulCodePageRange1 bit 17 = JIS/Japan (Chinese/Korean fonts with kana do not set it)" & vbLf
    s = s & "        local cp1 = version >= 1 and u32(os2, 79) or 0" & vbLf
    s = s & "        if (cp1 // (2 ^ 17)) % 2 == 1 then res.ja = true end" & vbLf
    s = s & "      end" & vbLf
    s = s & "    end" & vbLf
    s = s & "    if name == ""name"" then" & vbLf
    s = s & "      local off, len = u32(dir, p + 8), u32(dir, p + 12)" & vbLf
    s = s & "      local tbl = read(off, len)" & vbLf
    s = s & "      if #tbl >= 6 then" & vbLf
    s = s & "        local count, strings = u16(tbl, 3), u16(tbl, 5)" & vbLf
    s = s & "        for r = 0, count - 1 do" & vbLf
    s = s & "          local q = 7 + 12 * r" & vbLf
    s = s & "          if q + 11 > #tbl then break end" & vbLf
    s = s & "          local platform, lang, id = u16(tbl, q), u16(tbl, q + 4), u16(tbl, q + 6)" & vbLf
    s = s & "          local slen, soff = u16(tbl, q + 8), u16(tbl, q + 10)" & vbLf
    s = s & "          if platform == 3 and (id == 1 or id == 16) then" & vbLf
    s = s & "            local s = tbl:sub(strings + soff + 1, strings + soff + slen)" & vbLf
    s = s & "            if #s == slen and slen > 0 then" & vbLf
    s = s & "              res.names[id] = res.names[id] or {}" & vbLf
    s = s & "              res.names[id][lang] = be_to_le(s)" & vbLf
    s = s & "            end" & vbLf
    s = s & "          end" & vbLf
    s = s & "        end" & vbLf
    s = s & "      end" & vbLf
    s = s & "    end" & vbLf
    s = s & "  end" & vbLf
    s = s & "  f:close()" & vbLf
    s = s & "  return res" & vbLf
    s = s & "end" & vbLf
    s = s & "" & vbLf
    s = s & "local LANG_JA, LANG_EN = 0x0411, 0x0409" & vbLf
    s = s & "local function pick(names, id, lang)" & vbLf
    s = s & "  return names[id] and names[id][lang]" & vbLf
    s = s & "end" & vbLf
    s = s & "local function any_lang(names, id)" & vbLf
    s = s & "  if not names[id] then return nil end" & vbLf
    s = s & "  for _, v in pairs(names[id]) do return v end" & vbLf
    s = s & "end" & vbLf
    s = s & "" & vbLf
    s = s & "local function sanitize(s) return (s:lower():gsub(""[^%w]"", """")) end" & vbLf
    s = s & "" & vbLf
    s = s & "-- Family display name: drop trailing words of the full name until it matches the family key" & vbLf
    s = s & "local function family_display(plain, key)" & vbLf
    s = s & "  local words = {}" & vbLf
    s = s & "  for w in plain:gmatch(""%S+"") do words[#words + 1] = w end" & vbLf
    s = s & "  for n = #words, 1, -1 do" & vbLf
    s = s & "    local cand = table.concat(words, "" "", 1, n)" & vbLf
    s = s & "    if sanitize(cand) == key then return cand end" & vbLf
    s = s & "  end" & vbLf
    s = s & "  return nil" & vbLf
    s = s & "end" & vbLf
    s = s & "" & vbLf
    s = s & "local function is_system_font(path)" & vbLf
    s = s & "  path = path:lower():gsub(""\\"", ""/"")" & vbLf
    s = s & "  local windir = (os.getenv(""WINDIR"") or ""c:/windows""):lower():gsub(""\\"", ""/"")" & vbLf
    s = s & "  if path:sub(1, #windir + 7) == windir .. ""/fonts/"" then return true end" & vbLf
    s = s & "  if path:find(""/appdata/local/microsoft/windows/fonts/"", 1, true) then return true end" & vbLf
    s = s & "  if path:find(""^/library/fonts/"") or path:find(""^/system/library/fonts/"") or path:find(""/library/fonts/"", 1, true) then return true end" & vbLf
    s = s & "  return false" & vbLf
    s = s & "end" & vbLf
    s = s & "" & vbLf
    s = s & "-- How well a face represents its family in the preview: regular upright normal weight first" & vbLf
    s = s & "local function face_score(subfamily, weight)" & vbLf
    s = s & "  local s = 0" & vbLf
    s = s & "  if subfamily == ""regular"" then s = s + 2 end" & vbLf
    s = s & "  if weight == ""normal"" or weight == ""regular"" or weight == ""book"" then s = s + 1 end" & vbLf
    s = s & "  return s" & vbLf
    s = s & "end" & vbLf
    s = s & "" & vbLf
    s = s & "local cmd = '""' .. lot .. '"" --list=familyname --fields=familyname,plainname,fullpath,subfont,subfamily,weight'" & vbLf
    s = s & "local p = io.popen(cmd, ""r"")" & vbLf
    s = s & "if not p then io.stderr:write(""cannot run "" .. cmd .. ""\n"") os.exit(1) end" & vbLf
    s = s & "local families, order = {}, {}" & vbLf
    s = s & "for line in p:lines() do" & vbLf
    s = s & "  local key, plain, path, sub, subfamily, weight = line:match(""^([^\t]*)\t([^\t]*)\t([^\t]*)\t([^\t]*)\t([^\t]*)\t([^\t]*)"")" & vbLf
    s = s & "  if key and key ~= """" and key ~= ""<none>"" and path and is_system_font(path) then" & vbLf
    s = s & "    local fam = families[key]" & vbLf
    s = s & "    if not fam then" & vbLf
    s = s & "      fam = { key = key, score = -1 }" & vbLf
    s = s & "      families[key] = fam" & vbLf
    s = s & "      order[#order + 1] = key" & vbLf
    s = s & "    end" & vbLf
    s = s & "    if not fam.name and plain ~= ""<none>"" then fam.name = family_display(plain, key) end" & vbLf
    s = s & "    local score = face_score(subfamily, weight)" & vbLf
    s = s & "    if score > fam.score then" & vbLf
    s = s & "      fam.score = score" & vbLf
    s = s & "      fam.path, fam.sub = path, (sub ~= ""<none>"" and sub or 1)" & vbLf
    s = s & "    end" & vbLf
    s = s & "  end" & vbLf
    s = s & "end" & vbLf
    s = s & "p:close()" & vbLf
    s = s & "" & vbLf
    s = s & "local lines = {}" & vbLf
    s = s & "for _, key in ipairs(order) do" & vbLf
    s = s & "  local fam = families[key]" & vbLf
    s = s & "  if fam.name then" & vbLf
    s = s & "    local info = inspect(fam.path, fam.sub)" & vbLf
    s = s & "    local n = info.names" & vbLf
    s = s & "    local name_le = utf8_to_le(fam.name)" & vbLf
    s = s & "    -- shown name: Japanese family name if the font has one, else the LuaLaTeX family name" & vbLf
    s = s & "    local display = pick(n, 16, LANG_JA) or pick(n, 1, LANG_JA) or name_le" & vbLf
    s = s & "    -- GDI face name of the chosen face (Windows accepts the English or the localized name)" & vbLf
    s = s & "    local face = pick(n, 1, LANG_EN) or any_lang(n, 1) or name_le" & vbLf
    s = s & "    -- sort by code point (UTF-16BE), ignoring the case of ASCII letters" & vbLf
    s = s & "    local sortkey = display:gsub(""(.)(.)"", function(lo, hi)" & vbLf
    s = s & "      if hi == ""\0"" then lo = lo:lower() end" & vbLf
    s = s & "      return hi .. lo" & vbLf
    s = s & "    end)" & vbLf
    s = s & "    lines[#lines + 1] = { sortkey, utf8_to_le((info.ja and ""1"" or ""0"") .. ""\t"" .. (info.math and ""1"" or ""0"") .. ""\t"")" & vbLf
    s = s & "      .. name_le .. utf8_to_le(""\t"") .. display .. utf8_to_le(""\t"") .. face }" & vbLf
    s = s & "  end" & vbLf
    s = s & "end" & vbLf
    s = s & "table.sort(lines, function(a, b) return a[1] < b[1] end)" & vbLf
    s = s & "" & vbLf
    s = s & "-- TeX Live math fonts (the names must match FONT_LIST_TEX_MATH in FontManager.bas)" & vbLf
    s = s & "local tex_math = {" & vbLf
    s = s & "  { ""Latin Modern Math"", ""latinmodern-math.otf"" }," & vbLf
    s = s & "  { ""New Computer Modern Math"", ""NewCMMath-Book.otf"" }," & vbLf
    s = s & "  { ""TeX Gyre Termes Math"", ""texgyretermes-math.otf"" }," & vbLf
    s = s & "  { ""TeX Gyre Pagella Math"", ""texgyrepagella-math.otf"" }," & vbLf
    s = s & "  { ""Libertinus Math"", ""LibertinusMath-Regular.otf"" }," & vbLf
    s = s & "  { ""STIX Two Math"", ""STIXTwoMath-Regular.otf"" }," & vbLf
    s = s & "  { ""XITS Math"", ""XITSMath-Regular.otf"" }," & vbLf
    s = s & "  { ""Fira Math"", ""FiraMath-Regular.otf"" }," & vbLf
    s = s & "}" & vbLf
    s = s & "local ntex = 0" & vbLf
    s = s & "if kpse then" & vbLf
    s = s & "  pcall(kpse.set_program_name, ""luatex"")" & vbLf
    s = s & "  for _, m in ipairs(tex_math) do" & vbLf
    s = s & "    local ok, path = pcall(kpse.find_file, m[2], ""opentype fonts"")" & vbLf
    s = s & "    if ok and path then" & vbLf
    s = s & "      local info = inspect(path, 1)" & vbLf
    s = s & "      local name_le = utf8_to_le(m[1])" & vbLf
    s = s & "      local face = pick(info.names, 1, LANG_EN) or any_lang(info.names, 1) or name_le" & vbLf
    s = s & "      lines[#lines + 1] = { """", utf8_to_le(""0\t1\t"") .. name_le .. utf8_to_le(""\t"") .. name_le" & vbLf
    s = s & "        .. utf8_to_le(""\t"") .. face .. utf8_to_le(""\t"" .. path:gsub(""/"", ""\\"")) }" & vbLf
    s = s & "      ntex = ntex + 1" & vbLf
    s = s & "    end" & vbLf
    s = s & "  end" & vbLf
    s = s & "end" & vbLf
    s = s & "" & vbLf
    s = s & "local o = assert(io.open(out_path, ""wb""))" & vbLf
    s = s & "o:write(""\255\254"")" & vbLf
    s = s & "for _, l in ipairs(lines) do o:write(l[2], utf8_to_le(""\r\n"")) end" & vbLf
    s = s & "o:close()" & vbLf
    s = s & "print((#lines - ntex) .. "" families, "" .. ntex .. "" TeX Live math fonts"")" & vbLf
    FontListLuaScript = s
End Function
