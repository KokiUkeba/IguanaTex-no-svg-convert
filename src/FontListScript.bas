Attribute VB_Name = "FontListScript"
Option Explicit

' GENERATED from resources\fontlist.lua by tools\gen_fontlist_module.py - do not edit

Public Function FontListLuaScript() As String
    Dim s As String
    s = s & "-- IguanaTex: list the font families installed on this PC that LuaLaTeX (luaotfload) can use." & vbLf
    s = s & "-- usage: texlua fontlist.lua <output file> [luaotfload-tool command]" & vbLf
    s = s & "-- output (UTF-8): one line per family: <japanese 0/1> TAB <math 0/1> TAB <family name>" & vbLf
    s = s & "local out_path = arg[1]" & vbLf
    s = s & "local lot = arg[2] or ""luaotfload-tool""" & vbLf
    s = s & "if not out_path then io.stderr:write(""usage: texlua fontlist.lua <out> [luaotfload-tool]\n"") os.exit(2) end" & vbLf
    s = s & "" & vbLf
    s = s & "local function u16(s, p) local a, b = s:byte(p, p + 1) return a * 256 + b end" & vbLf
    s = s & "local function u32(s, p) local a, b, c, d = s:byte(p, p + 3) return ((a * 256 + b) * 256 + c) * 256 + d end" & vbLf
    s = s & "" & vbLf
    s = s & "-- Reads the sfnt table directory of a font (subfont of a .ttc) and returns" & vbLf
    s = s & "-- has_japanese (OS/2 code page / unicode range bits), has_math (MATH table)" & vbLf
    s = s & "local function inspect(path, subfont)" & vbLf
    s = s & "  local f = io.open(path, ""rb"")" & vbLf
    s = s & "  if not f then return false, false end" & vbLf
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
    s = s & "  if #hdr < 12 then f:close() return false, false end" & vbLf
    s = s & "  local ntables = u16(hdr, 5)" & vbLf
    s = s & "  local dir = read(base + 12, 16 * ntables)" & vbLf
    s = s & "  local ja, math = false, false" & vbLf
    s = s & "  for t = 0, ntables - 1 do" & vbLf
    s = s & "    local p = 16 * t + 1" & vbLf
    s = s & "    local name = dir:sub(p, p + 3)" & vbLf
    s = s & "    if name == ""MATH"" then math = true end" & vbLf
    s = s & "    if name == ""OS/2"" then" & vbLf
    s = s & "      local off = u32(dir, p + 8)" & vbLf
    s = s & "      local os2 = read(off, 86)" & vbLf
    s = s & "      if #os2 >= 86 then" & vbLf
    s = s & "        local version = u16(os2, 1)" & vbLf
    s = s & "        -- ulCodePageRange1 bit 17 = JIS/Japan (Chinese/Korean fonts with kana do not set it)" & vbLf
    s = s & "        local cp1 = version >= 1 and u32(os2, 79) or 0" & vbLf
    s = s & "        if (cp1 // (2 ^ 17)) % 2 == 1 then ja = true end" & vbLf
    s = s & "      end" & vbLf
    s = s & "    end" & vbLf
    s = s & "  end" & vbLf
    s = s & "  f:close()" & vbLf
    s = s & "  return ja, math" & vbLf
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
    s = s & "local cmd = '""' .. lot .. '"" --list=familyname --fields=familyname,plainname,fullpath,subfont'" & vbLf
    s = s & "local p = io.popen(cmd, ""r"")" & vbLf
    s = s & "if not p then io.stderr:write(""cannot run "" .. cmd .. ""\n"") os.exit(1) end" & vbLf
    s = s & "local families, order = {}, {}" & vbLf
    s = s & "for line in p:lines() do" & vbLf
    s = s & "  local key, plain, path, sub = line:match(""^([^\t]*)\t([^\t]*)\t([^\t]*)\t([^\t]*)"")" & vbLf
    s = s & "  if key and key ~= """" and key ~= ""<none>"" and path and is_system_font(path) then" & vbLf
    s = s & "    local fam = families[key]" & vbLf
    s = s & "    if not fam then" & vbLf
    s = s & "      fam = { key = key }" & vbLf
    s = s & "      families[key] = fam" & vbLf
    s = s & "      order[#order + 1] = key" & vbLf
    s = s & "    end" & vbLf
    s = s & "    if not fam.name and plain ~= ""<none>"" then fam.name = family_display(plain, key) end" & vbLf
    s = s & "    if not fam.inspected then" & vbLf
    s = s & "      fam.inspected = true" & vbLf
    s = s & "      fam.ja, fam.math = inspect(path, sub ~= ""<none>"" and sub or 1)" & vbLf
    s = s & "    end" & vbLf
    s = s & "  end" & vbLf
    s = s & "end" & vbLf
    s = s & "p:close()" & vbLf
    s = s & "" & vbLf
    s = s & "local lines = {}" & vbLf
    s = s & "for _, key in ipairs(order) do" & vbLf
    s = s & "  local fam = families[key]" & vbLf
    s = s & "  if fam.name then" & vbLf
    s = s & "    lines[#lines + 1] = { fam.name, (fam.ja and ""1"" or ""0"") .. ""\t"" .. (fam.math and ""1"" or ""0"") .. ""\t"" .. fam.name }" & vbLf
    s = s & "  end" & vbLf
    s = s & "end" & vbLf
    s = s & "table.sort(lines, function(a, b) return a[1]:lower() < b[1]:lower() end)" & vbLf
    s = s & "local o = assert(io.open(out_path, ""wb""))" & vbLf
    s = s & "for _, l in ipairs(lines) do o:write(l[2], ""\r\n"") end" & vbLf
    s = s & "o:close()" & vbLf
    s = s & "print(#lines .. "" families"")" & vbLf
    FontListLuaScript = s
End Function
