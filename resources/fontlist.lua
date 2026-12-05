-- IguanaTex: list the font families installed on this PC that LuaLaTeX (luaotfload) can use.
-- usage: texlua fontlist.lua <output file> [luaotfload-tool command]
-- output (UTF-16LE with BOM): one line per family:
--   <japanese 0/1> TAB <math 0/1> TAB <family name> TAB <display name> TAB <Windows face name>
-- <family name> is the name given to LuaLaTeX; <display name> is the name shown in the list
-- (the Japanese name of the font when it has one, as in Office); <Windows face name> is the
-- GDI family name of the regular face, used to draw the preview of the name in its own font.
-- The math fonts that come with TeX Live follow, with a sixth column: the path of the font
-- file, which the add-in loads privately (for PowerPoint only) to draw their previews.
local out_path = arg[1]
local lot = arg[2] or "luaotfload-tool"
if not out_path then io.stderr:write("usage: texlua fontlist.lua <out> [luaotfload-tool]\n") os.exit(2) end

local function u16(s, p) local a, b = s:byte(p, p + 1) return a * 256 + b end
local function u32(s, p) local a, b, c, d = s:byte(p, p + 3) return ((a * 256 + b) * 256 + c) * 256 + d end

-- UTF-16BE (sfnt name records of platform 3) -> UTF-16LE
local function be_to_le(s)
  local t = {}
  for i = 1, #s - 1, 2 do t[#t + 1] = s:sub(i + 1, i + 1) .. s:sub(i, i) end
  return table.concat(t)
end

-- ASCII/UTF-8 -> UTF-16LE
local function utf8_to_le(s)
  local t = {}
  for _, c in utf8.codes(s) do
    if c >= 0x10000 then
      c = c - 0x10000
      local hi, lo = 0xD800 + c // 0x400, 0xDC00 + c % 0x400
      t[#t + 1] = string.char(hi % 256, hi // 256, lo % 256, lo // 256)
    else
      t[#t + 1] = string.char(c % 256, c // 256)
    end
  end
  return table.concat(t)
end

-- Reads the sfnt tables of a font (subfont of a .ttc) and returns a table:
--   ja    : OS/2 code page bit JIS/Japan
--   math  : has a MATH table
--   names : names[nameID][languageID] = UTF-16LE string (platform 3 = Windows only)
local function inspect(path, subfont)
  local res = { ja = false, math = false, names = {} }
  local f = io.open(path, "rb")
  if not f then return res end
  local function read(pos, len) f:seek("set", pos) return f:read(len) or "" end
  local base = 0
  local tag = read(0, 4)
  if tag == "ttcf" then
    local n = u32(read(8, 4), 1)
    local i = (tonumber(subfont) or 1) - 1  -- luaotfload numbers subfonts from 1
    if i < 0 or i >= n then i = 0 end
    base = u32(read(12 + 4 * i, 4), 1)
  end
  local hdr = read(base, 12)
  if #hdr < 12 then f:close() return res end
  local ntables = u16(hdr, 5)
  local dir = read(base + 12, 16 * ntables)
  for t = 0, ntables - 1 do
    local p = 16 * t + 1
    local name = dir:sub(p, p + 3)
    if name == "MATH" then res.math = true end
    if name == "OS/2" then
      local off = u32(dir, p + 8)
      local os2 = read(off, 86)
      if #os2 >= 86 then
        local version = u16(os2, 1)
        -- ulCodePageRange1 bit 17 = JIS/Japan (Chinese/Korean fonts with kana do not set it)
        local cp1 = version >= 1 and u32(os2, 79) or 0
        if (cp1 // (2 ^ 17)) % 2 == 1 then res.ja = true end
      end
    end
    if name == "name" then
      local off, len = u32(dir, p + 8), u32(dir, p + 12)
      local tbl = read(off, len)
      if #tbl >= 6 then
        local count, strings = u16(tbl, 3), u16(tbl, 5)
        for r = 0, count - 1 do
          local q = 7 + 12 * r
          if q + 11 > #tbl then break end
          local platform, lang, id = u16(tbl, q), u16(tbl, q + 4), u16(tbl, q + 6)
          local slen, soff = u16(tbl, q + 8), u16(tbl, q + 10)
          if platform == 3 and (id == 1 or id == 16) then
            local s = tbl:sub(strings + soff + 1, strings + soff + slen)
            if #s == slen and slen > 0 then
              res.names[id] = res.names[id] or {}
              res.names[id][lang] = be_to_le(s)
            end
          end
        end
      end
    end
  end
  f:close()
  return res
end

local LANG_JA, LANG_EN = 0x0411, 0x0409
local function pick(names, id, lang)
  return names[id] and names[id][lang]
end
local function any_lang(names, id)
  if not names[id] then return nil end
  for _, v in pairs(names[id]) do return v end
end

local function sanitize(s) return (s:lower():gsub("[^%w]", "")) end

-- Family display name: drop trailing words of the full name until it matches the family key
local function family_display(plain, key)
  local words = {}
  for w in plain:gmatch("%S+") do words[#words + 1] = w end
  for n = #words, 1, -1 do
    local cand = table.concat(words, " ", 1, n)
    if sanitize(cand) == key then return cand end
  end
  return nil
end

local function is_system_font(path)
  path = path:lower():gsub("\\", "/")
  local windir = (os.getenv("WINDIR") or "c:/windows"):lower():gsub("\\", "/")
  if path:sub(1, #windir + 7) == windir .. "/fonts/" then return true end
  if path:find("/appdata/local/microsoft/windows/fonts/", 1, true) then return true end
  if path:find("^/library/fonts/") or path:find("^/system/library/fonts/") or path:find("/library/fonts/", 1, true) then return true end
  return false
end

-- How well a face represents its family in the preview: regular upright normal weight first
local function face_score(subfamily, weight)
  local s = 0
  if subfamily == "regular" then s = s + 2 end
  if weight == "normal" or weight == "regular" or weight == "book" then s = s + 1 end
  return s
end

local cmd = '"' .. lot .. '" --list=familyname --fields=familyname,plainname,fullpath,subfont,subfamily,weight'
local p = io.popen(cmd, "r")
if not p then io.stderr:write("cannot run " .. cmd .. "\n") os.exit(1) end
local families, order = {}, {}
for line in p:lines() do
  local key, plain, path, sub, subfamily, weight = line:match("^([^\t]*)\t([^\t]*)\t([^\t]*)\t([^\t]*)\t([^\t]*)\t([^\t]*)")
  if key and key ~= "" and key ~= "<none>" and path and is_system_font(path) then
    local fam = families[key]
    if not fam then
      fam = { key = key, score = -1 }
      families[key] = fam
      order[#order + 1] = key
    end
    if not fam.name and plain ~= "<none>" then fam.name = family_display(plain, key) end
    local score = face_score(subfamily, weight)
    if score > fam.score then
      fam.score = score
      fam.path, fam.sub = path, (sub ~= "<none>" and sub or 1)
    end
  end
end
p:close()

local lines = {}
for _, key in ipairs(order) do
  local fam = families[key]
  if fam.name then
    local info = inspect(fam.path, fam.sub)
    local n = info.names
    local name_le = utf8_to_le(fam.name)
    -- shown name: Japanese family name if the font has one, else the LuaLaTeX family name
    local display = pick(n, 16, LANG_JA) or pick(n, 1, LANG_JA) or name_le
    -- GDI face name of the chosen face (Windows accepts the English or the localized name)
    local face = pick(n, 1, LANG_EN) or any_lang(n, 1) or name_le
    -- sort by code point (UTF-16BE), ignoring the case of ASCII letters
    local sortkey = display:gsub("(.)(.)", function(lo, hi)
      if hi == "\0" then lo = lo:lower() end
      return hi .. lo
    end)
    lines[#lines + 1] = { sortkey, utf8_to_le((info.ja and "1" or "0") .. "\t" .. (info.math and "1" or "0") .. "\t")
      .. name_le .. utf8_to_le("\t") .. display .. utf8_to_le("\t") .. face }
  end
end
table.sort(lines, function(a, b) return a[1] < b[1] end)

-- TeX Live math fonts (the names must match FONT_LIST_TEX_MATH in FontManager.bas)
local tex_math = {
  { "Latin Modern Math", "latinmodern-math.otf" },
  { "New Computer Modern Math", "NewCMMath-Book.otf" },
  { "TeX Gyre Termes Math", "texgyretermes-math.otf" },
  { "TeX Gyre Pagella Math", "texgyrepagella-math.otf" },
  { "Libertinus Math", "LibertinusMath-Regular.otf" },
  { "STIX Two Math", "STIXTwoMath-Regular.otf" },
  { "XITS Math", "XITSMath-Regular.otf" },
  { "Fira Math", "FiraMath-Regular.otf" },
}
local ntex = 0
if kpse then
  pcall(kpse.set_program_name, "luatex")
  for _, m in ipairs(tex_math) do
    local ok, path = pcall(kpse.find_file, m[2], "opentype fonts")
    if ok and path then
      local info = inspect(path, 1)
      local name_le = utf8_to_le(m[1])
      local face = pick(info.names, 1, LANG_EN) or any_lang(info.names, 1) or name_le
      lines[#lines + 1] = { "", utf8_to_le("0\t1\t") .. name_le .. utf8_to_le("\t") .. name_le
        .. utf8_to_le("\t") .. face .. utf8_to_le("\t" .. path:gsub("/", "\\")) }
      ntex = ntex + 1
    end
  end
end

local o = assert(io.open(out_path, "wb"))
o:write("\255\254")
for _, l in ipairs(lines) do o:write(l[2], utf8_to_le("\r\n")) end
o:close()
print((#lines - ntex) .. " families, " .. ntex .. " TeX Live math fonts")
