-- IguanaTex: list the font families installed on this PC that LuaLaTeX (luaotfload) can use.
-- usage: texlua fontlist.lua <output file> [luaotfload-tool command]
-- output (UTF-8): one line per family: <japanese 0/1> TAB <math 0/1> TAB <family name>
local out_path = arg[1]
local lot = arg[2] or "luaotfload-tool"
if not out_path then io.stderr:write("usage: texlua fontlist.lua <out> [luaotfload-tool]\n") os.exit(2) end

local function u16(s, p) local a, b = s:byte(p, p + 1) return a * 256 + b end
local function u32(s, p) local a, b, c, d = s:byte(p, p + 3) return ((a * 256 + b) * 256 + c) * 256 + d end

-- Reads the sfnt table directory of a font (subfont of a .ttc) and returns
-- has_japanese (OS/2 code page / unicode range bits), has_math (MATH table)
local function inspect(path, subfont)
  local f = io.open(path, "rb")
  if not f then return false, false end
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
  if #hdr < 12 then f:close() return false, false end
  local ntables = u16(hdr, 5)
  local dir = read(base + 12, 16 * ntables)
  local ja, math = false, false
  for t = 0, ntables - 1 do
    local p = 16 * t + 1
    local name = dir:sub(p, p + 3)
    if name == "MATH" then math = true end
    if name == "OS/2" then
      local off = u32(dir, p + 8)
      local os2 = read(off, 86)
      if #os2 >= 86 then
        local version = u16(os2, 1)
        -- ulCodePageRange1 bit 17 = JIS/Japan (Chinese/Korean fonts with kana do not set it)
        local cp1 = version >= 1 and u32(os2, 79) or 0
        if (cp1 // (2 ^ 17)) % 2 == 1 then ja = true end
      end
    end
  end
  f:close()
  return ja, math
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

local cmd = '"' .. lot .. '" --list=familyname --fields=familyname,plainname,fullpath,subfont'
local p = io.popen(cmd, "r")
if not p then io.stderr:write("cannot run " .. cmd .. "\n") os.exit(1) end
local families, order = {}, {}
for line in p:lines() do
  local key, plain, path, sub = line:match("^([^\t]*)\t([^\t]*)\t([^\t]*)\t([^\t]*)")
  if key and key ~= "" and key ~= "<none>" and path and is_system_font(path) then
    local fam = families[key]
    if not fam then
      fam = { key = key }
      families[key] = fam
      order[#order + 1] = key
    end
    if not fam.name and plain ~= "<none>" then fam.name = family_display(plain, key) end
    if not fam.inspected then
      fam.inspected = true
      fam.ja, fam.math = inspect(path, sub ~= "<none>" and sub or 1)
    end
  end
end
p:close()

local lines = {}
for _, key in ipairs(order) do
  local fam = families[key]
  if fam.name then
    lines[#lines + 1] = { fam.name, (fam.ja and "1" or "0") .. "\t" .. (fam.math and "1" or "0") .. "\t" .. fam.name }
  end
end
table.sort(lines, function(a, b) return a[1]:lower() < b[1]:lower() end)
local o = assert(io.open(out_path, "wb"))
for _, l in ipairs(lines) do o:write(l[2], "\r\n") end
o:close()
print(#lines .. " families")
