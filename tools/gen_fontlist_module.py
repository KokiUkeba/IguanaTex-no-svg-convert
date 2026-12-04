# Generates src/FontListScript.bas from resources/fontlist.lua (the add-in writes the
# script to %APPDATA%\IguanaTex\fontlist.lua and runs it with texlua).
#   python tools/gen_fontlist_module.py
import os
root = os.path.dirname(os.path.dirname(os.path.abspath(__file__)))
lua = open(os.path.join(root, 'resources', 'fontlist.lua'), encoding='ascii').read().replace('\r\n', '\n')
out = ['Attribute VB_Name = "FontListScript"', 'Option Explicit', '',
       r"' GENERATED from resources\fontlist.lua by tools\gen_fontlist_module.py - do not edit", '',
       'Public Function FontListLuaScript() As String', '    Dim s As String']
for line in lua.rstrip('\n').split('\n'):
    out.append('    s = s & "' + line.replace('"', '""') + '" & vbLf')
out += ['    FontListLuaScript = s', 'End Function', '']
open(os.path.join(root, 'src', 'FontListScript.bas'), 'wb').write('\r\n'.join(out).encode('ascii'))
print('ok', len(lua.split('\n')), 'lines')
