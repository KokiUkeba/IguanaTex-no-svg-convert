"""Replace the code part of an exported VBA UserForm (.frm) while keeping its designer header.

usage: python set_form_code.py <form.frm> <code.vb>
The header is everything up to and including the 'Attribute VB_Exposed' line.
Output is written as cp1252/cp932-compatible ASCII with CRLF line endings.
"""
import sys, re
frm, code = sys.argv[1], sys.argv[2]
raw = open(frm, 'rb').read().decode('cp932')
lines = raw.replace('\r\n', '\n').split('\n')
end = next(i for i, l in enumerate(lines) if l.startswith('Attribute VB_Exposed'))
header = lines[:end + 1]
header = [re.sub(r"(StartUpPosition\s*=\s*1\s*)'.*$", r"\1'CenterOwner", l) for l in header]
body = open(code, encoding='utf-8').read().replace('\r\n', '\n').rstrip('\n').split('\n')
out = '\r\n'.join(header + body) + '\r\n'
out.encode('ascii')  # fail loudly on non-ASCII
open(frm, 'wb').write(out.encode('ascii'))
print('ok', frm, len(body), 'code lines')
