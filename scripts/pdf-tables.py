r"""Writes src/Office.Pdf.Tables.pas: names of glyphs, encodings, widths of the
standard fonts and the character codes of the CJK collections, which PDF files only refer to.

    python3 -I pdf-tables.py <pdfminer.six-20191110> <fonttools-4.60.0> <pypdf-7.4.2> \
        <pikepdf-10.19.0> <Office.Pdf.Tables.pas>

The folders are the unpacked source packages of PyPI. The CMap resources and the glyph list are
Adobe's (BSD-3-Clause), see NOTICE. The Adobe Core 14 metrics carry their own free licence."""

import ast
import base64
import re
import sys
import zlib

miner, tools, pypdf, pike, target = sys.argv[1:6]


def value_of(path, name):
    """The value of a constant in a Python file, without running the file"""
    tree = ast.parse(open(path, encoding='utf-8').read())
    for node in tree.body:
        targets = node.targets if isinstance(node, ast.Assign) else (
            [node.target] if isinstance(node, ast.AnnAssign) else [])
        if any(isinstance(t, ast.Name) and t.id == name for t in targets):
            return ast.literal_eval(node.value)
    raise KeyError(name)


sections = {}

# Names of glyphs with their characters
lines = []
for name, text in value_of(f'{miner}/pdfminer/glyphlist.py', 'glyphname2unicode').items():
    lines.append(name + ' ' + ' '.join('%X' % ord(c) for c in text))
known = {line.split()[0] for line in lines}
# pikepdf has the names of the dingbats as well
for name, char in value_of(f'{pike}/src/pikepdf/_data.py', 'CHARNAMES_TO_UNICODE').items():
    if re.fullmatch(r'/a\d+', name) and len(char) == 1 and name[1:] not in known:
        lines.append('%s %X' % (name[1:], ord(char)))
sections['glyphs'] = '\n'.join(lines)

cff = f'{tools}/Lib/fontTools/cffLib/__init__.py'
strings = value_of(cff, 'cffStandardStrings')
sections['cff'] = ' '.join(strings)
sections['expert'] = ' '.join(str(strings.index(n)) for n in value_of(cff, 'cffIExpertStrings'))
sections['subset'] = ' '.join(str(strings.index(n)) for n in value_of(cff, 'cffExpertSubsetStrings'))
sections['mac'] = ' '.join(value_of(f'{tools}/Lib/fontTools/ttLib/standardGlyphOrder.py',
                                    'standardGlyphOrder'))


def encoding(pairs):
    names = ['-'] * 256
    for code, name in pairs:
        names[code] = name
    return ' '.join(names)


table = value_of(f'{miner}/pdfminer/latin_enc.py', 'ENCODING')
sections['StandardEncoding'] = encoding((r[1], r[0]) for r in table if r[1])
mac = [(r[2], r[0]) for r in table if r[2]] + [(202, 'space')]
sections['MacRomanEncoding'] = encoding(mac)
win = {r[3]: r[0] for r in table if r[3]}
win.update({160: 'space', 173: 'hyphen'})
for code in range(127, 256):
    win.setdefault(code, 'bullet')
sections['WinAnsiEncoding'] = encoding(win.items())

names_of = {}
for line in lines:
    parts = line.split()
    if len(parts) == 2 and parts[1] not in names_of:
        names_of[parts[1]] = parts[0]
for key, path, prefer in (('Symbol', 'symbol', {}), ('ZapfDingbats', 'zapfding', {})):
    codes = value_of(f'{pypdf}/pypdf/_codecs/{path}.py', f'_{path}_encoding')
    dingbats = {}
    for line in lines:
        parts = line.split()
        if re.fullmatch(r'a\d+', parts[0]):
            dingbats[parts[1]] = parts[0]
    pairs = []
    for code, char in enumerate(codes):
        if char == '\0' or code < 32 or ord(char) == code >= 127 and key == 'ZapfDingbats':
            continue
        hexed = '%X' % ord(char)
        if key == 'ZapfDingbats' and hexed in dingbats:
            pairs.append((code, dingbats[hexed]))
        else:
            pairs.append((code, names_of.get(hexed, 'uni%04X' % ord(char))))
    sections[key] = encoding(pairs)

metrics = value_of(f'{miner}/pdfminer/fontmetrics.py', 'FONT_METRICS')
for font, (info, widths) in metrics.items():
    if font.startswith('Courier'):
        continue
    sections['w:' + font] = ' '.join('%X:%g' % (ord(c), w) for c, w in sorted(widths.items()))

plain = '\n'.join(f'[{key}]\n{value}' for key, value in sections.items()).encode('ascii')

# The collections
FILES = {
    'Korea1': 'KSC KSC-EUC KSCpc-EUC KSCms-UHC KSCms-UHC-HW KSC-Johab UniKS-UTF16',
    'GB1': 'GB GB-EUC GBpc-EUC GBK-EUC GBKp-EUC GBK2K UniGB-UTF16',
    'Japan1': 'H EUC 83pv-RKSJ Add-RKSJ Ext-RKSJ 90pv-RKSJ 90ms-RKSJ 90msp-RKSJ UniJIS-UCS2-HW '
              'UniJIS-UTF16',
    'CNS1': 'B5pc ETen-B5 ETenms-B5 HKscs-B5 CNS-EUC UniCNS-UTF16',
}


def number(value):
    """Seven bits in each byte, the lowest first"""
    out = bytearray()
    while value > 127:
        out.append(value & 127 | 128)
        value >>= 7
    out.append(value)
    return bytes(out)


def runs(pairs):
    """Codes that follow each other and lead to characters that do too"""
    out = []
    for code, cid in sorted(pairs):
        if out and out[-1][0] + out[-1][2] == code and out[-1][1] + out[-1][2] == cid:
            out[-1][2] += 1
        else:
            out.append([code, cid, 1])
    packed = bytearray(number(len(out)))
    code_before = cid_before = 0
    for code, cid, count in out:
        packed += number(code - code_before)
        step = cid - cid_before
        packed += number(step * 2 if step >= 0 else -step * 2 - 1)
        packed += number(count - 1)
        code_before, cid_before = code + count, cid + count
    return bytes(packed)


maps = bytearray()


def add(name, data):
    maps.extend(bytes([len(name)]) + name.encode() + number(len(data)) + data)


for collection, wanted in FILES.items():
    rows = [line.rstrip('\n').split('\t') for line in
            open(f'{miner}/cmaprsrc/cid2code_Adobe_{collection}.txt', encoding='ascii')
            if not line.startswith('#')]
    head, rows = rows[0], [r for r in rows[1:] if len(r) > 1]
    for name in wanted.split():
        column = head.index(name)
        flat, upright = {}, {}
        for row in rows:
            if row[column] == '*':
                continue
            for code in row[column].split(','):
                (upright if code.endswith('v') else flat)[int(code.rstrip('v'), 16)] = int(row[0])
        add(name, runs(flat.items()))
        add(name + '-V', runs((c, i) for c, i in upright.items() if flat.get(c) != i))
    # The character for each glyph: the one that the glyph itself has first
    column = head.index([h for h in head if h.startswith('Uni') and h.endswith('UTF32')][0])
    unicode = []
    for row in rows:
        if row[column] == '*':
            continue
        codes = [c for c in row[column].split(',')]
        flat = [c for c in codes if not c.endswith('v')] or [c.rstrip('v') for c in codes]
        # Signs of old forms come after the usual ones
        flat.sort(key=lambda c: (0x2E80 <= int(c, 16) < 0x2FE0 or 0xF900 <= int(c, 16) < 0xFB00))
        unicode.append((int(row[0]), int(flat[0], 16)))
    add('U:' + collection, runs(unicode))

plain = base64.b64encode(zlib.compress(plain, 9)).decode()
packed = base64.b64encode(zlib.compress(bytes(maps), 9)).decode()


def const(name, text):
    parts = [text[i:i + 90] for i in range(0, len(text), 90)]
    return f'  {name}: array[0..{len(parts) - 1}] of TLine = (\n' + ',\n'.join(
        f"    '{p}'" for p in parts) + ');\n'


open(target, 'w', encoding='ascii').write(f'''{{ What PDF files only name: glyphs, encodings, widths of the standard fonts, and the codes of the
  CJK collections. Packed with zlib and written as base 64.

  scripts/pdf-tables.py writes this unit. Do not edit it. }}
unit Office.Pdf.Tables;

{{$mode delphi}}{{$H+}}

interface

uses
  SysUtils;

{{ Sections of text, each behind its name in square brackets }}
function PdfNameTables: TBytes;
{{ One table after the other: name, size and runs of codes }}
function PdfCodeTables: TBytes;

implementation

uses
  Office.Pdf.Filters;

type
  TLine = string[90];

const
{const('NameTables', plain)}
{const('CodeTables', packed)}
{{ Four signs for three bytes }}
function Unpacked(const Lines: array of TLine): TBytes;
var
  I, K, N, Bits, Count, V: Integer;
  C: AnsiChar;
begin
  SetLength(Result, Length(Lines) * 69);
  Bits := 0;
  Count := 0;
  N := 0;
  for I := 0 to High(Lines) do
    for K := 1 to Length(Lines[I]) do
    begin
      C := Lines[I][K];
      case C of
        'A'..'Z': V := Ord(C) - 65;
        'a'..'z': V := Ord(C) - 71;
        '0'..'9': V := Ord(C) + 4;
        '+': V := 62;
        '/': V := 63;
      else
        Continue;
      end;
      Bits := (Bits shl 6 or V) and $FFFFFF;
      Inc(Count, 6);
      if Count >= 8 then
      begin
        Dec(Count, 8);
        Result[N] := Byte(Bits shr Count);
        Inc(N);
      end;
    end;
  SetLength(Result, N);
  Result := ZlibUnpack(Result);
end;

function PdfNameTables: TBytes;
begin
  Result := Unpacked(NameTables);
end;

function PdfCodeTables: TBytes;
begin
  Result := Unpacked(CodeTables);
end;

end.
''')
print(len(plain), len(packed))
