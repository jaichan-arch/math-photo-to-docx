#!/usr/bin/env python3
"""math2docx.py: spec.txt -> .docx with native Word equations (OMML).

Usage:  python3 math2docx.py spec.txt out.docx [--no-check]

Standard library only. Builds the .docx, then checks it (structure, equation
count, text order vs the spec, and a pandoc round-trip if pandoc is installed).
Exits non-zero if the build or the check fails.
"""
import os
import re
import shutil
import subprocess
import sys
import zipfile
import xml.etree.ElementTree as ET
from xml.sax.saxutils import escape

W = 'http://schemas.openxmlformats.org/wordprocessingml/2006/main'
M = 'http://schemas.openxmlformats.org/officeDocument/2006/math'
NS = (f'xmlns:w="{W}" xmlns:m="{M}" '
      'xmlns:r="http://schemas.openxmlformats.org/officeDocument/2006/relationships"')

MFONT = '<w:rPr><w:rFonts w:ascii="Cambria Math" w:hAnsi="Cambria Math"/></w:rPr>'

# '(a) ', 'a) ' and 'a. ' all print as 'a. '. A second, roman-numeral label may follow.
LABEL = re.compile(r'^(\(?(?:[a-z]|[ivx]{1,4}|\d{1,3})[.)]\s+'
                   r'(?:\(?(?:i{1,3}|iv|vi{0,3}|ix)[.)]\s+)?)(.*)$')
ROW = re.compile(r'^\|\s*((?:[^|`]|`[^`]*`)+?)\s*\|\s*(.+)$')


class SpecError(Exception):
    pass


# ---------- OMML building ----------

def mrun(t):
    return ('<m:r><m:rPr><m:sty m:val="p"/></m:rPr>' + MFONT +
            '<m:t xml:space="preserve">' + escape(t) + '</m:t></m:r>')


def split_top(s, sep):
    """Split s on sep, ignoring separators inside nested [ ]."""
    parts, depth, cur = [], 0, ''
    for ch in s:
        if ch == '[':
            depth += 1
        elif ch == ']':
            depth -= 1
        if ch == sep and depth == 0:
            parts.append(cur)
            cur = ''
        else:
            cur += ch
    parts.append(cur)
    return parts


def plain_to_omml(s, ln):
    out, buf, i = [], '', 0
    while i < len(s):
        if s[i] == '^':
            if not buf:
                raise SpecError(f"line {ln}: '^' has nothing in front of it")
            base, buf = buf[-1], buf[:-1]
            if buf:
                out.append(mrun(buf))
                buf = ''
            i += 1
            if i >= len(s):
                raise SpecError(f"line {ln}: '^' has no exponent after it")
            if s[i] == '{':
                j = s.find('}', i)
                if j < 0:
                    raise SpecError(f"line {ln}: '{{' after '^' is never closed")
                exp = s[i + 1:j]
                i = j + 1
            else:
                exp = s[i]
                i += 1
            out.append('<m:sSup><m:e>' + mrun(base) + '</m:e><m:sup>' +
                       mrun(exp) + '</m:sup></m:sSup>')
        else:
            buf += s[i]
            i += 1
    if buf:
        out.append(mrun(buf))
    return ''.join(out)


def to_omml(s, ln):
    out, i = [], 0
    while i < len(s):
        if s[i] == '[':
            depth, j = 0, i
            while j < len(s):
                if s[j] == '[':
                    depth += 1
                elif s[j] == ']':
                    depth -= 1
                    if depth == 0:
                        break
                j += 1
            else:
                raise SpecError(f"line {ln}: '[' is never closed")
            parts = split_top(s[i + 1:j], '|')
            if len(parts) != 2:
                raise SpecError(f"line {ln}: a fraction needs exactly one '|' inside [ ]")
            num, den = parts
            out.append('<m:f><m:fPr><m:ctrlPr>' + MFONT + '</m:ctrlPr></m:fPr><m:num>' +
                       to_omml(num, ln) + '</m:num><m:den>' + to_omml(den, ln) +
                       '</m:den></m:f>')
            i = j + 1
        elif s[i] == ']':
            raise SpecError(f"line {ln}: ']' has no matching '['")
        else:
            j = i
            while j < len(s) and s[j] not in '[]':
                j += 1
            out.append(plain_to_omml(s[i:j], ln))
            i = j
    return ''.join(out)


# ---------- paragraphs ----------

def run(text):
    return '<w:r><w:t xml:space="preserve">' + escape(text) + '</w:t></w:r>'


def par(inner, style='', centre=False):
    ppr = f'<w:pStyle w:val="{style}"/>' if style else ''
    ppr += '<w:jc w:val="center"/>' if centre else ''
    return '<w:p>' + (f'<w:pPr>{ppr}</w:pPr>' if ppr else '') + inner + '</w:p>'


def omath(expr, ln, info):
    expr = expr.strip()
    info['exprs'].append(expr)
    return '<m:oMath>' + to_omml(expr, ln) + '</m:oMath>'


def left_equation(expr, ln, info):
    return ('<m:oMathPara><m:oMathParaPr><m:jc m:val="left"/></m:oMathParaPr>' +
            omath(expr, ln, info) + '</m:oMathPara>')


def content(text, ln, info):
    """Words with `maths` in backticks. ' // expr' at the end puts expr on a new line."""
    text, brk, tail = text.partition(' // ')
    parts = text.split('`')
    if len(parts) % 2 == 0:
        raise SpecError(f"line {ln}: a backtick is never closed")
    out = ''
    for i, part in enumerate(parts):
        if i % 2:
            out += omath(part, ln, info)
        elif part:
            if re.search(r'\[[^\[\]]*\|[^\[\]]*\]', part):
                raise SpecError(f"line {ln}: put backticks around the fraction in '{part.strip()}'")
            for frac in re.findall(r'\d+/\d+', part):
                info['notes'].append(f"line {ln}: {frac} is plain text; if it is a fraction, "
                                     f"write `[{frac.replace('/', '|')}]`")
            out += run(part)
    if brk:
        out += '<w:r><w:br/></w:r>' + left_equation(tail.strip().strip('`'), ln, info)
    return out


def all_maths(s):
    """True if a labelled line is only maths: it has a maths symbol and no words."""
    words = re.search(r'[A-Za-z]{3,}', re.sub(r'sin|cos|tan|log', '', s))
    return bool(re.search(r'[=+\-×÷^\[]', s)) and not words and '`' not in s


def build(lines):
    """Return (document_xml, info). info records what the check should expect."""
    body, section = [], ''
    info = {'exprs': [], 'headings': [], 'keys': [], 'notes': []}
    for ln, raw in enumerate(lines, 1):
        line = raw.strip()
        if not line or line.startswith('%'):   # % = comment, never printed
            continue
        if re.fullmatch(r'\([^()]*\bmarks?\)', line):
            raise SpecError(f"line {ln}: put '{line}' on the question heading, not its own line")
        row = ROW.match(line)
        label = LABEL.match(line)
        if line.startswith('#'):
            level = min(len(line) - len(line.lstrip('#')), 3)
            h = line.lstrip('#').strip()
            # marks: '(1 + 1 = 2 marks)' becomes '(1+1 = 2 marks)'
            h = re.sub(r'\([^()]*\bmarks?\)', lambda m: re.sub(r'\s*\+\s*', '+', m.group()), h)
            section = h if level == 2 else section
            info['headings'].append(f'Heading{level}')
            info['keys'].append(h if level < 3 else f'{section} / {h}')
            body.append(par(content(h, ln, info), f'Heading{level}'))
        elif line.startswith('='):
            body.append(par(left_equation(line[1:], ln, info)))
        elif line.startswith('? '):           # ? = something to check, shown in brackets
            body.append(par(content('[Check: ' + line[2:].strip() + ']', ln, info)))
        elif line.startswith('> '):
            body.append(par(content(line[2:].strip(), ln, info), centre=True))
        elif row:                             # table row: name, line break, values
            body.append(par(content(row.group(1) + ': ', ln, info) + '<w:r><w:br/></w:r>' +
                            content(' ' + row.group(2).rstrip('.') + '.', ln, info)))
        elif label:
            names = ''.join(n + '. ' for n in re.findall(r'\w+', label.group(1)))
            rest = label.group(2)
            body.append(par(run(names) + omath(rest, ln, info) if all_maths(rest)
                            else content(names + rest, ln, info)))
        else:
            body.append(par(content(line, ln, info)))
    xml = ('<?xml version="1.0" encoding="UTF-8" standalone="yes"?>'
           '<w:document ' + NS + '><w:body>' + ''.join(body) +
           '<w:sectPr><w:pgSz w:w="11906" w:h="16838"/>'
           '<w:pgMar w:top="1440" w:right="1440" w:bottom="1440" w:left="1440" '
           'w:header="708" w:footer="708" w:gutter="0"/>'
           '</w:sectPr></w:body></w:document>')
    return xml, info


CONTENT_TYPES = ('<?xml version="1.0" encoding="UTF-8" standalone="yes"?>'
    '<Types xmlns="http://schemas.openxmlformats.org/package/2006/content-types">'
    '<Default Extension="rels" ContentType="application/vnd.openxmlformats-package.relationships+xml"/>'
    '<Default Extension="xml" ContentType="application/xml"/>'
    '<Override PartName="/word/document.xml" ContentType="application/vnd.openxmlformats-officedocument.wordprocessingml.document.main+xml"/>'
    '<Override PartName="/word/styles.xml" ContentType="application/vnd.openxmlformats-officedocument.wordprocessingml.styles+xml"/>'
    '</Types>')
DOC_RELS = ('<?xml version="1.0" encoding="UTF-8" standalone="yes"?>'
    '<Relationships xmlns="http://schemas.openxmlformats.org/package/2006/relationships">'
    '<Relationship Id="rId1" Type="http://schemas.openxmlformats.org/officeDocument/2006/relationships/styles" Target="styles.xml"/>'
    '</Relationships>')


def heading_style(n, before, colour, size):
    return (f'<w:style w:type="paragraph" w:styleId="Heading{n}"><w:name w:val="heading {n}"/>'
            '<w:basedOn w:val="Normal"/><w:next w:val="Normal"/><w:uiPriority w:val="9"/><w:qFormat/>'
            f'<w:pPr><w:keepNext/><w:keepLines/><w:spacing w:before="{before}" w:after="0"/>'
            f'<w:outlineLvl w:val="{n - 1}"/></w:pPr>'
            '<w:rPr><w:rFonts w:ascii="Aptos Display" w:hAnsi="Aptos Display"/>'
            f'<w:color w:val="{colour}"/><w:sz w:val="{size}"/><w:szCs w:val="{size}"/></w:rPr></w:style>')


# Same styles as the transcriber's reference copy: Word's standard headings, Aptos 12 pt body.
STYLES = ('<?xml version="1.0" encoding="UTF-8" standalone="yes"?>'
    f'<w:styles xmlns:w="{W}"><w:docDefaults><w:rPrDefault><w:rPr>'
    '<w:rFonts w:ascii="Aptos" w:hAnsi="Aptos"/><w:sz w:val="24"/><w:szCs w:val="24"/>'
    '<w:lang w:val="en-AU"/></w:rPr></w:rPrDefault><w:pPrDefault><w:pPr>'
    '<w:spacing w:after="160" w:line="278" w:lineRule="auto"/></w:pPr></w:pPrDefault></w:docDefaults>'
    '<w:style w:type="paragraph" w:default="1" w:styleId="Normal"><w:name w:val="Normal"/><w:qFormat/></w:style>' +
    heading_style(1, 240, '0F4761', 32) + heading_style(2, 40, '0F4761', 26) +
    heading_style(3, 40, '0A2F40', 24) + '</w:styles>')
RELS = ('<?xml version="1.0" encoding="UTF-8" standalone="yes"?>'
    '<Relationships xmlns="http://schemas.openxmlformats.org/package/2006/relationships">'
    '<Relationship Id="rId1" Type="http://schemas.openxmlformats.org/officeDocument/2006/relationships/officeDocument" Target="word/document.xml"/>'
    '</Relationships>')


# ---------- checks ----------

def strip_structure(expr):
    """Spec expression with layout symbols removed, to compare with the text in the file."""
    return re.sub(r'[\[\]|^{}]', '', expr)


def check_docx(path, info):
    problems = []
    with zipfile.ZipFile(path) as z:
        root = ET.fromstring(z.read('word/document.xml'))
    maths = root.findall(f'.//{{{M}}}oMath')
    if len(maths) != len(info['exprs']):
        problems.append(f"equation count is {len(maths)}, spec has {len(info['exprs'])}")
    for el in root.iter(f'{{{M}}}f'):
        if el.find(f'{{{M}}}num') is None or el.find(f'{{{M}}}den') is None:
            problems.append('a fraction is missing its numerator or denominator')
    for el in root.iter(f'{{{M}}}sSup'):
        if el.find(f'{{{M}}}e') is None or el.find(f'{{{M}}}sup') is None:
            problems.append('a superscript is missing its base or exponent')
    for got_el, expr in zip(maths, info['exprs']):
        got = strip_structure(''.join(t.text or '' for t in got_el.iter(f'{{{M}}}t')))
        want = strip_structure(expr)
        if got != want:
            problems.append(f"text order differs: file '{got}' vs spec '{want}'")
    styles = [s.get(f'{{{W}}}val') for s in root.iter(f'{{{W}}}pStyle')]
    if styles != info['headings']:
        problems.append('heading levels in the file differ from the spec')
    for h in sorted({k for k in info['keys'] if info['keys'].count(k) > 1}):
        problems.append(f"heading '{h}' appears more than once (duplicate page?)")
    if shutil.which('pandoc'):
        res = subprocess.run(['pandoc', '-f', 'docx', '-t', 'latex', os.path.abspath(path)],
                             capture_output=True, text=True)
        if res.returncode != 0:
            problems.append('pandoc could not open the file: ' + res.stderr.strip()[:200])
        else:
            info['pandoc_frac'] = res.stdout.count('\\frac')
            fracs = len(list(root.iter(f'{{{M}}}f')))
            if info['pandoc_frac'] != fracs:
                problems.append(f"pandoc read {info['pandoc_frac']} fractions, file has {fracs}")
    return problems


def main():
    args = [a for a in sys.argv[1:] if not a.startswith('--')]
    if len(args) != 2:
        sys.exit('usage: math2docx.py spec.txt out.docx [--no-check]')
    spec, out = args
    with open(spec, encoding='utf8') as f:
        try:
            xml, info = build(f.readlines())
        except SpecError as e:
            sys.exit('spec error, ' + str(e))
    with zipfile.ZipFile(out, 'w', zipfile.ZIP_DEFLATED) as z:
        z.writestr('[Content_Types].xml', CONTENT_TYPES)
        z.writestr('_rels/.rels', RELS)
        z.writestr('word/document.xml', xml)
        z.writestr('word/_rels/document.xml.rels', DOC_RELS)
        z.writestr('word/styles.xml', STYLES)
    print('wrote', out)
    for note in info['notes']:
        print('note, ' + note)
    if '--no-check' in sys.argv:
        return
    problems = check_docx(out, info)
    print(f"equations: {len(info['exprs'])}, headings: {len(info['headings'])}")
    if 'pandoc_frac' in info:
        print(f"pandoc round-trip: ok ({info['pandoc_frac']} fractions read back)")
    else:
        print('pandoc round-trip: skipped (pandoc not installed or failed)')
    if problems:
        print('CHECK FAILED:')
        for p in problems:
            print('  - ' + p)
        sys.exit(1)
    print('check: passed')


if __name__ == '__main__':
    main()
