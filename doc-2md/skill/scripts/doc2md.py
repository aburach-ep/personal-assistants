#!/usr/bin/env python3
# -*- coding: utf-8 -*-
"""doc2md - convert .doc / .docx to lean Markdown using scripts only (no LLM). Python 3.8+, stdlib only.

    python -X utf8 -I doc2md.py <file|dir|glob>... [-o OUTDIR] [--images mark|none|extract]
           [--keep-typography] [--no-heuristic-headings] [--comments]
           [--doc-engine auto|word|antiword] [--outline] [--force] [--json]

.docx is parsed directly from OOXML. Legacy .doc (and RTF/MHTML saved as .doc) goes through Word COM
(doc2docx.ps1) and then the same converter; antiword (text only) is the degraded fallback.
Prints one summary line per file (OK / cached / DEGRADED / FAIL). Exit code 1 if any file failed.
"""
import argparse
import glob
import hashlib
import io
import json
import os
import re
import shutil
import subprocess
import sys
import tempfile
import zipfile
import xml.etree.ElementTree as ET
from collections import Counter
from itertools import groupby

VERSION = "1"  # bump when output format changes (invalidates the cache)
DEFAULT_OUT_WIN = r"c:\workspace\personal-assistants\doc-2md\target-docs"

W = 'http://schemas.openxmlformats.org/wordprocessingml/2006/main'
R = 'http://schemas.openxmlformats.org/officeDocument/2006/relationships'
MC = 'http://schemas.openxmlformats.org/markup-compatibility/2006'
M = 'http://schemas.openxmlformats.org/officeDocument/2006/math'
A = 'http://schemas.openxmlformats.org/drawingml/2006/main'
WP = 'http://schemas.openxmlformats.org/drawingml/2006/wordprocessingDrawing'
WPS = 'http://schemas.microsoft.com/office/word/2010/wordprocessingShape'
V = 'urn:schemas-microsoft-com:vml'
PKG = 'http://schemas.openxmlformats.org/package/2006/relationships'


def w(t):
    return '{%s}%s' % (W, t)


def ln(el):
    t = el.tag
    return t.rsplit('}', 1)[-1] if isinstance(t, str) else ''


class Fail(Exception):
    pass


# ---------------------------------------------------------------- small helpers
def tri(el, name):
    """Toggle property: None if absent, else True/False."""
    if el is None:
        return None
    c = el.find(w(name))
    if c is None:
        return None
    return c.get(w('val'), '1') not in ('0', 'false', 'off')


def wval(el, name):
    if el is None:
        return None
    c = el.find(w(name))
    return None if c is None else c.get(w('val'))


def _xml(z, name):
    try:
        return ET.fromstring(z.read(name))
    except KeyError:
        return None


def est_tokens(s):
    a = len(s.encode('ascii', 'ignore'))
    return a / 4.0 + (len(s) - a) / 2.0


def fmt_tok(n):
    return '%.1fk' % (n / 1000.0) if n >= 1000 else str(int(round(n)))


def sanitize_name(s, limit=80):
    s = re.sub(r'[\\/:*?"<>|#%&]', '', s)
    s = re.sub(r'\s+', '_', s).strip('_ .')
    return (s[:limit].rstrip('_ .')) or 'document'


_WS = re.compile('[\u00a0\u1680\u2000-\u200a\u202f\u205f\u3000]')
_ZW = re.compile('[\u200b-\u200d\u2060\ufeff\u00ad]')
_TYPO = str.maketrans({
    '\u201c': '"', '\u201d': '"', '\u201e': '"', '\u201f': '"',
    '\u2018': "'", '\u2019': "'", '\u201a': "'", '\u201b': "'",
    '\u2013': '-', '\u2011': '-', '\u2212': '-', '\u2014': ' - ', '\u2026': '...'})

MONO_FONTS = {'consolas', 'courier new', 'courier', 'lucida console', 'source code pro', 'menlo', 'monaco',
              'fira code', 'fira mono', 'cascadia code', 'cascadia mono', 'dejavu sans mono', 'liberation mono',
              'andale mono', 'ubuntu mono', 'roboto mono', 'jetbrains mono', 'lucida sans typewriter', 'monospace'}
MONO_STYLES = {'html code', 'code', 'source code', 'sourcecode', 'verbatim char', 'html preformatted',
               'preformatted text', 'macro text', 'source code char', 'code char'}
DROP_FIELDS = {'TOC', 'PAGEREF', 'PAGE', 'NUMPAGES', 'SECTIONPAGES', 'XE', 'TC', 'INDEX', 'TOA', 'NOTEREF'}
BULLET_CHARS = '\u2022\u00b7\u25aa\u25a0\u25e6\u25cf\u25cb\u2023\u2043\u2219'


# ---------------------------------------------------------------- styles / numbering
class Styles:
    def __init__(self, root):
        self.by_id = {}
        self.default_sz = None
        self._cache = {}
        if root is None:
            return
        sz = root.find('%s/%s/%s/%s' % (w('docDefaults'), w('rPrDefault'), w('rPr'), w('sz')))
        if sz is not None and (sz.get(w('val')) or '').isdigit():
            self.default_sz = int(sz.get(w('val')))
        for s in root.findall(w('style')):
            sid = s.get(w('styleId'))
            ppr, rpr = s.find(w('pPr')), s.find(w('rPr'))
            npr = ppr.find(w('numPr')) if ppr is not None else None
            ol = wval(ppr, 'outlineLvl')
            fonts = rpr.find(w('rFonts')) if rpr is not None else None
            font = (fonts.get(w('ascii')) or fonts.get(w('hAnsi')) or '').lower() if fonts is not None else ''
            szv = wval(rpr, 'sz')
            self.by_id[sid] = dict(
                name=(wval(s, 'name') or '').lower(), based=wval(s, 'basedOn'),
                outline=int(ol) if ol and ol.isdigit() else None,
                num=wval(npr, 'numId'), ilvl=wval(npr, 'ilvl'),
                sz=int(szv) if szv and szv.isdigit() else None,
                b=tri(rpr, 'b'), i=tri(rpr, 'i'), mono=font in MONO_FONTS)

    def chain(self, sid):
        seen = set()
        while sid and sid in self.by_id and sid not in seen:
            seen.add(sid)
            yield sid, self.by_id[sid]
            sid = self.by_id[sid]['based']

    def get(self, sid, key):
        for _, d in self.chain(sid):
            if d[key] is not None:
                return d[key]
        return None

    def name(self, sid):
        return self.by_id.get(sid, {}).get('name', '')

    def info(self, sid):
        if sid in self._cache:
            return self._cache[sid]
        level = None
        found = False
        for s, d in self.chain(sid):
            m = re.match(r'heading (\d)$', d['name'])
            if m:
                level, found = int(m.group(1)), True
                break
            if d['name'] == 'title':
                level, found = 1, True
                break
        if not found:
            ol = self.get(sid, 'outline')
            if ol is not None:
                level = ol + 1 if ol < 9 else None
            elif sid and sid not in self.by_id:
                m = re.match(r'(?i)(?:heading|заголовок)\s*(\d)$', sid)
                level = int(m.group(1)) if m else None
        nm = self.name(sid)
        num_sid = next((s for s, d in self.chain(sid) if d['num'] is not None), None)
        d = dict(level=level,
                 toc=nm.startswith('toc ') or nm in ('toc heading', 'table of figures', 'table of authorities'),
                 num=self.get(sid, 'num'), ilvl=self.by_id[num_sid]['ilvl'] if num_sid else None,
                 num_style=num_sid, sz=self.get(sid, 'sz'), mono=nm in MONO_STYLES or bool(self.get(sid, 'mono')))
        self._cache[sid] = d
        return d


class Numbering:
    def __init__(self, root):
        self.abs, self.num = {}, {}
        if root is None:
            return
        for a in root.findall(w('abstractNum')):
            aid = a.get(w('abstractNumId'))
            lv, ps = {}, {}
            for l in a.findall(w('lvl')):
                il = l.get(w('ilvl'))
                if not (il or '').isdigit():
                    continue
                st = wval(l, 'start')
                lv[int(il)] = (wval(l, 'numFmt') or 'decimal', wval(l, 'lvlText') or '',
                               int(st) if st and st.lstrip('-').isdigit() else 1)
                p = wval(l, 'pStyle')
                if p:
                    ps[p] = int(il)
            self.abs[aid] = (lv, ps)
        for n in root.findall(w('num')):
            self.num[n.get(w('numId'))] = wval(n, 'abstractNumId')

    def level(self, numId, ilvl):
        a = self.abs.get(self.num.get(numId))
        return a[0].get(ilvl) if a else None

    def style_ilvl(self, numId, sid):
        a = self.abs.get(self.num.get(numId))
        return a[1].get(sid) if a else None


def _roman(n):
    out = ''
    for v, s in ((1000, 'M'), (900, 'CM'), (500, 'D'), (400, 'CD'), (100, 'C'), (90, 'XC'), (50, 'L'),
                 (40, 'XL'), (10, 'X'), (9, 'IX'), (5, 'V'), (4, 'IV'), (1, 'I')):
        while n >= v:
            out, n = out + s, n - v
    return out


def num_text(n, fmt):
    if fmt in ('upperLetter', 'lowerLetter') and 1 <= n <= 26:
        c = chr(64 + n)
        return c if fmt == 'upperLetter' else c.lower()
    if fmt in ('upperRoman', 'lowerRoman') and n >= 1:
        r = _roman(n)
        return r if fmt == 'upperRoman' else r.lower()
    return str(n)


# ---------------------------------------------------------------- intermediate objects
class Para:
    def __init__(self):
        self.segs = []
        self.level = None      # real heading level
        self.num = None        # (numId, ilvl)
        self.skip = False
        self.code = False
        self.mono_text = False
        self.bold_all = False
        self.size = None
        self.extras = []
        self.extra = False
        self.heur = False

    def text(self):
        return ''.join(s[0] for s in self.segs if s[4] != 2)

    def empty(self):
        return not self.segs or all(s[4] != 2 and not s[0].strip() for s in self.segs)


class Table:
    def __init__(self):
        self.rows = []
        self.merged = False
        self.nested = False


class Block:
    def __init__(self, kind, text, warn=None, level=0):
        self.kind, self.text, self.warn, self.level = kind, text, warn, level


class Field:
    def __init__(self):
        self.instr, self.phase, self.segs, self.toc = '', 'instr', [], False


# ---------------------------------------------------------------- markdown escaping / inline rendering
def esc(t):
    out = []
    n = len(t)
    k = -1
    skip = 0
    for ch in t:
        k += 1
        if skip:
            skip -= 1
            out.append(ch)
            continue
        prev = t[k - 1] if k else ' '
        nxt = t[k + 1] if k + 1 < n else ' '
        if ch == '_' and prev != '_' and nxt == '_' and t[k:k + 3] == '___':
            out.append('\\_')   # fill-line ____: escape only the first char of the run
            skip = len(t[k:]) - len(t[k:].lstrip('_')) - 1
        elif ch == '*':
            out.append(ch if prev.isspace() and nxt.isspace() else '\\*')
        elif ch == '_':
            out.append(ch if (prev.isalnum() and nxt.isalnum()) or (prev.isspace() and nxt.isspace()) else '\\_')
        elif ch == '`':
            out.append('\\`')
        elif ch == '\\':
            out.append('\\\\' if nxt in '\\`*_{}[]()#+-.!|<>~' and nxt != ' ' else ch)
        elif ch == '<' and (nxt.isalpha() or nxt in '/!?'):
            out.append('\\<')
        else:
            out.append(ch)
    return ''.join(out).replace('](', '\\](')


def _fmt_of(s):
    return (s[1], s[2], s[3], s[4], s[5])


def prep_segs(segs):
    """Whitespace-only segments inherit the format of equal neighbours, then equal neighbours merge."""
    segs = [list(s) for s in segs]
    for k in range(1, len(segs) - 1):
        s = segs[k]
        if s[4] != 2 and s[0].strip() == '' and segs[k - 1][4] != 2 and \
                _fmt_of(segs[k - 1]) == _fmt_of(segs[k + 1]) and '\n' not in s[0]:
            s[1:6] = segs[k - 1][1:6]
    merged = []
    for s in segs:
        if merged and s[4] != 2 and merged[-1][4] != 2 and _fmt_of(merged[-1]) == _fmt_of(s):
            merged[-1][0] += s[0]
        else:
            merged.append(s)
    return merged


def wrap_seg(text, b, i, st, mono):
    if not text:
        return ''
    if mono == 2:
        return text
    lead = text[:len(text) - len(text.lstrip())]
    trail = text[len(text.rstrip()):]
    core = text.strip()
    if not core:
        return text
    if mono:
        tick = '``' if '`' in core else '`'
        core = tick + (' ' + core + ' ' if '`' in core else core) + tick
    else:
        core = esc(core)
        if b and i:
            core = '***' + core + '***'
        elif b:
            core = '**' + core + '**'
        elif i:
            core = '*' + core + '*'
    if st:
        core = '~~' + core + '~~'
    return lead + core + trail


def render_segs(segs, plain=False, ignore_mono=False):
    segs = prep_segs(segs)
    pieces = []
    for link, grp in groupby(segs, key=lambda s: s[5]):
        grp = list(grp)
        parts = []
        for s in grp:
            b, i, st, mono = (0, 0, 0, s[4]) if plain else (s[1], s[2], s[3], s[4])
            if mono == 1 and ignore_mono:
                mono = 0
            sub = s[0].split('\n')
            parts.append('\x01'.join(wrap_seg(x, b, i, st, mono) for x in sub))
        inner = ''.join(parts)
        if link and inner.strip():
            lead = inner[:len(inner) - len(inner.lstrip())]
            trail = inner[len(inner.rstrip()):]
            core = inner.strip()
            bare = re.sub(r'[*`\\]', '', core)
            url = link.replace(' ', '%20').replace(')', '%29').replace('(', '%28')
            if bare == link or bare == re.sub(r'^(mailto:|https?://)', '', link):
                core = ('<%s>' % (link[7:] if link.startswith('mailto:') else link)) if re.match(r'^[a-z]+:', link) else core
            else:
                core = '[%s](%s)' % (core, url)
            inner = lead + core + trail
        pieces.append(inner)
    s = ''.join(pieces)
    s = re.sub(r'[ \t]+', ' ', s)
    s = re.sub(r' ?\x01 ?', '\x01', s)
    s = s.strip(' \x01')
    s = re.sub(r'\x01{2,}', '\x01', s)
    return s


# ---------------------------------------------------------------- equations (OMML -> linear text)
def omml(el):
    def sub(e, name):
        c = e.find('{%s}%s' % (M, name))
        return omml(c) if c is not None else ''

    def grp(x):
        return x if re.fullmatch(r'[\w.]+', x) else '(%s)' % x

    def chr_of(e, pr, name, default):
        c = e.find('{%s}%s/{%s}%s' % (M, pr, M, name))
        return c.get('{%s}val' % M, default) if c is not None else default

    t = ln(el)
    if t == 't':
        return el.text or ''
    if t == 'f':
        return '%s/%s' % (grp(sub(el, 'num')), grp(sub(el, 'den')))
    if t in ('sSup', 'sSub', 'sSubSup'):
        out = sub(el, 'e')
        if t != 'sSup':
            out += '_' + grp(sub(el, 'sub'))
        if t != 'sSub':
            out += '^' + grp(sub(el, 'sup'))
        return out
    if t == 'rad':
        return 'sqrt(%s)' % sub(el, 'e')
    if t == 'd':
        beg, end = chr_of(el, 'dPr', 'begChr', '('), chr_of(el, 'dPr', 'endChr', ')')
        sep = chr_of(el, 'dPr', 'sepChr', '|')
        return beg + sep.join(omml(c) for c in el if ln(c) == 'e') + end
    if t == 'nary':
        return '%s%s%s(%s)' % (chr_of(el, 'naryPr', 'chr', '\u222b'),
                               ('_' + grp(sub(el, 'sub'))) if sub(el, 'sub') else '',
                               ('^' + grp(sub(el, 'sup'))) if sub(el, 'sup') else '', sub(el, 'e'))
    if t.endswith('Pr'):
        return ''
    return ''.join(omml(c) for c in el)


# ---------------------------------------------------------------- the .docx converter
class Docx:
    def __init__(self, z, opts, stem):
        self.z, self.o, self.stem = z, opts, stem
        self.styles = Styles(_xml(z, 'word/styles.xml'))
        self.numbering = Numbering(_xml(z, 'word/numbering.xml'))
        self.rels = {}
        rr = _xml(z, 'word/_rels/document.xml.rels')
        if rr is not None:
            for r in rr:
                self.rels[r.get('Id')] = (r.get('Target') or '', r.get('TargetMode') == 'External')
        self.notes = {}
        for key, part, tag in (('f', 'word/footnotes.xml', 'footnote'), ('e', 'word/endnotes.xml', 'endnote'),
                               ('c', 'word/comments.xml', 'comment')):
            root = _xml(z, part)
            self.notes[key] = {}
            if root is not None:
                for n in root.findall(w(tag)):
                    if n.get(w('type')) in ('separator', 'continuationSeparator', 'continuationNotice'):
                        continue
                    self.notes[key][n.get(w('id'))] = n
        self.note_order = []      # (label, rendered text)
        self.note_ids = {}
        self.stats = Counter()
        self.fields = []
        self.cnt = {}
        self._psz = Counter()
        self._pstyle_sz = None
        self._hints = []
        self.assets_made = False

    # ---- text helpers
    def tx(self, t):
        t = _ZW.sub('', _WS.sub(' ', t))
        return t.translate(_TYPO) if self.o.ascii else t

    def emit_seg(self, out, seg):
        if self.fields:
            f = self.fields[-1]
            if f.phase == 'result':
                f.segs.append(seg)
            return
        out.append(seg)

    def emit(self, out, text, fmt, link, sz=None):
        text = self.tx(text)
        if not text:
            return
        if sz and text.strip():
            self._psz[sz] += len(text)
        self.emit_seg(out, (text, fmt[0], fmt[1], fmt[2], fmt[3], link))

    # ---- fields
    def fld_finish(self, f, out):
        instr = f.instr.strip()
        kind = instr.split(None, 1)[0].upper() if instr else ''
        if kind in DROP_FIELDS or f.toc:
            return
        segs = f.segs
        if kind == 'HYPERLINK':
            m = re.match(r'HYPERLINK\s+(\\l\s+)?"([^"]*)"', instr, re.I)
            if m and not m.group(1) and re.match(r'(https?|mailto|ftp):', m.group(2), re.I):
                segs = [s[:5] + (m.group(2),) for s in segs]
        for s in segs:
            self.emit_seg(out, s)

    def fld_flush_para(self, out):
        while self.fields and not self.fields[-1].toc:
            self.fld_finish(self.fields.pop(), out)

    # ---- images / graphics
    def image(self, rid, alt, out):
        self.stats['img'] += 1
        mode = self.o.images
        if mode == 'none':
            return
        n = self.stats['img']
        tgt = self.rels.get(rid, ('', False))[0]
        link = ''
        if mode == 'extract' and tgt and not self.rels[rid][1]:
            path = tgt.lstrip('/') if tgt.startswith('/') else 'word/' + tgt
            try:
                data = self.z.read(os.path.normpath(path).replace('\\', '/'))
                d = os.path.join(self.o.outdir, self.stem + '_assets')
                os.makedirs(d, exist_ok=True)
                fn = 'image-%d%s' % (n, os.path.splitext(tgt)[1].lower())
                with open(os.path.join(d, fn), 'wb') as fh:
                    fh.write(data)
                link = '%s_assets/%s' % (self.stem, fn)
            except (KeyError, OSError):
                link = ''
        label = 'image-%d' % n
        if alt and len(alt) <= 120 and not re.search(r'automatically generated|^(picture|рисунок|image)\s*\d*$', alt, re.I):
            label += ': ' + re.sub(r'[\[\]\n]+', ' ', alt).strip()
        out.append(('![%s](%s)' % (label, link), 0, 0, 0, 2, None))

    def fragment_lines(self, el):
        """PDF-to-Word style drawings: dozens of tiny absolutely positioned text boxes. Rebuild lines by Y/X."""
        shapes = []
        for sp in el.iter('{%s}wsp' % WPS):
            tb = sp.find('{%s}txbx/%s' % (WPS, w('txbxContent')))
            off = next(sp.iter('{%s}off' % A), None)
            if tb is None or off is None:
                continue
            try:
                shapes.append((int(off.get('y')), int(off.get('x')), tb))
            except (TypeError, ValueError):
                continue
        if len(shapes) < 8:
            return None
        if sum(len(''.join(t.text or '' for t in tb.iter(w('t')))) for _, _, tb in shapes) / float(len(shapes)) > 20:
            return None
        shapes.sort(key=lambda s: (s[0], s[1]))
        lines, cur, cur_y = [], [], None
        for y, x, tb in shapes:
            if cur and y - cur_y > 60000:
                lines.append(cur)
                cur = []
            if not cur:
                cur_y = y
            cur.append(tb)
        lines.append(cur)
        res = []
        for tbs in lines:
            pa = Para()
            pa.extra = True
            for tb in tbs:
                for p in tb.findall(w('p')):
                    sub = self.para(p, extra=True)
                    pa.segs.extend(sub.segs)
                    pa.size = pa.size or sub.size
            txt = [s for s in pa.segs if s[4] != 2 and s[0].strip()]
            pa.bold_all = bool(txt) and all(s[1] for s in txt)
            pa.mono_text = bool(txt) and all(s[4] == 1 for s in txt)
            if not pa.empty():
                res.append(pa)
        self.stats['txbx'] += len(shapes)
        return res

    def graphic(self, el, out, extras):
        frag = self.fragment_lines(el)
        if frag is not None:
            extras.extend(frag)
        for tb in ([] if frag is not None else self.find_txbx(el)):
            self.stats['txbx'] += 1
            sub = []
            self.blocks(tb, sub)
            for x in sub:
                if isinstance(x, Para):
                    x.extra, x.level = True, None
                    extras.append(x)
                    extras.extend(x.extras)
                    x.extras = []
                else:
                    extras.append(x)
        rid, alt = None, ''
        blip = next(el.iter('{%s}blip' % A), None)
        if blip is not None:
            rid = blip.get('{%s}embed' % R) or blip.get('{%s}link' % R)
            dp = next(el.iter('{%s}docPr' % WP), None)
            alt = (dp.get('descr') or dp.get('title') or '').strip() if dp is not None else ''
        else:
            im = next(el.iter('{%s}imagedata' % V), None)
            if im is not None:
                rid = im.get('{%s}id' % R)
                alt = (im.get('{urn:schemas-microsoft-com:office:office}title') or '').strip()
        if rid:
            self.image(rid, alt, out)
        elif blip is None and next(el.iter('{http://schemas.openxmlformats.org/drawingml/2006/chart}chart'), None) is not None:
            self.stats['chart'] += 1

    def find_txbx(self, el):
        res = []
        for c in el:
            if ln(c) == 'txbxContent':
                res.append(c)
            elif ln(c) == 'AlternateContent':
                for cc in self.ac_children(c):
                    res.extend(self.find_txbx(cc) if ln(cc) != 'txbxContent' else [cc])
            else:
                res.extend(self.find_txbx(c))
        return res

    @staticmethod
    def ac_children(el):
        ch = el.find('{%s}Choice' % MC)
        if ch is None:
            ch = el.find('{%s}Fallback' % MC)
        return list(ch) if ch is not None else []

    # ---- notes
    def note_ref(self, key, nid, out, fmt):
        node = self.notes[key].get(nid)
        if node is None or (key == 'c' and not self.o.comments):
            if key == 'c':
                self.stats['comments_dropped'] += 1
            return
        k = (key, nid)
        if k not in self.note_ids:
            label = '%s%d' % ('c' if key == 'c' else '', len([1 for x in self.note_ids if (x[0] == 'c') == (key == 'c')]) + 1)
            self.note_ids[k] = label
            sub, ex = [], []
            saved = (self._psz, self.fields)
            self.fields = []
            parts = []
            for p in node.iter(w('p')):
                pa = self.para(p, extra=True)
                t = render_segs(pa.segs).replace('\x01', ' ')
                if t:
                    parts.append(t)
            self._psz, self.fields = saved
            text = ' '.join(parts)
            if key == 'c':
                text = '(%s) %s' % (node.get(w('author')) or '?', text)
            self.note_order.append((label, text))
        self.emit_seg(out, ('[^%s]' % self.note_ids[k], 0, 0, 0, 2, None))

    # ---- runs and inline content
    def run(self, r, link, out, extras):
        rpr = r.find(w('rPr'))
        rst = wval(rpr, 'rStyle')
        b, i, st = tri(rpr, 'b'), tri(rpr, 'i'), tri(rpr, 'strike')
        if b is None and rst:
            b = self.styles.get(rst, 'b')
        if i is None and rst:
            i = self.styles.get(rst, 'i')
        nm = self.styles.name(rst) if rst else ''
        if nm in ('strong', 'intense emphasis') and b is None:
            b = True
        if nm in ('emphasis', 'intense emphasis', 'subtle emphasis') and i is None:
            i = True
        fonts = rpr.find(w('rFonts')) if rpr is not None else None
        font = ((fonts.get(w('ascii')) or fonts.get(w('hAnsi')) or '') if fonts is not None else '').lower()
        mono = 1 if (font in MONO_FONTS or nm in MONO_STYLES or (not font and rst and self.styles.get(rst, 'mono'))) else 0
        szv = wval(rpr, 'sz')
        sz = int(szv) if szv and szv.isdigit() else (self.styles.get(rst, 'sz') if rst else None) \
            or self._pstyle_sz or self.styles.default_sz
        hidden = bool(tri(rpr, 'vanish'))
        fmt = (1 if b else 0, 1 if i else 0, 1 if st else 0, mono)

        def child(c):
            t = ln(c)
            if t == 't':
                if not hidden:
                    self.emit(out, c.text or '', fmt, link, sz)
                    if (c.text or '').strip():
                        m = re.match(r'heading (\d) char$', nm)
                        self._hints.append(int(m.group(1)) if m else 0)
            elif t == 'tab':
                if not hidden:
                    self.emit(out, '\t', fmt, link)
            elif t in ('br', 'cr'):
                if c.get(w('type')) not in ('page', 'column') and not hidden:
                    self.emit_seg(out, ('\n', 0, 0, 0, 0, link))
            elif t == 'noBreakHyphen':
                self.emit(out, '-', fmt, link)
            elif t == 'instrText':
                if self.fields:
                    f = self.fields[-1]
                    f.instr += c.text or ''
                    if not f.toc and re.match(r'\s*(TOC|INDEX|TOA)\b', f.instr, re.I):
                        f.toc = True
            elif t == 'fldChar':
                ft = c.get(w('fldCharType'))
                if ft == 'begin':
                    self.fields.append(Field())
                elif ft == 'separate' and self.fields:
                    self.fields[-1].phase = 'result'
                elif ft == 'end' and self.fields:
                    self.fld_finish(self.fields.pop(), out)
            elif t in ('drawing', 'pict', 'object'):
                if not hidden:
                    self.graphic(c, out, extras)
            elif t == 'AlternateContent':
                for cc in self.ac_children(c):
                    child(cc)
            elif t == 'footnoteReference':
                self.note_ref('f', c.get(w('id')), out, fmt)
            elif t == 'endnoteReference':
                self.note_ref('e', c.get(w('id')), out, fmt)
            elif t == 'commentReference':
                self.note_ref('c', c.get(w('id')), out, fmt)

        for c in r:
            child(c)

    def inl(self, el, link, out, extras):
        for c in el:
            t = ln(c)
            if t == 'r':
                self.run(c, link, out, extras)
            elif t == 'hyperlink':
                rid = c.get('{%s}id' % R)
                lk = link
                if rid:
                    tgt, ext = self.rels.get(rid, ('', False))
                    lk = tgt if ext and re.match(r'(https?|mailto|ftp):', tgt, re.I) else link
                self.inl(c, lk, out, extras)
            elif t in ('ins', 'smartTag', 'customXml', 'moveTo', 'bdo', 'dir', 'sdtContent'):
                self.inl(c, link, out, extras)
            elif t == 'sdt':
                sc = c.find(w('sdtContent'))
                if sc is not None:
                    self.inl(sc, link, out, extras)
            elif t == 'fldSimple':
                f = Field()
                f.instr, f.phase = c.get(w('instr')) or '', 'result'
                f.toc = bool(re.match(r'\s*(TOC|INDEX|TOA)\b', f.instr, re.I))
                self.fields.append(f)
                self.inl(c, link, out, extras)
                if self.fields and self.fields[-1] is f:
                    self.fields.pop()
                    self.fld_finish(f, out)
            elif t == 'AlternateContent':
                tmp = ET.Element('x')
                tmp.extend(self.ac_children(c))
                self.inl(tmp, link, out, extras)
            elif t in ('oMath', 'oMathPara'):
                txt = re.sub(r'\s+', ' ', omml(c)).strip()
                if txt:
                    self.stats['math'] += 1
                    self.emit_seg(out, ('$%s$' % self.tx(txt), 0, 0, 0, 2, None))

    # ---- paragraphs / tables / body
    def para(self, p, extra=False):
        pa = Para()
        pa.extra = extra
        ppr = p.find(w('pPr'))
        sid = wval(ppr, 'pStyle')
        info = self.styles.info(sid)
        d_out = wval(ppr, 'outlineLvl')
        if d_out is not None and d_out.isdigit():
            pa.level = int(d_out) + 1 if int(d_out) < 9 else None
        else:
            pa.level = info['level']
        npr = ppr.find(w('numPr')) if ppr is not None else None
        nid, il = (wval(npr, 'numId'), wval(npr, 'ilvl')) if npr is not None else (info['num'], info['ilvl'])
        if nid and nid != '0':
            if il is None or not il.isdigit():
                il = self.numbering.style_ilvl(nid, info['num_style'] or sid)
            lv = self.numbering.level(nid, int(il or 0))
            if lv is None or lv[0] != 'none':
                pa.num = (nid, int(il or 0))
        saved = (self._psz, self._pstyle_sz, self._hints)
        self._psz, self._pstyle_sz, self._hints = Counter(), info['sz'], []
        out, extras = [], []
        self.inl(p, None, out, extras)
        self.fld_flush_para(out)
        pa.segs = out
        pa.skip = info['toc']
        pa.extras = [x for x in extras]
        if self._psz:
            pa.size = self._psz.most_common(1)[0][0]
        hints, (self._psz, self._pstyle_sz, self._hints) = self._hints, saved
        if pa.level is None and hints and hints[0] and all(h == hints[0] for h in hints) and not pa.num:
            pa.level = hints[0]
        txt = [s for s in out if s[4] != 2 and s[0].strip()]
        pa.bold_all = bool(txt) and all(s[1] for s in txt)
        pa.code = bool(txt) and all(s[4] == 1 for s in txt) and not pa.level and not pa.num
        pa.mono_text = bool(txt) and all(s[4] == 1 for s in txt)
        return pa

    def cell_texts(self, tc, t):
        res = []
        for ch in tc:
            tg = ln(ch)
            if tg == 'p':
                pa = self.para(ch, extra=True)
                if pa.skip:
                    continue
                for x in [pa] + pa.extras:
                    if isinstance(x, Para):
                        s = render_segs(x.segs, plain=bool(x.level))
                        if s:
                            res.append(s)
            elif tg == 'tbl':
                t.nested = True
                sub = self.table(ch)
                rows = ['; '.join(' / '.join(c) for c in r if c) for r in sub.rows]
                s = '; '.join(r for r in rows if r)
                if s:
                    res.append(s)
            elif tg == 'sdt':
                sc = ch.find(w('sdtContent'))
                if sc is not None:
                    res.extend(self.cell_texts(sc, t))
        return res

    def table(self, tbl):
        t = Table()
        for tr in tbl.findall(w('tr')):
            row = []
            for tc in tr.findall(w('tc')):
                pr = tc.find(w('tcPr'))
                gs, vm = wval(pr, 'gridSpan'), None
                vmn = pr.find(w('vMerge')) if pr is not None else None
                if vmn is not None:
                    vm = 'restart' if vmn.get(w('val')) == 'restart' else 'cont'
                cell = [] if vm == 'cont' else self.cell_texts(tc, t)
                if vm == 'cont':
                    t.merged = True
                row.append(cell)
                if gs and gs.isdigit() and int(gs) > 1:
                    row.extend([[] for _ in range(int(gs) - 1)])
                    t.merged = True
            t.rows.append(row)
        self.stats['tables'] += 1
        return t

    def blocks(self, parent, items):
        for el in parent:
            t = ln(el)
            if t == 'p':
                pa = self.para(el)
                items.append(pa)
                for x in pa.extras:
                    if isinstance(x, Para):
                        x.extra, x.level = True, None
                    items.append(x)
                pa.extras = []
            elif t == 'tbl':
                items.append(self.table(el))
            elif t == 'sdt':
                sc = el.find(w('sdtContent'))
                if sc is not None:
                    self.blocks(sc, items)
            elif t in ('sdtContent', 'customXml', 'ins', 'moveTo'):
                self.blocks(el, items)
            elif t == 'AlternateContent':
                tmp = ET.Element('x')
                tmp.extend(self.ac_children(el))
                self.blocks(tmp, items)

    # ---- headings
    def assign_headings(self, items, warns):
        paras = [x for x in items if isinstance(x, Para) and not x.skip and not x.extra]
        real = [p for p in paras if p.level]
        body_sz = Counter()
        for p in paras:
            if p.size and not p.level:
                body_sz[p.size] += len(p.text())
        body = body_sz.most_common(1)[0][0] if body_sz else (self.styles.default_sz or 22)
        if len(real) < 2 and self.o.heur:
            cands = []
            for p in paras:
                if p.level or p.num or p.code or p.empty():
                    continue
                t = p.text().strip()
                if not t or len(t) > 90 or '\n' in p.text() or t[-1] in '.,;:!?':
                    continue
                big = bool(p.size) and p.size >= body * 1.2
                m = re.match(r'^(\d{1,2}(?:\.\d{1,2}){0,3})[.)]?\s+\S', t)
                if big or (p.bold_all and len(t) <= 70):
                    cands.append((p, (-(p.size or 0) if big else 0, 0 if p.bold_all else 1,
                                      len(m.group(1).split('.')) if m else 0)))
            total = len([p for p in paras if not p.empty()])
            if cands and len(cands) > 0.3 * max(total, 1):
                warns.append('heuristic headings skipped (too many candidates)')
            elif cands:
                keys = sorted({k for _, k in cands})
                for p, k in cands:
                    p.level, p.heur = min(keys.index(k) + 1, 4), True
                self.stats['heur'] = len(cands)
                warns.append('%d heuristic headings (no heading styles)' % len(cands))
        hs = [p for p in paras if p.level]
        if hs:
            shift = min(p.level for p in hs) - 1
            prev = 0
            for p in hs:
                lv = p.level - shift
                p.level = min(lv, prev + 1)
                prev = p.level
        else:
            warns.append('no headings found')
        mono_n = len([p for p in paras if p.mono_text])
        self.ignore_mono = bool(paras) and mono_n > 0.6 * max(len([p for p in paras if not p.empty()]), 1)

    def next_num(self, nid, il):
        lv = self.numbering.level(nid, il)
        start = lv[2] if lv else 1
        c = self.cnt.setdefault(nid, [None] * 10)
        c[il] = start if c[il] is None else c[il] + 1
        for k in range(il + 1, 10):
            c[k] = None
        return c, lv

    # ---- rendering
    def render_table(self, t):
        rows = [r for r in t.rows if any(r)]
        if not rows:
            return []
        n = max(len(r) for r in rows)
        rows = [r + [[]] * (n - len(r)) for r in rows]
        keep = [c for c in range(n) if any(r[c] for r in rows)]
        rows = [[r[c] for c in keep] for r in rows]
        if len(keep) <= 1:
            out = []
            for r in rows:
                for s in r[0]:
                    out.append(Block('p', s.replace('\x01', '  \n'), 'table flattened' if not out else None))
            return out
        warn = 'merged cells' if t.merged else None
        if t.nested:
            warn = 'nested table flattened into cell'
        elif len(keep) > 12:
            warn = 'wide table (%d cols)' % len(keep)

        def cell(c, head=False):
            s = '<br>'.join(c).replace('\x01', '<br>').replace('|', '\\|')
            return re.sub(r'(?<!\\)\*\*', '', s) if head else s   # header bold is redundant
        lines = ['| ' + ' | '.join(cell(c, k == 0) for c in r) + ' |' for k, r in enumerate(rows)]
        lines.insert(1, '|' + '-|' * len(keep))
        return [Block('table', '\n'.join(lines), warn)]

    def render(self, items):
        B, code, lw = [], [], {}

        def flush_code():
            if code:
                B.append(Block('code', '```\n' + '\n'.join(code) + '\n```'))
                del code[:]

        for it in items:
            if isinstance(it, Table):
                flush_code()
                lw.clear()
                B.extend(self.render_table(it))
                continue
            if it.skip:
                continue
            counters = None
            if it.num:
                counters, lv = self.next_num(*it.num)
            if it.empty():
                continue
            if it.code and not self.ignore_mono:
                code.append(''.join(s[0] for s in it.segs if s[4] != 2).replace('\t', '    ').rstrip())
                continue
            flush_code()
            if it.level and any(s[4] != 2 and s[0].strip() for s in it.segs):
                text = render_segs(it.segs, plain=True, ignore_mono=True).replace('\x01', ' ')
                if not text:
                    continue
                label = ''
                if it.num and lv and lv[0] not in ('bullet', 'none') and '%' in lv[1]:
                    label = re.sub(r'%(\d)', lambda m: num_text(
                        counters[int(m.group(1)) - 1] if counters[int(m.group(1)) - 1] is not None else 1,
                        (self.numbering.level(it.num[0], int(m.group(1)) - 1) or ('decimal',))[0]), lv[1]).strip() + ' '
                    label = label.replace('  ', ' ')
                lw.clear()
                B.append(Block('h', '#' * it.level + ' ' + label + text, level=it.level))
            elif it.num:
                text = render_segs(it.segs, ignore_mono=self.ignore_mono)
                ordered = lv is not None and lv[0] not in ('bullet', 'none')
                il = it.num[1]
                marker = ('%d. ' % counters[il]) if ordered else '- '
                indent = ' ' * sum(lw.get(k, 2) for k in range(il))
                lw[il] = len(marker)
                B.append(Block('li', indent + marker + text.replace('\x01', '\n' + indent + ' ' * len(marker))))
            else:
                text = render_segs(it.segs, ignore_mono=self.ignore_mono)
                if not text:
                    continue
                text = re.sub(r'^([' + BULLET_CHARS + r']) ?', '- ', text)
                text = re.sub(r'^(#{1,6}(?:\s|$)|>)', r'\\\1', text)
                lw.clear()
                B.append(Block('p', text.replace('\x01', '  \n')))
        flush_code()
        for label, text in self.note_order:
            B.append(Block('fn', '[^%s]: %s' % (label, text)))
        return B

    def convert(self):
        root = _xml(self.z, 'word/document.xml')
        body = root.find(w('body')) if root is not None else None
        if body is None:
            raise Fail('not a WordprocessingML document (no word/document.xml body)')
        items, warns = [], []
        self.blocks(body, items)
        self.ignore_mono = False
        self.assign_headings(items, warns)
        blocks = self.render(items)
        return blocks, warns


# ---------------------------------------------------------------- assemble / summarize
def assemble(blocks):
    parts, last_end, prev = [], 0, None
    ranges = {}
    for b in blocks:
        sep = '' if prev is None else ('\n' if prev.kind == b.kind and b.kind in ('li', 'fn') else '\n\n')
        start = 1 if prev is None else last_end + sep.count('\n')
        last_end = start + b.text.count('\n')
        parts.append(sep + b.text)
        if b.warn:
            ranges.setdefault(b.warn, []).append((start, last_end))
        prev = b
    return ''.join(parts) + '\n', ranges


def outline_of(md):
    heads, in_code = [], False
    lines = md.split('\n')
    for k, l in enumerate(lines, 1):
        if l.startswith('```'):
            in_code = not in_code
        m = None if in_code else re.match(r'(#{1,6}) (.*)', l)
        if m:
            heads.append((k, len(m.group(1)), m.group(2)))
    res = []
    for idx, (k, lv, text) in enumerate(heads):
        end = len(lines) + 1
        for k2, lv2, _ in heads[idx + 1:]:
            if lv2 <= lv:
                end = k2
                break
        res.append((k, lv, text, est_tokens('\n'.join(lines[k - 1:end - 1]))))
    return res


def summarize(md, blocks, warns, ranges, stats):
    words = len(re.findall(r'\S+', md))
    info = dict(words=words, tokens=int(est_tokens(md)),
                H=sum(1 for b in blocks if b.kind == 'h'), T=stats.get('tables', 0),
                L=sum(1 for b in blocks if b.kind == 'li'), I=stats.get('img', 0))
    w_out = list(warns)
    for k, v in ranges.items():
        rs = ','.join('L%d-%d' % r if r[0] != r[1] else 'L%d' % r[0] for r in v[:3])
        w_out.append('%s x%d %s%s' % (k, len(v), rs, ',...' if len(v) > 3 else ''))
    if stats.get('math'):
        w_out.append('%d equations as plain text' % stats['math'])
    if stats.get('comments_dropped'):
        w_out.append('%d comments dropped (--comments)' % stats['comments_dropped'])
    if stats.get('txbx'):
        w_out.append('%d text boxes inlined' % stats['txbx'])
    if '\ufffd' in md:
        w_out.append('%d replacement chars (encoding damage)' % md.count('\ufffd'))
    if len(md) < 200 and stats.get('img'):
        w_out.append('little text but %d images - scanned? needs OCR' % stats['img'])
    info['warn'] = w_out
    return info


def convert_docx_bytes(data, opts, stem):
    try:
        z = zipfile.ZipFile(io.BytesIO(data))
    except zipfile.BadZipFile:
        raise Fail('corrupt zip container')
    if 'word/document.xml' not in z.namelist():
        raise Fail('zip is not a Word document (no word/document.xml)')
    try:
        d = Docx(z, opts, stem)
        blocks, warns = d.convert()
    except ET.ParseError as e:
        raise Fail('XML parse error: %s' % e)
    md, ranges = assemble(blocks)
    md = re.sub(r'\n{3,}', '\n\n', md)
    return md, summarize(md, blocks, warns, ranges, d.stats)


# ---------------------------------------------------------------- legacy paths
def sniff(head):
    if not head:
        return 'empty'
    if head[:2] == b'PK':
        return 'ooxml'
    if head[:4] == b'\xd0\xcf\x11\xe0':
        return 'ole'
    low = head[:600].lstrip(b'\xef\xbb\xbf \r\n\t').lower()
    if low.startswith(b'{\\rtf'):
        return 'rtf'
    if low.startswith((b'<?xml', b'<html', b'<!doctype', b'mime-version', b'message-id', b'from:', b'date:',
                       b'<w:', b'<o:')) or b'mime-version' in low[:300]:
        return 'wordish'
    return 'unknown'


def find_antiword():
    exe = shutil.which('antiword')
    if not exe:
        for c in (r'C:\Program Files\Git\mingw64\bin\antiword.exe', r'C:\Program Files\Git\usr\bin\antiword.exe',
                  '/usr/bin/antiword', '/usr/local/bin/antiword'):
            if os.path.exists(c):
                exe = c
                break
    return exe


def antiword_md(data, tmpdir):
    exe = find_antiword()
    if not exe:
        raise Fail('antiword not found')
    src = os.path.join(tmpdir, 'in.doc')
    with open(src, 'wb') as fh:
        fh.write(data)
    env = dict(os.environ)
    for share in (os.path.join(os.path.dirname(exe), '..', 'share', 'antiword'), '/usr/share/antiword'):
        if os.path.isdir(share) and 'ANTIWORDHOME' not in env:
            env['ANTIWORDHOME'] = os.path.normpath(share)
    r = subprocess.run([exe, '-m', 'UTF-8.txt', '-w', '0', src], capture_output=True, env=env, timeout=120)
    text = r.stdout.decode('utf-8', 'replace')
    if r.returncode != 0 or not text.strip():
        raise Fail('antiword failed: %s' % (r.stderr.decode('utf-8', 'replace').strip()[:120] or 'empty output'))
    out, blank = [], False
    for l in text.replace('\r', '').split('\n'):
        s = l.strip()
        s = re.sub(r'^[%s]\s*' % BULLET_CHARS, '- ', s)
        if re.fullmatch(r'[-_=+|\s]{3,}', s):
            continue
        if not s:
            blank = True
            continue
        if blank and out:
            out.append('')
        blank = False
        out.append(s)
    return '\n'.join(out) + '\n'


def run_word(jobs, tmpdir):
    """jobs: list of (src_path, out_docx_path). Returns {src: (ok, detail)}."""
    ps1 = os.path.join(os.path.dirname(os.path.abspath(__file__)), 'doc2docx.ps1')
    if sys.platform != 'win32' or not os.path.exists(ps1):
        return {s: (False, 'Word COM unavailable on this platform') for s, _ in jobs}
    lst, pidf = os.path.join(tmpdir, 'list.txt'), os.path.join(tmpdir, 'pid.txt')
    with open(lst, 'w', encoding='utf-8') as fh:
        fh.write(''.join('%s|%s\n' % (s, o) for s, o in jobs))
    cmd = ['powershell.exe', '-NoProfile', '-NonInteractive', '-ExecutionPolicy', 'Bypass', '-File', ps1,
           '-ListFile', lst, '-PidFile', pidf]
    p = subprocess.Popen(cmd, stdout=subprocess.PIPE, stderr=subprocess.PIPE, stdin=subprocess.DEVNULL,
                         creationflags=0x08000000)
    timed_out = False
    try:
        out, err = p.communicate(timeout=min(30 + 60 * len(jobs), 600))
    except subprocess.TimeoutExpired:
        timed_out = True
        try:
            with open(pidf) as fh:
                pids = fh.read().split()
            for pid in pids:
                subprocess.run(['taskkill', '/F', '/T', '/PID', pid], capture_output=True)
        except OSError:
            pass
        p.kill()
        out, err = p.communicate()
    try:  # safety net: never leave the Word instance we started running
        with open(pidf) as fh:
            for pid in fh.read().split():
                subprocess.run(['taskkill', '/F', '/PID', pid], capture_output=True)
    except OSError:
        pass
    res = {}
    for line in out.decode('utf-8', 'replace').splitlines():
        parts = line.strip().split('|', 2)
        if len(parts) == 3 and parts[0] in ('OK', 'FAIL'):
            res[parts[1]] = (parts[0] == 'OK', parts[2])
        elif len(parts) == 3 and parts[0] == 'FAIL' and not parts[1]:
            for s, _ in jobs:
                res.setdefault(s, (False, parts[2]))
    for s, o in jobs:
        if s not in res:
            res[s] = (False, 'Word timed out (password-protected or corrupt file?)' if timed_out
                      else 'Word produced no result')
    return res


# ---------------------------------------------------------------- CLI
class Opts:
    pass


def expand(inputs):
    files = []
    for s in inputs:
        if any(ch in s for ch in '*?['):
            m = [f for f in sorted(glob.glob(s)) if os.path.isfile(f)]
        elif os.path.isdir(s):
            m = [os.path.join(s, f) for f in sorted(os.listdir(s)) if f.lower().endswith(('.doc', '.docx'))]
        else:
            m = [s]
        files.extend(f for f in m if not os.path.basename(f).startswith('~$'))
    seen, res = set(), []
    for f in files:
        a = os.path.abspath(f)
        if a.lower() not in seen:
            seen.add(a.lower())
            res.append(a)
    return res


def default_outdir():
    if os.environ.get('DOC2MD_OUT'):
        return os.environ['DOC2MD_OUT']
    if os.path.isdir(os.path.dirname(DEFAULT_OUT_WIN)):
        return DEFAULT_OUT_WIN
    here = os.path.dirname(os.path.abspath(__file__))
    cand = os.path.normpath(os.path.join(here, '..', '..', 'target-docs'))
    if os.path.basename(os.path.normpath(os.path.join(here, '..', '..'))) == 'doc-2md':
        return cand
    return os.path.abspath('target-docs')


def pick_out_name(stem, ext, src, manifest):
    base = sanitize_name(stem)
    cands = [base, '%s-%s' % (base, ext)] + ['%s-%d' % (base, i) for i in range(2, 100)]
    for c in cands:
        e = manifest.get(c + '.md')
        if e is None or e.get('src', '').lower() == src.lower():
            return c
    return cands[-1]


def line_for(status, name, path, info, extra=''):
    tail = ''
    if info:
        tail = ' | %d words ~%s tok | H:%d T:%d L:%d I:%d' % (
            info['words'], fmt_tok(info['tokens']), info['H'], info['T'], info['L'], info['I'])
        if info.get('warn'):
            tail += ' | warn: ' + '; '.join(info['warn'])
    return '%s %s -> %s%s%s' % (status, name, path, tail, extra)


def main(argv=None):
    for st in (sys.stdout, sys.stderr):
        try:
            st.reconfigure(encoding='utf-8')
        except Exception:
            pass
    ap = argparse.ArgumentParser(description='Convert .doc/.docx to lean Markdown (scripts only, no LLM).')
    ap.add_argument('inputs', nargs='+', help='file, folder or glob')
    ap.add_argument('-o', '--out', default=None, help='output folder (default: doc-2md/target-docs)')
    ap.add_argument('--images', choices=('mark', 'none', 'extract'), default='mark')
    ap.add_argument('--keep-typography', action='store_true', help='keep smart quotes/dashes/ellipsis')
    ap.add_argument('--no-heuristic-headings', action='store_true')
    ap.add_argument('--comments', action='store_true', help='include Word comments as footnotes [^cN]')
    ap.add_argument('--doc-engine', choices=('auto', 'word', 'antiword'), default='auto')
    ap.add_argument('--outline', action='store_true', help='print heading tree with line numbers and ~tokens')
    ap.add_argument('--force', action='store_true', help='ignore the cache')
    ap.add_argument('--json', action='store_true', help='machine-readable output')
    a = ap.parse_args(argv)

    o = Opts()
    o.outdir = os.path.abspath(a.out or default_outdir())
    o.images, o.ascii, o.heur, o.comments = a.images, not a.keep_typography, not a.no_heuristic_headings, a.comments
    os.makedirs(o.outdir, exist_ok=True)
    sig = hashlib.sha1(('%s|%s|%s|%s|%s|%s' % (VERSION, o.images, o.ascii, o.heur, o.comments, a.doc_engine)).encode()).hexdigest()[:10]
    mpath = os.path.join(o.outdir, '.doc2md-manifest.json')
    try:
        with open(mpath, encoding='utf-8') as fh:
            manifest = json.load(fh)
    except (OSError, ValueError):
        manifest = {}

    files = expand(a.inputs)
    results = []
    jobs = []
    for src in files:
        r = dict(src=src, name=os.path.basename(src))
        results.append(r)
        try:
            with open(src, 'rb') as fh:
                data = fh.read()
        except OSError as e:
            r.update(status='FAIL', error='cannot read: %s' % e.strerror)
            continue
        kind = sniff(data[:1024])
        if kind == 'empty':
            r.update(status='FAIL', error='empty file (0 bytes)')
            continue
        if kind == 'unknown':
            r.update(status='FAIL', error='not a Word file (unrecognized content)')
            continue
        ext = os.path.splitext(src)[1].lstrip('.').lower() or 'doc'
        stem = os.path.splitext(os.path.basename(src))[0]
        sha = hashlib.sha1(data).hexdigest()
        base = pick_out_name(stem, ext, src, manifest)
        out_path = os.path.join(o.outdir, base + '.md')
        r.update(data=data, kind=kind, stem=base, out=out_path, sha=sha)
        e = manifest.get(base + '.md')
        if not a.force and e and e.get('sha1') == sha and e.get('sig') == sig and os.path.exists(out_path) \
                and e.get('src', '').lower() == src.lower():
            r.update(status='cached', info=e.get('info'))
            continue
        jobs.append(r)

    tmpdir = tempfile.mkdtemp(prefix='doc2md-')
    try:
        legacy = [r for r in jobs if r['kind'] != 'ooxml']
        word = {}
        if legacy and a.doc_engine != 'antiword':
            wj = []
            for k, r in enumerate(legacy):
                r['tmp'] = os.path.join(tmpdir, '%d.docx' % k)
                wj.append((r['src'], r['tmp']))
            word = run_word(wj, tmpdir)
        for r in jobs:
            try:
                data, degraded = r['data'], False
                if r['kind'] != 'ooxml':
                    ok, detail = word.get(r['src'], (False, 'not attempted'))
                    if ok and os.path.exists(r['tmp']):
                        with open(r['tmp'], 'rb') as fh:
                            data = fh.read()
                    elif a.doc_engine == 'word' or (a.doc_engine == 'auto' and r['kind'] != 'ole'):
                        raise Fail('Word conversion failed: %s' % detail)
                    else:
                        try:
                            txt = antiword_md(r['data'], tmpdir)
                        except Fail as e:
                            raise Fail('%santiword: %s' % ('Word: %s; ' % detail[:160] if word else '', e))
                        words = len(txt.split())
                        info = dict(words=words, tokens=int(est_tokens(txt)), H=0, T=0, L=0, I=0,
                                    warn=['degraded: text only (antiword)' + ('' if a.doc_engine == 'antiword' else '; Word failed: %s' % detail[:80])])
                        md, degraded = txt, True
                if not degraded:
                    md, info = convert_docx_bytes(data, o, r['stem'])
                with open(r['out'], 'w', encoding='utf-8', newline='\n') as fh:
                    fh.write(md)
                manifest[r['stem'] + '.md'] = dict(src=r['src'], sha1=r['sha'], sig=sig, info=info)
                r.update(status='DEGRADED' if degraded else 'OK', info=info, md=md)
            except Fail as e:
                r.update(status='FAIL', error=str(e))
            except Exception as e:  # never crash the batch on one bad file
                r.update(status='FAIL', error='%s: %s' % (type(e).__name__, e))
    finally:
        shutil.rmtree(tmpdir, ignore_errors=True)

    try:
        with open(mpath, 'w', encoding='utf-8') as fh:
            json.dump(manifest, fh, ensure_ascii=False, indent=1)
    except OSError:
        pass

    failed = False
    if a.json:
        print(json.dumps([{k: v for k, v in r.items() if k not in ('data', 'md', 'tmp')} for r in results],
                         ensure_ascii=False, indent=1))
    for r in results:
        if r['status'] == 'FAIL':
            failed = True
        if a.json:
            continue
        if r['status'] == 'FAIL':
            print('FAIL %s | %s' % (r['name'], r['error']))
            continue
        print(line_for(r['status'], r['name'], r['out'], r.get('info')))
        if a.outline:
            md = r.get('md')
            if md is None:
                try:
                    with open(r['out'], encoding='utf-8') as fh:
                        md = fh.read()
                except OSError:
                    md = ''
            for k, lv, text, tok in outline_of(md):
                print('  L%-5d %s %s ~%st' % (k, '#' * lv, text[:70], fmt_tok(tok)))
    return 1 if failed else 0


if __name__ == '__main__':
    sys.exit(main())
