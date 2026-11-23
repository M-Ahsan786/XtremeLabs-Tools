"""
Helix by XtremeLabs branding for Word documents.

Everything here is ADDITIVE: it never restyles existing content. It can
  - read a lab (markdown text or an existing .docx) and pull out its course,
    lab number, title, short summary, exercises, VMs, exam objective and time
  - build a Helix lab feature page from that (its own section, no border,
    no header/footer) and insert it in front of an existing document
  - put a small HELIX lockup in the header of existing sections

Brand rules come from the helix-brand skill: Deep Navy #16273F, Navy Mid
#213F66, white XtremeLabs logo, HELIX lockup, tagline, XtremeLabs Blue #4078BD
accent, the double-helix motif in its own table cell.
Assets are pre-rendered PNGs in static/helix (see scripts/build_helix_assets.py).
Anything a lab does not state is simply left off the page.
"""
import os
import re
import math
import logging
from copy import deepcopy

from docx import Document
from docx.enum.table import WD_TABLE_ALIGNMENT, WD_CELL_VERTICAL_ALIGNMENT
from docx.enum.text import WD_PARAGRAPH_ALIGNMENT, WD_LINE_SPACING, WD_TAB_ALIGNMENT
from docx.oxml import OxmlElement
from docx.oxml.ns import qn
from docx.shared import Inches, Pt, RGBColor, Emu

logger = logging.getLogger(__name__)

ASSET_DIR = os.path.join(os.path.dirname(os.path.abspath(__file__)), 'static', 'helix')
LOGO_INVERSE = os.path.join(ASSET_DIR, 'logo_inverse.png')
LOCKUP_DARK = os.path.join(ASSET_DIR, 'helix_lockup_dark.png')    # white HELIX, for navy
LOCKUP_LIGHT = os.path.join(ASSET_DIR, 'helix_lockup_light.png')  # navy HELIX, for white
MOTIF = os.path.join(ASSET_DIR, 'helix_motif_glow.png')

DEEP_NAVY = '16273F'
NAVY_MID = '213F66'
XL_BLUE = '4078BD'
XL_BLUE_RGB = RGBColor(0x40, 0x78, 0xBD)
ICE = RGBColor(0xCF, 0xE0, 0xF2)
BLUE_LIGHT = RGBColor(0x8F, 0xB4, 0xDB)
SEPARATOR = RGBColor(0x5B, 0x73, 0x93)
WHITE = RGBColor(0xFF, 0xFF, 0xFF)

SERIF = 'Cambria'   # display face of the feature page: ships with Office, lining figures (8.2.2, 3.5)
SANS = 'Calibri'

TAGLINE = 'Skills you build. Skills you prove.'

# Marker so we can tell a Helix page/header was already added
HELIX_MARKER = 'HelixBrand'


# ==========================================================================
# 1. Reading a lab
# ==========================================================================
def _clean(text):
    """Markdown/HTML line -> plain text."""
    t = text
    t = re.sub(r'!\[[^\]]*\]\([^)]*\)', '', t)          # images
    t = re.sub(r'\[([^\]]+)\]\([^)]*\)', r'\1', t)      # links
    t = re.sub(r'<[^>]+>', ' ', t)                      # html tags, <br>
    t = t.replace('**', '').replace('__', '').replace('`', '')
    t = re.sub(r'^\s*(?:\d+\.\s+)+', '', t)             # "1. " and "1. 2. " step numbers
    t = re.sub(r'^\s*[-*+]\s+', '', t)                  # bullets
    t = re.sub(r'(?<![\w*])\*(?=\S)|(?<=\S)\*(?![\w*])', '', t)  # *italic*
    t = re.sub(r'\s+', ' ', t).strip()
    return t


def lines_from_markdown(content):
    """[(text, is_heading)] for a lab markdown file; code blocks are skipped."""
    out, in_code = [], False
    for raw in content.lstrip('﻿').splitlines():   # ignore a BOM at the start
        s = raw.strip()
        if s.startswith('```'):
            in_code = not in_code
            continue
        if in_code or not s:
            continue
        m = re.match(r'^(#{1,6})\s*(.*)$', s)
        if m:
            t = _clean(m.group(2))
            if t:
                out.append((t, True))
            continue
        t = _clean(s)
        if t:
            out.append((t, False))
    return out


def lines_from_docx(doc):
    """[(text, is_heading)] for an existing Word document. A paragraph counts as
    a heading when it uses a Heading/Title style or all its text is bold."""
    from docx.text.paragraph import Paragraph
    out = []
    for p_el in doc.element.body.iter(qn('w:p')):
        p = Paragraph(p_el, doc)
        text = p.text.strip()
        if not text:
            continue
        try:
            style = p.style.name if p.style is not None else ''
        except Exception:
            style = ''
        runs = [r for r in p.runs if r.text.strip()]
        all_bold = bool(runs) and all(r.bold for r in runs)
        heading = style.startswith(('Heading', 'Title')) or (all_bold and len(text) < 150)
        t = _clean(text)
        if t:
            out.append((t, heading))
    return out


_LAB_RE = re.compile(r'^(Lab|Module)\s+(\d[\w.]*)\s*[:\-–—.]\s*(.+)$', re.I)
_EX_RE = re.compile(r'^Exercise\s+(\d+)\s*[:\-–—.]\s*(.+)$', re.I)
_GENERIC_HEADINGS = {
    'introduction', 'login information', 'objective', 'objectives', 'overview', 'learning outcomes',
    'exam objective', 'exam objectives', 'estimated lab time', 'additional lab tips', 'scenario',
    'lab description', 'testing report', 'username', 'password', 'note', 'tip',
}
_BOILERPLATE = ('welcome to', 'in this module, you will be provided', 'click the', 'the main tasks',
                'note:', 'tip:', 'important:', 'caution:', 'write the lab scenario', 'write a short')

_COMPTIA_NAMES = ['A+', 'Network+', 'Security+', 'Server+', 'Linux+', 'CySA+', 'PenTest+', 'Cloud+',
                  'CloudNetX', 'Data+', 'DataSys+', 'DataX', 'Project+', 'Tech+', 'SecurityX', 'CASP+']
_VM = r'[A-Z][A-Z0-9]*(?:-[A-Z0-9]+)+'
_VM_RES = [
    re.compile(rf'^For\s+({_VM})\s*:?$'),
    re.compile(rf'(?i:connect to|connected to|sign in to|signed in to|log on to|log in to|logged in to|'
               rf'switch to|switch back to|return to|go back to)\s+(?:the\s+)?({_VM})\b'),
    re.compile(rf'(?:^|[.;]\s+)(?i:on|from)\s+(?:the\s+)?({_VM})\s*(?:,|\bVM\b|\bvirtual machine\b)'),  # "On SEA-DEV1, open..."
]
# a line that lists the lab's machines: "Four virtual machines: SEA-DEV1, SEA-DEV2 ..."
_VM_LIST_LINE = re.compile(r'\b(?:virtual machines?|VMs?|lab machines?)\b\s*(?:used\s*)?[:\-–]', re.I)
# sections that list the lab's machines, best first
_VM_SECTIONS = [
    re.compile(r'\b(devices?|virtual machines?|vms?|machines?)\b.*\b(used|in this lab|required)\b|'
               r'^(?:your\s+|the\s+|lab\s+|our\s+)?(devices?|virtual machines?|vms?|machines?)$'),
    re.compile(r'^(before you begin|prerequisites?|pre-requisites?|requirements|lab requirements|'
               r'lab environment|lab setup|login information)$'),
]
_VM_HINT = re.compile(r'(?:^|-)(HOST|DC|SVR|SRV|CL|ADM|VM|WS|PC|DEV|UBUNTU|KALI|LINUX|WIN|SERVER|CLIENT|NODE|'
                      r'FW|ROUTER|GW|NAT|EDGE|CORE|APP|WEB|SQL|FS)(?:\d*)(?:-|$)')


def _is_vm_name(name):
    """Machine names (MAD-DC1, SEA-DEV1, MAD-HOST, XLAB-UBUNTU1), not exam codes
    or algorithm names (MD-102, SHA-512, AES-256, XTS-AES, OMA-URI)."""
    if name == 'VM-NAME' or re.match(r'^[A-Z]{2,5}-\d+[A-Z]?\d*$', name):
        return False
    return bool(re.search(r'\d', name)) or bool(_VM_HINT.search(name))


def _norm(heading):
    return heading.rstrip(':').strip().lower()


def _shorten(text, limit=230):
    """Keep whole sentences up to `limit` characters."""
    sentences = re.split(r'(?<=[.!?])\s+', text.strip())
    out = ''
    for s in sentences:
        if len(out) + len(s) + 1 > limit:
            break
        out = (out + ' ' + s).strip()
    if not out and sentences and len(sentences[0]) <= limit + 90:
        out = sentences[0]          # one long sentence: keep it whole rather than cut it
    if not out:
        cut = text[:limit].rsplit(' ', 1)[0].rstrip(',;:')
        out = cut + '…'
    return out


def _detect_course(all_text):
    counts = {}
    for name in _COMPTIA_NAMES:
        esc = re.escape(name)
        base = re.escape(name.rstrip('+'))
        # "CompTIA Server+", and file-name forms such as "CompTIA-Server" / "CompTIA_Server+"
        n = len(re.findall(rf'CompTIA[\s_-]+{base}(?:\+|(?![\w+]))', all_text, re.I))
        if name.endswith('+') and len(name) > 3:  # bare "Server+" is safe, bare "A+" is not
            n += len(re.findall(rf'(?<![\w+]){esc}', all_text))
        if n:
            counts['CompTIA ' + name] = counts.get('CompTIA ' + name, 0) + n
    for code in re.findall(r'\b((?:AZ|SC|MS|MD|AI|DP|PL|MB|AB|GH)-\d{3,4})\b', all_text):
        counts[code.upper()] = counts.get(code.upper(), 0) + 1
    if not counts:
        return ''
    return max(counts.items(), key=lambda kv: kv[1])[0]


_SUMMARY_KEYS = [('overview', 'description', 'summary', 'about this lab', 'about the lab'),
                 ('scenario', 'scenerio', 'scenrio', 'senario'),
                 ('introduction', 'intro')]
_PERSONA = re.compile(r"^(?:you are|you're|imagine you are|imagine you're)\b[^.]*\.\s*", re.I)


def _find_summary(lines):
    """First real paragraph under an overview/description, then scenario, then
    introduction heading (spelling-tolerant). A leading persona sentence such
    as 'You are Jordan Chen, Modern Endpoint Administrator at Contoso.' is dropped."""
    for keys in _SUMMARY_KEYS:
        for i, (t, h) in enumerate(lines):
            if not (h and any(k in _norm(t) for k in keys)):
                continue
            for t2, h2 in lines[i + 1:i + 12]:
                if h2:
                    break
                text = _PERSONA.sub('', t2).strip()
                if len(text) >= 40 and not text.lower().startswith(_BOILERPLATE):
                    return _shorten(text)
    # no usable section (e.g. an empty "Overview:"): first real paragraph of the intro
    for t, h in lines:
        text = _PERSONA.sub('', t).strip()
        if (not h and len(text) >= 60 and ' ' in text and not text.lower().startswith(_BOILERPLATE)
                and not _EX_RE.match(text)):
            return _shorten(text)
    return ''


_OBJ_NUM = re.compile(r'(?<![\d.])(\d{1,2}\.\d{1,2})(?![\d.])')


def _find_objective(lines):
    """Exam objective number -> 'Objective 3.5'. Works with or without a heading:
      - 'Objective 3.5' / 'Exam Objective: 3.5' anywhere
      - an 'Exam Objective(s)' heading, or any line about the exam objective /
        its domain, with the number on that line or the next few lines
        ('...part of the "3.0 - Security" domain:' then '3.5 Given a scenario...')
    'X.0' numbers are domains, so a non-.0 number always wins."""
    for t, _ in lines:
        m = re.search(r'\bobjective\s*(?:no\.?|number|#)?\s*[:\-–]?\s*(\d{1,2}\.\d{1,2})(?![\d.])', t, re.I)
        if m and not m.group(1).endswith('.0'):
            return 'Objective ' + m.group(1)
    found = []
    for i, (t, _) in enumerate(lines):
        low = t.lower()
        if 'exam objective' in low or ('objective' in low and 'domain' in low):
            for t2, _ in lines[i:i + 6]:
                found += _OBJ_NUM.findall(t2)
            if any(not n.endswith('.0') for n in found):
                break
    if not found:
        return ''
    specific = next((n for n in found if not n.endswith('.0')), None)
    # only the domain is stated ("part of the 3.0 - Security domain"): say so, not "Objective 3.0"
    return f'Objective {specific}' if specific else f'Domain {found[0]}'


_TIME_LABEL = re.compile(
    r'^(?:estimated\s+(?:lab\s+)?(?:time|duration)|lab\s+(?:time|duration|length)|time\s+to\s+complete|'
    r'completion\s+time|time\s+required|estimated\s+completion\s+time)\b', re.I)
# bare "Duration:" / "Time:" only count with a colon/dash and a time on the same line
_TIME_LABEL_WEAK = re.compile(r'^(?:duration|time)\s*[:\-–]', re.I)
# "This lab should take approximately 90 minutes", "the module takes about 1 hour", ...
_TIME_SENTENCE = re.compile(
    r'\b(?:this|the|entire|whole)\s+(?:entire\s+|whole\s+)?(?:lab|module|activity)\b[^.]*?'
    r'\b(?:take|takes|taking|last|lasts|require|requires|complete|completed|completion|duration|should|will)\b', re.I)
_DURATION = re.compile(
    r'(\d+(?:\.\d+)?)(?:\s*(?:-|–|to)\s*(\d+(?:\.\d+)?))?\s*(hours?|hrs?|minutes?|mins?)\b'
    r'(?:\s*(?:and\s+)?(\d+)\s*(?:minutes?|mins?)\b)?', re.I)


def _format_duration(m):
    lo, hi, unit, extra_min = m.group(1), m.group(2), m.group(3).lower(), m.group(4)
    if not re.sub(r'[^1-9]', '', lo + (hi or '')):
        return ''                                   # "00 minutes" template placeholder
    is_hours = unit.startswith(('hour', 'hr'))
    amount = f'{lo}-{hi}' if hi else lo
    word = 'hour' if is_hours else 'minute'
    if amount != '1':
        word += 's'
    text = f'{amount} {word}'
    if is_hours and extra_min:
        text += f' {extra_min} minutes'
    return text


def _find_lab_time(lines):
    """Estimated lab time, from (in this order):
      1. a label line, with or without '#', bold or not: 'Estimated Lab Time: 70 minutes',
         'Estimated Lab Time:15 minutes', 'Duration - 1 hour', or the label alone with
         the time on the next line ('Approximately 25 minutes.')
      2. a sentence about the lab as a whole: 'This lab should take approximately
         90 minutes to complete.' Step text such as 'This process will take
         approximately 5 minutes' is ignored because it is not about the lab."""
    for i, (t, _) in enumerate(lines):
        if _TIME_LABEL.match(t) and len(t) < 120:
            window = lines[i:i + 3]
        elif _TIME_LABEL_WEAK.match(t) and len(t) < 60:
            window = lines[i:i + 1]
        else:
            continue
        for t2, _ in window:
            m = _DURATION.search(t2)
            if m and _format_duration(m):
                return _format_duration(m)
    for t, _ in lines:
        if _TIME_SENTENCE.search(t):
            m = _DURATION.search(t)
            if m and _format_duration(m):
                return _format_duration(m)
    return ''


def extract_lab_info(lines, filename='', course=''):
    """Pull the feature-page fields out of a lab. Missing fields stay ''/[]."""
    info = {'course': '', 'label': '', 'title': '', 'summary': '', 'exercises': [],
            'vms': [], 'objective': '', 'time': ''}

    # --- lab number + title
    for t, _ in lines[:60]:
        m = _LAB_RE.match(t)
        if m:
            info['label'] = f"{m.group(1).title()} {m.group(2).rstrip('.')}"
            info['title'] = m.group(3).strip()
            break
    if not info['title']:
        for t, h in lines[:15]:
            if (h and _norm(t) not in _GENERIC_HEADINGS and len(t) <= 150
                    and not re.match(r'^(for|exercise|task)\b', t, re.I)):
                info['title'] = t.rstrip(':')
                break
    stem = os.path.splitext(os.path.basename(filename or ''))[0]
    stem = re.sub(r'_+', ' ', stem)
    stem = re.sub(r'\s+updated$', '', stem, flags=re.I).strip()
    fm = re.match(r'^(?:Lab\s*)?(\d+(?:\.\d+)+)\s*[-–—:]?\s*(.*)$', stem, re.I)
    if not info['label'] and fm:
        info['label'] = 'Lab ' + fm.group(1)
    if not info['title']:
        info['title'] = (fm.group(2) if fm and fm.group(2) else stem).strip()
    # "8.2.2 Title" style headings: move the number into the label
    m = re.match(r'^(\d+(?:\.\d+)+)\s*[-–—:]?\s+(.+)$', info['title'])
    if m:
        info['label'] = info['label'] or 'Lab ' + m.group(1)
        info['title'] = m.group(2)

    # --- course: given > detected
    all_text = '\n'.join(t for t, _ in lines) + '\n' + (filename or '')
    info['course'] = (course or '').strip() or _detect_course(all_text)

    # --- summary: from the lab's own intro (before the first exercise), so an
    # exercise's "Scenario" is never used for the whole lab
    intro_end = next((i for i, (t, h) in enumerate(lines) if h and _EX_RE.match(t)), len(lines))
    info['summary'] = (_find_summary(lines[:intro_end]) or
                       (_find_summary(lines) if intro_end == len(lines) else ''))

    # --- exercises (first title seen for each number wins). Exercise 0 /
    # "Prerequisites" is environment setup, not a lab exercise, so it is left off.
    exercises = {}
    for t, _ in lines:
        m = _EX_RE.match(t)
        if m:
            n = int(m.group(1))
            title = m.group(2).strip().rstrip(':').strip()
            if (n not in exercises and title and 'title here' not in title.lower()
                    and n > 0 and not re.match(r'^(prerequisites?|pre-requisites?|lab setup|setup)\b', title, re.I)):
                exercises[n] = title
    info['exercises'] = [(n, exercises[n]) for n in sorted(exercises)]

    info['objective'] = _find_objective(lines)
    info['time'] = _find_lab_time(lines)

    # --- VMs: the lab's own device list ("Device(s) Used in This Lab",
    # "Virtual Machines", "Login Information" > "For MAD-CL1") wins; otherwise the
    # machines the steps connect to, in order of first mention
    vms = []

    def take(names):
        for name in names:
            if name not in vms and _is_vm_name(name):
                vms.append(name)

    for section in _VM_SECTIONS:
        for i, (t, h) in enumerate(lines):
            if h and section.search(_norm(t)):
                for t2, h2 in lines[i + 1:i + 15]:
                    if h2 and not re.match(rf'^For\s+{_VM}', t2):   # "For MAD-CL1" sub-headings stay inside
                        break
                    take(re.findall(rf'(?<![\w-])({_VM})(?![\w-])', t2))
                if vms:
                    break
        if vms:
            break
    if not vms:
        for t, _ in lines:
            if _VM_LIST_LINE.search(t):
                take(re.findall(rf'(?<![\w-])({_VM})(?![\w-])', t))
                if vms:
                    break
    if not vms:
        for t, _ in lines:
            for rx in _VM_RES:
                take(rx.findall(t))
    info['vms'] = vms[:4]
    return info


def lab_info_from_markdown(content, filename='', course=''):
    return extract_lab_info(lines_from_markdown(content), filename, course)


def lab_info_from_docx(doc, filename='', course=''):
    return extract_lab_info(lines_from_docx(doc), filename, course)


# ==========================================================================
# 2. Small XML helpers
# ==========================================================================
def _set(el, tag, **attrs):
    child = el.find(qn(tag))
    if child is None:
        child = OxmlElement(tag)
        el.append(child)
    for k, v in attrs.items():
        child.set(qn(k), str(v))
    return child


def _twips(length):
    return int(round(Emu(length).inches * 1440))


def _shade_cell(cell, hex_fill):
    tcPr = cell._tc.get_or_add_tcPr()
    _set(tcPr, 'w:shd', **{'w:val': 'clear', 'w:color': 'auto', 'w:fill': hex_fill})


def _cell_margins(cell, top=0, bottom=0):
    """Top/bottom only: left/right cell margins shift the whole table sideways
    in older Word compatibility modes, so horizontal padding is done with
    paragraph indents instead."""
    tcPr = cell._tc.get_or_add_tcPr()
    mar = tcPr.find(qn('w:tcMar'))
    if mar is None:
        mar = OxmlElement('w:tcMar')
        tcPr.append(mar)
    for side, val in (('top', top), ('left', 0), ('bottom', bottom), ('right', 0)):
        _set(mar, f'w:{side}', **{'w:w': _twips(val), 'w:type': 'dxa'})


def _row_height_exact(row, height):
    trPr = row._tr.get_or_add_trPr()
    _set(trPr, 'w:cantSplit')
    _set(trPr, 'w:trHeight', **{'w:val': _twips(height), 'w:hRule': 'exact'})


def _tight(paragraph, before=0, after=0, line=1.0):
    pf = paragraph.paragraph_format
    pf.space_before = Pt(before)
    pf.space_after = Pt(after)
    pf.line_spacing = line
    return paragraph


def _run(paragraph, text, size, color, bold=False, font=SANS, spacing=None):
    run = paragraph.add_run(text)
    rPr = run._element.get_or_add_rPr()
    rFonts = rPr.find(qn('w:rFonts'))
    if rFonts is None:
        rFonts = OxmlElement('w:rFonts')
        rPr.insert(0, rFonts)
    for a in ('w:ascii', 'w:hAnsi', 'w:cs', 'w:eastAsia'):
        rFonts.set(qn(a), font)
    run.font.size = Pt(size)
    run.font.bold = bold
    run.font.color.rgb = color
    if spacing is not None:  # letter spacing in points
        _set(rPr, 'w:spacing', **{'w:val': int(spacing * 20)})
    return run


_TBLPR_ORDER = ['w:tblStyle', 'w:tblpPr', 'w:tblOverlap', 'w:bidiVisual', 'w:tblStyleRowBandSize',
                'w:tblStyleColBandSize', 'w:tblW', 'w:jc', 'w:tblCellSpacing', 'w:tblInd', 'w:tblBorders',
                'w:shd', 'w:tblLayout', 'w:tblCellMar', 'w:tblLook', 'w:tblCaption', 'w:tblDescription']


def _table_full_width(table, col_widths):
    """Fixed-width, borderless table with zero cell padding that starts exactly
    at the page edge."""
    tbl = table._tbl
    tblPr = tbl.tblPr
    total = sum(_twips(w) for w in col_widths)
    _set(tblPr, 'w:tblW', **{'w:w': total, 'w:type': 'dxa'})
    _set(tblPr, 'w:tblInd', **{'w:w': 0, 'w:type': 'dxa'})
    borders = OxmlElement('w:tblBorders')
    for side in ('top', 'left', 'bottom', 'right', 'insideH', 'insideV'):
        b = OxmlElement(f'w:{side}')
        b.set(qn('w:val'), 'nil')
        borders.append(b)
    tblPr.append(borders)
    _set(tblPr, 'w:tblLayout', **{'w:type': 'fixed'})
    mar = OxmlElement('w:tblCellMar')
    for side in ('top', 'left', 'bottom', 'right'):
        m = OxmlElement(f'w:{side}')
        m.set(qn('w:w'), '0')
        m.set(qn('w:type'), 'dxa')
        mar.append(m)
    tblPr.append(mar)
    _set(tblPr, 'w:tblCaption', **{'w:val': HELIX_MARKER})
    children = list(tblPr)
    for c in children:
        tblPr.remove(c)
    rank = {qn(t): i for i, t in enumerate(_TBLPR_ORDER)}
    for c in sorted(children, key=lambda c: rank.get(c.tag, 99)):
        tblPr.append(c)
    for gc, w in zip(tbl.tblGrid.findall(qn('w:gridCol')), col_widths):
        gc.set(qn('w:w'), str(_twips(w)))
    for row in table.rows:
        for cell, w in zip(row.cells, col_widths):
            cell.width = w


def _bottom_rule(paragraph, color=XL_BLUE, size=18):
    pPr = paragraph._p.get_or_add_pPr()
    pbdr = OxmlElement('w:pBdr')
    bottom = OxmlElement('w:bottom')
    for k, v in (('w:val', 'single'), ('w:sz', str(size)), ('w:space', '1'), ('w:color', color)):
        bottom.set(qn(k), v)
    pbdr.append(bottom)
    # pBdr goes before spacing/ind in pPr
    anchor = next((pPr.find(qn(t)) for t in ('w:shd', 'w:tabs', 'w:suppressAutoHyphens', 'w:spacing', 'w:ind',
                                              'w:jc') if pPr.find(qn(t)) is not None), None)
    if anchor is not None:
        anchor.addprevious(pbdr)
    else:
        pPr.append(pbdr)


def _wrap_count(text, chars_per_line):
    """Rough number of lines `text` wraps to."""
    lines, cur = 1, 0
    for word in text.split():
        add = len(word) + (1 if cur else 0)
        if cur + add > chars_per_line and cur:
            lines += 1
            cur = len(word)
        else:
            cur += add
    return lines


# ==========================================================================
# 3. The Helix lab feature page
# ==========================================================================
def build_cover_document(info, page_width=Inches(8.5), page_height=Inches(11)):
    """A one-page Word document: the Helix lab feature page, ending in a
    next-page section break so it can be inserted in front of another document.
    `info` is a dict from extract_lab_info (a plain title string also works)."""
    if isinstance(info, str):
        info = {'title': info}
    info = {k: info.get(k) or ('' if k not in ('exercises', 'vms') else []) for k in
            ('course', 'label', 'title', 'summary', 'exercises', 'vms', 'objective', 'time')}

    doc = Document()
    sec = doc.sections[0]
    sec.page_width = page_width
    sec.page_height = page_height
    sec.orientation = 1 if page_width > page_height else 0
    for attr in ('top_margin', 'bottom_margin', 'left_margin', 'right_margin',
                 'header_distance', 'footer_distance', 'gutter'):
        setattr(sec, attr, 0)
    body = doc.element.body
    for p in list(body.iterchildren(qn('w:p'))):
        body.remove(p)

    pw, ph = Emu(page_width), Emu(page_height)
    right_w = Emu(int(pw * 0.30))
    left_w = Emu(pw - right_w)
    foot_h = Inches(1.45)
    # Word keeps ~0.2in for an (empty) footer line even at zero margins, so the
    # table stops short of the page bottom or its last row spills to page 2
    main_h = Emu(ph - foot_h - Inches(0.25))
    pad_l, pad_r, pad_top = Inches(0.75), Inches(0.5), Inches(0.75)
    content_pt = Emu(left_w - pad_l - pad_r).pt

    # Outer table: one row, two shaded cells (each painted as one piece, so no
    # hairline seams in PDFs). The left cell holds an unshaded 2-row table:
    # the lab details on top and the HELIX signature pinned at the bottom.
    outer_h = Emu(main_h + foot_h)
    table = doc.add_table(rows=1, cols=2)
    table.alignment = WD_TABLE_ALIGNMENT.LEFT
    table.autofit = False
    _table_full_width(table, (left_w, right_w))
    _row_height_exact(table.rows[0], outer_h)
    _shade_cell(table.cell(0, 0), DEEP_NAVY)
    _shade_cell(table.cell(0, 1), NAVY_MID)

    outer_left = table.cell(0, 0)
    outer_left.vertical_alignment = WD_CELL_VERTICAL_ALIGNMENT.TOP
    inner = outer_left.add_table(rows=2, cols=1)
    _table_full_width(inner, (left_w,))
    _row_height_exact(inner.rows[0], Emu(main_h - Pt(3)))  # room for the cell's closing paragraph
    _row_height_exact(inner.rows[1], foot_h)
    # the cell's leading empty paragraph would push the inner table down: drop it
    first_p = outer_left._tc.find(qn('w:p'))
    if first_p is not None and first_p.getnext() is inner._tbl:
        outer_left._tc.remove(first_p)
    closing = outer_left.paragraphs[-1]
    _tight(closing)
    closing.paragraph_format.line_spacing_rule = WD_LINE_SPACING.EXACTLY
    closing.paragraph_format.line_spacing = Pt(1)

    def padded(p, before=0, after=0, line=1.0):
        _tight(p, before, after, line)
        p.paragraph_format.left_indent = pad_l
        p.paragraph_format.right_indent = pad_r
        return p

    # ---- fit: pick a title size and how many exercises fit, then the gap
    title = info['title'] or 'Hands-On Lab'
    summary = info['summary']
    # (number, title) pairs; plain titles are numbered 1, 2, 3...
    numbered = [e if isinstance(e, (tuple, list)) else (i + 1, e) for i, e in enumerate(info['exercises'])]
    exercises = [t for _, t in numbered]
    meta = [', '.join(info['vms']), info['objective'], info['time']]
    meta = [m for m in meta if m]
    logo_h = Inches(2.0).pt * 227 / 1389
    budget = Emu(main_h).pt - Emu(pad_top).pt - 24  # safety

    def height(title_pt, n_ex):
        h = logo_h + 11 + (20 if info['label'] else 0)
        h += 6 + _wrap_count(title, int(content_pt / (title_pt * 0.56))) * title_pt * 1.22
        h += 12 + 6
        if summary:
            h += 18 + _wrap_count(summary, int(content_pt / 5.6)) * 14
        if n_ex:
            h += 12 + sum(5 + 14 * _wrap_count(e, int((content_pt - 28) / 5.4)) for e in exercises[:n_ex])
        if meta:
            h += 16 + 12
        return h

    title_pt, n_ex = 30, len(exercises)
    for size in (30, 26, 22, 19):
        title_pt = size
        if height(size, n_ex) + 18 <= budget:
            break
    while n_ex and height(title_pt, n_ex) + 18 > budget:
        n_ex -= 1
    gap = max(18, min(150, budget - height(title_pt, n_ex)))

    # ---- left column
    # (top padding is paragraph spacing, not a cell margin: a cell margin makes
    # Word paint the column in two pieces, which shows as a hairline in PDFs)
    left = inner.cell(0, 0)
    left.vertical_alignment = WD_CELL_VERTICAL_ALIGNMENT.TOP
    p = padded(left.paragraphs[0], before=Emu(pad_top).pt)
    p.add_run().add_picture(LOGO_INVERSE, width=Inches(2.0))

    eyebrow = 'HANDS-ON LAB' + (f'  |  {info["course"].upper()}' if info['course'] else '')
    p = padded(left.add_paragraph(), before=gap)
    _run(p, eyebrow, 8.5, BLUE_LIGHT, bold=True, font=SERIF, spacing=1.6)

    if info['label']:
        p = padded(left.add_paragraph(), before=4)
        _run(p, info['label'], 15, ICE, bold=True, font=SERIF)

    p = padded(left.add_paragraph(), before=6, line=1.12)
    _run(p, title, title_pt, WHITE, bold=True, font=SERIF)

    rule = padded(left.add_paragraph(), before=4)
    _bottom_rule(rule, XL_BLUE, 18)
    _run(rule, '', 4, WHITE)

    if summary:
        p = padded(left.add_paragraph(), before=18, line=1.15)
        _run(p, summary, 11, ICE)

    for i, (num, ex) in enumerate(numbered[:n_ex]):
        p = padded(left.add_paragraph(), before=12 if i == 0 else 5)
        pf = p.paragraph_format
        pf.left_indent = Emu(pad_l + Inches(0.38))
        pf.first_line_indent = Emu(-Inches(0.38))
        pf.tab_stops.add_tab_stop(Emu(pad_l + Inches(0.38)), WD_TAB_ALIGNMENT.LEFT)
        _run(p, f'{num:02d}', 10.5, XL_BLUE_RGB)
        _run(p, '\t' + ex, 10.5, WHITE)

    if meta:
        p = padded(left.add_paragraph(), before=16)
        for i, m in enumerate(meta):
            if i:
                _run(p, '   |   ', 8.5, SEPARATOR, font=SERIF)
            _run(p, m, 9, BLUE_LIGHT, bold=True, font=SERIF)

    # ---- bottom band: HELIX lockup + tagline
    foot = inner.cell(1, 0)
    foot.vertical_alignment = WD_CELL_VERTICAL_ALIGNMENT.TOP
    p = padded(foot.paragraphs[0], before=7)
    p.add_run().add_picture(LOCKUP_DARK, width=Inches(1.45))
    p = padded(foot.add_paragraph(), before=6)
    _run(p, TAGLINE, 12, ICE, font=SERIF)

    # ---- right column: the double-helix signature, centred, in its own cell
    right = table.cell(0, 1)
    right.vertical_alignment = WD_CELL_VERTICAL_ALIGNMENT.CENTER
    p = _tight(right.paragraphs[0])
    p.alignment = WD_PARAGRAPH_ALIGNMENT.CENTER
    p.add_run().add_picture(MOTIF, height=min(Inches(6.4), Emu(int(ph * 0.58))))

    # ---- the one paragraph after the table carries the section break itself,
    # at 1pt, so it fits on the page instead of spilling onto a blank page
    tail = doc.add_paragraph()
    _tight(tail)
    tail.paragraph_format.line_spacing_rule = WD_LINE_SPACING.EXACTLY
    tail.paragraph_format.line_spacing = Pt(1)
    pPr = tail._p.get_or_add_pPr()
    mark = OxmlElement('w:rPr')
    _set(mark, 'w:sz', **{'w:val': 2})
    _set(mark, 'w:szCs', **{'w:val': 2})
    pPr.append(mark)
    sect = deepcopy(doc.element.body.sectPr)
    t = OxmlElement('w:type')
    t.set(qn('w:val'), 'nextPage')
    sect.insert(0, t)
    pPr.append(sect)

    # ---- the table stops ~0.25in short of the page bottom (Word keeps room for
    # an empty footer line). Fill that strip with two floating colour bands that
    # match the columns; floating shapes take no room, so nothing reflows.
    from docx.oxml import parse_xml
    strip_top = Emu(outer_h - Inches(0.03))           # overlap the table edge slightly
    strip_h = Emu(ph - strip_top + Inches(0.05))      # run past the page edge
    for n, (x, w, fill) in enumerate(((0, left_w, DEEP_NAVY), (left_w, right_w, NAVY_MID))):
        tail._p.append(parse_xml(_BAND_XML.format(
            id=6900 + n, z=251650000 + n, x=int(x), y=int(strip_top), cx=int(w), cy=int(strip_h), fill=fill)))
    return doc


_BAND_XML = (
    '<w:r xmlns:w="http://schemas.openxmlformats.org/wordprocessingml/2006/main" '
    'xmlns:wp="http://schemas.openxmlformats.org/drawingml/2006/wordprocessingDrawing" '
    'xmlns:a="http://schemas.openxmlformats.org/drawingml/2006/main" '
    'xmlns:wps="http://schemas.microsoft.com/office/word/2010/wordprocessingShape">'
    '<w:rPr><w:noProof/><w:sz w:val="2"/></w:rPr><w:drawing>'
    '<wp:anchor distT="0" distB="0" distL="0" distR="0" simplePos="0" relativeHeight="{z}" behindDoc="1" '
    'locked="1" layoutInCell="0" allowOverlap="1">'
    '<wp:simplePos x="0" y="0"/>'
    '<wp:positionH relativeFrom="page"><wp:posOffset>{x}</wp:posOffset></wp:positionH>'
    '<wp:positionV relativeFrom="page"><wp:posOffset>{y}</wp:posOffset></wp:positionV>'
    '<wp:extent cx="{cx}" cy="{cy}"/><wp:effectExtent l="0" t="0" r="0" b="0"/><wp:wrapNone/>'
    '<wp:docPr id="{id}" name="Helix page band {id}" descr="HelixBrand"/><wp:cNvGraphicFramePr/>'
    '<a:graphic><a:graphicData uri="http://schemas.microsoft.com/office/word/2010/wordprocessingShape">'
    '<wps:wsp><wps:cNvSpPr/>'
    '<wps:spPr><a:xfrm><a:off x="0" y="0"/><a:ext cx="{cx}" cy="{cy}"/></a:xfrm>'
    '<a:prstGeom prst="rect"><a:avLst/></a:prstGeom>'
    '<a:solidFill><a:srgbClr val="{fill}"/></a:solidFill><a:ln><a:noFill/></a:ln></wps:spPr>'
    '<wps:bodyPr/></wps:wsp></a:graphicData></a:graphic></wp:anchor></w:drawing></w:r>')


def _restart_page_numbers(sectPr, start=1):
    """Give a section its own page numbering start, unless it already has one."""
    pg = sectPr.find(qn('w:pgNumType'))
    if pg is not None and pg.get(qn('w:start')) is not None:
        return
    if pg is None:
        pg = OxmlElement('w:pgNumType')
        after = ('w:cols', 'w:formProt', 'w:vAlign', 'w:noEndnote', 'w:titlePg',
                 'w:textDirection', 'w:bidi', 'w:rtlGutter', 'w:docGrid', 'w:printerSettings',
                 'w:sectPrChange')
        anchor = next((sectPr.find(qn(t)) for t in after if sectPr.find(qn(t)) is not None), None)
        if anchor is not None:
            anchor.addprevious(pg)
        else:
            sectPr.append(pg)
    pg.set(qn('w:start'), str(start))


def has_helix_cover(doc):
    return HELIX_MARKER in doc.element.body.xml[:20000]


def insert_helix_cover(doc, info):
    """Put the Helix lab feature page in front of `doc` and return the combined
    document. The existing content is left exactly as it is: the new page is its
    own section with no page border and no header/footer, every existing
    section's properties are restored after the insert, and the first existing
    section restarts page numbering at 1 so existing page numbers do not shift."""
    from docxcompose.composer import Composer

    if has_helix_cover(doc):
        return doc

    first = doc.sections[0]
    cover = build_cover_document(info, first.page_width or Inches(8.5), first.page_height or Inches(11))

    # docxcompose can re-add the first section's header/footer references when
    # inserting at index 0 (Word then draws that footer twice), so snapshot
    # every section's properties and restore them afterwards.
    original_sectPrs = [deepcopy(s._sectPr) for s in doc.sections]

    composer = Composer(doc)
    composer.insert(0, cover, remove_property_fields=False)
    merged = composer.doc

    if len(merged.sections) == len(original_sectPrs) + 1:
        for section, orig in zip(list(merged.sections)[1:], original_sectPrs):
            sp = section._sectPr
            for child in list(sp):
                sp.remove(child)
            for child in orig:
                sp.append(deepcopy(child))
    else:
        logger.warning("Helix page: unexpected section count after insert; section properties not restored")

    cover_sectPr = merged.sections[0]._sectPr
    for b in cover_sectPr.findall(qn('w:pgBorders')):
        cover_sectPr.remove(b)
    for ref in cover_sectPr.findall(qn('w:headerReference')) + cover_sectPr.findall(qn('w:footerReference')):
        cover_sectPr.remove(ref)

    if len(merged.sections) > 1:
        _restart_page_numbers(merged.sections[1]._sectPr, 1)

    logger.info("✓ Helix feature page inserted")
    return merged


# ==========================================================================
# 4. Helix header and footer on the lab pages
# ==========================================================================
LOGO_COLOR = os.path.join(ASSET_DIR, 'logo_color.png')   # black wordmark, for white pages
HAIRLINE = 'C9DAEE'
SLATE = RGBColor(0x47, 0x55, 0x69)
GREY = RGBColor(0x6B, 0x72, 0x80)
NAVY_TEXT = RGBColor(0x16, 0x27, 0x3F)
LOGO_RATIO = 1389 / 227          # logo_color.png width / height


def _pt(twips_attr):
    return int(twips_attr) / 20.0 if twips_attr is not None else None


def _border_inner_pt(sectPr, side, margin_pt):
    """How far from the page edge a page border's inner line sits (pt), or None
    if that side has no border. Header/footer content must stay inside it."""
    pg = sectPr.find(qn('w:pgBorders'))
    if pg is None:
        return None
    el = pg.find(qn(f'w:{side}'))
    if el is None or el.get(qn('w:val')) in (None, 'nil', 'none'):
        return None
    width = int(el.get(qn('w:sz'), '4')) / 8.0
    style = el.get(qn('w:val'))
    if style == 'triple':
        width *= 5            # three lines + two gaps
    elif style.startswith(('double', 'thinThick', 'thickThin')):
        width *= 3
    space = int(el.get(qn('w:space'), '0'))
    if pg.get(qn('w:offsetFrom')) == 'page':
        return space + width
    return margin_pt - space  # border measured from the text: it sits just outside the margin


def _rule(paragraph, side):
    pPr = paragraph._p.get_or_add_pPr()
    pbdr = OxmlElement('w:pBdr')
    b = OxmlElement(f'w:{side}')
    for k, v in (('w:val', 'single'), ('w:sz', '6'), ('w:space', '4'), ('w:color', HAIRLINE)):
        b.set(qn(k), v)
    pbdr.append(b)
    anchor = next((pPr.find(qn(t)) for t in ('w:shd', 'w:tabs', 'w:spacing', 'w:ind', 'w:jc')
                   if pPr.find(qn(t)) is not None), None)
    if anchor is not None:
        anchor.addprevious(pbdr)
    else:
        pPr.append(pbdr)


def _page_field(paragraph, size, color):
    run = _run(paragraph, '', size, color, bold=True, font=SERIF)
    for kind, text in (('begin', None), (None, 'PAGE'), ('separate', None), (None, '1'), ('end', None)):
        if kind:
            fc = OxmlElement('w:fldChar')
            fc.set(qn('w:fldCharType'), kind)
            run._r.append(fc)
        elif text == 'PAGE':
            it = OxmlElement('w:instrText')
            it.set(qn('xml:space'), 'preserve')
            it.text = ' PAGE '
            run._r.append(it)
        else:
            t = OxmlElement('w:t')
            t.text = text
            run._r.append(t)


_RPR_AFTER_COLOR = ('w:spacing', 'w:w', 'w:kern', 'w:position', 'w:sz', 'w:szCs', 'w:highlight', 'w:u',
                    'w:effect', 'w:bdr', 'w:shd', 'w:fitText', 'w:vertAlign', 'w:rtl', 'w:cs', 'w:em',
                    'w:lang', 'w:eastAsianLayout', 'w:specVanish', 'w:oMath')


def _hide_old_content(part_el):
    """Make an existing header/footer invisible WITHOUT changing its size, so the
    body area (which Word shrinks when a header/footer is taller than the margin)
    stays exactly the same. Text turns white, pictures fully transparent, rules
    and shading go. Watermarks (VML) stay visible; old floating pictures, which
    take no room, are removed so they cannot overlap the Helix header/footer."""
    for drawing in list(part_el.iter(qn('w:drawing'))):
        if drawing.find(qn('wp:anchor')) is not None:
            drawing.getparent().remove(drawing)
    for r in part_el.iter(qn('w:r')):
        if r.find(qn('w:pict')) is not None:
            continue
        rPr = r.find(qn('w:rPr'))
        if rPr is None:
            rPr = OxmlElement('w:rPr')
            r.insert(0, rPr)
        for tag in ('w:highlight', 'w:shd', 'w:bdr'):
            for el in rPr.findall(qn(tag)):
                rPr.remove(el)
        color = rPr.find(qn('w:color'))
        if color is None:
            color = OxmlElement('w:color')
            anchor = next((rPr.find(qn(t)) for t in _RPR_AFTER_COLOR if rPr.find(qn(t)) is not None), None)
            if anchor is not None:
                anchor.addprevious(color)
            else:
                rPr.append(color)
        for a in list(color.attrib):
            del color.attrib[a]
        color.set(qn('w:val'), 'FFFFFF')
    for blip in part_el.iter(qn('a:blip')):
        if blip.find(qn('a:alphaModFix')) is None:
            amf = OxmlElement('a:alphaModFix')
            amf.set('amt', '0')
            blip.insert(0, amf)
    for tag in ('w:pBdr', 'w:tblBorders', 'w:tcBorders'):
        for el in list(part_el.iter(qn(tag))):
            el.getparent().remove(el)
    for shd in list(part_el.iter(qn('w:shd'))):
        if shd.getparent().tag in (qn('w:pPr'), qn('w:tcPr'), qn('w:tblPr')):
            shd.getparent().remove(shd)


_TEXTBOX_XML = (
    '<w:r xmlns:w="http://schemas.openxmlformats.org/wordprocessingml/2006/main" '
    'xmlns:wp="http://schemas.openxmlformats.org/drawingml/2006/wordprocessingDrawing" '
    'xmlns:a="http://schemas.openxmlformats.org/drawingml/2006/main" '
    'xmlns:wps="http://schemas.microsoft.com/office/word/2010/wordprocessingShape">'
    '<w:rPr><w:noProof/></w:rPr><w:drawing>'
    '<wp:anchor distT="0" distB="0" distL="0" distR="0" simplePos="0" relativeHeight="{z}" behindDoc="0" '
    'locked="0" layoutInCell="1" allowOverlap="1">'
    '<wp:simplePos x="0" y="0"/>'
    '<wp:positionH relativeFrom="margin"><wp:posOffset>0</wp:posOffset></wp:positionH>'
    '<wp:positionV relativeFrom="page"><wp:posOffset>{top}</wp:posOffset></wp:positionV>'
    '<wp:extent cx="{cx}" cy="{cy}"/><wp:effectExtent l="0" t="0" r="0" b="0"/><wp:wrapNone/>'
    '<wp:docPr id="{id}" name="{name}" descr="' + HELIX_MARKER + '"/><wp:cNvGraphicFramePr/>'
    '<a:graphic><a:graphicData uri="http://schemas.microsoft.com/office/word/2010/wordprocessingShape">'
    '<wps:wsp><wps:cNvSpPr txBox="1"/>'
    '<wps:spPr><a:xfrm><a:off x="0" y="0"/><a:ext cx="{cx}" cy="{cy}"/></a:xfrm>'
    '<a:prstGeom prst="rect"><a:avLst/></a:prstGeom><a:noFill/><a:ln><a:noFill/></a:ln></wps:spPr>'
    '<wps:txbx><w:txbxContent/></wps:txbx>'
    '<wps:bodyPr rot="0" vert="horz" wrap="square" lIns="0" tIns="0" rIns="0" bIns="0" anchor="{va}" '
    'anchorCtr="0"><a:noAutofit/></wps:bodyPr>'
    '</wps:wsp></a:graphicData></a:graphic></wp:anchor></w:drawing></w:r>')


def _helix_line(part, which, label, width_pt, height_pt):
    """The Helix header/footer line as a paragraph (built in `part` so the logo's
    image relationship lands in that header/footer)."""
    from docx.text.paragraph import Paragraph
    para = Paragraph(OxmlElement('w:p'), part)
    pf = para.paragraph_format
    pf.space_before = Pt(0)
    pf.space_after = Pt(0)
    pf.line_spacing = 1.0
    pf.tab_stops.add_tab_stop(Pt(width_pt), WD_TAB_ALIGNMENT.RIGHT)
    if which == 'top':
        logo_h = max(8.0, min(16.5, height_pt - 6))
        para.add_run().add_picture(LOGO_COLOR, height=Pt(logo_h))
        _run(para, '\t', 8, GREY)
        _run(para, 'HELIX LABS', 7.5, XL_BLUE_RGB, bold=True, font=SERIF, spacing=1)
        if label:
            _run(para, '   |   ', 7.5, GREY, font=SERIF)
            _run(para, label, 7.5, SLATE, font=SERIF)
        _rule(para, 'bottom')
    else:
        _run(para, 'Helix', 8, NAVY_TEXT, bold=True, font=SERIF)
        _run(para, ' by XtremeLabs', 8, XL_BLUE_RGB, font=SERIF)
        _run(para, '   |   ', 7, GREY, font=SERIF)
        _run(para, TAGLINE, 6.5, GREY)
        _run(para, '\t', 8, GREY)
        _run(para, 'Page ', 8, NAVY_TEXT, bold=True, font=SERIF)
        _page_field(para, 8, NAVY_TEXT)
        _rule(para, 'top')
    return para._p


def apply_helix_header_footer(doc, info):
    """Helix header (XtremeLabs logo left; 'HELIX LABS | Lab 8.2.2' right; light
    rule under it) and footer ('Helix by XtremeLabs | Skills you build. Skills
    you prove.' left; 'Page N' right; light rule over it) on every section.

    The body never moves: the old header/footer is kept at its exact size but
    made invisible (watermark stays), and the Helix line is a floating text box
    in the free band between the page edge (or the inside of a page border)
    and the margin. Floating objects take no room, so the body area, line
    breaks and page breaks stay exactly as they were."""
    from docx.oxml import parse_xml
    label = info.get('label', '') if isinstance(info, dict) else ''
    box_id = 7000
    for idx, section in enumerate(doc.sections):
        sectPr = section._sectPr
        pgMar = sectPr.find(qn('w:pgMar'))
        if pgMar is None:
            continue
        top = _pt(pgMar.get(qn('w:top'))) or 72
        bottom = _pt(pgMar.get(qn('w:bottom'))) or 72
        left = _pt(pgMar.get(qn('w:left'))) or 72
        right = _pt(pgMar.get(qn('w:right'))) or 72
        hdist = _pt(pgMar.get(qn('w:header'))) or 36
        fdist = _pt(pgMar.get(qn('w:footer'))) or 36
        page_h = Emu(section.page_height).pt
        text_w = Emu(section.page_width).pt - left - right

        for part_name, which in (('header', 'top'), ('footer', 'bottom')):
            part = getattr(section, part_name)
            if idx > 0 and part.is_linked_to_previous:
                continue                          # shows the previous section's, already done
            if part.is_linked_to_previous:
                part.is_linked_to_previous = False    # first section: give it its own (one empty line)
            el = part._element
            if HELIX_MARKER in el.xml:
                continue
            _hide_old_content(el)
            if el.find(qn('w:p')) is None:
                el.append(OxmlElement('w:p'))
            host = el.find(qn('w:p'))

            margin = top if which == 'top' else bottom
            dist = hdist if which == 'top' else fdist
            inner = _border_inner_pt(sectPr, which, margin)
            edge = max(dist, (inner + 2) if inner is not None else 0)   # stay inside any page border
            box_h = max(10.0, min(22.0, margin - edge - 2))
            box_top = edge if which == 'top' else page_h - edge - box_h

            box_id += 1
            run = parse_xml(_TEXTBOX_XML.format(
                z=251659000 + box_id, top=int(Pt(box_top)), cx=int(Pt(text_w)), cy=int(Pt(box_h)),
                id=box_id, name=f'Helix {part_name}', va='b' if which == 'top' else 't'))
            run.find('.//' + qn('w:txbxContent')).append(_helix_line(part, which, label, text_w, box_h))
            host.append(run)
    logger.info("✓ Helix header and footer applied")
