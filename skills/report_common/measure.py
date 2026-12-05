"""Measure the height each table row's text really needs, through LibreOffice.

LibreOffice draws a PowerPoint table row at exactly its declared height and lets
longer text overflow; it never grows the row. Reading row borders back from a
render therefore only echoes the declared heights. Instead, every measured row
is copied into its own one-row table on a probe slide, made taller than any
text it could hold and anchored to the top. The text block is then the distance
between the first and the last baseline plus one line spacing (the rows carry a
fixed spacing, `a:spcPts`), between the top and bottom cell insets. Baselines
are read, never glyph bottoms: where LibreOffice puts the first baseline inside
the first line changed between versions (spacing - 0.7 x size in 25.2, spacing
- 0.2 x size in 26.8), the distance between baselines did not.
"""
from copy import deepcopy
from pathlib import Path
import sys
import tempfile

from pptx import Presentation

sys.path.insert(0, str(Path(__file__).resolve().parents[1]))
from report_common.render import export_pdf
from report_common.pptx_helpers import add_slide
from report_common.table_typography import DEFAULT_INSET, TABLE_PT, line_spacing

EMU = 914400
A = 'http://schemas.openxmlformats.org/drawingml/2006/main'
PROBE_TOP = int(0.25 * EMU)  # the probe row starts here, anchored to the top
MIN_ROW = int(0.22 * EMU)  # one 11 pt line with insets


def _q(tag):
    return '{%s}%s' % (A, tag)


def _row_text(tr):
    return '\n'.join(''.join(t.text or '' for t in p.iter(_q('t')))
                     for tc in tr.findall(_q('tc')) for p in tc.iter(_q('p'))).strip()


def _inset(tr, name):
    """Largest margin (marT or marB) among the row's cells."""
    best = 0
    for tc in tr.findall(_q('tc')):
        pr = tc.find(_q('tcPr'))
        best = max(best, int(pr.get(name, DEFAULT_INSET)) if pr is not None else DEFAULT_INSET)
    return best


def _spacing(tr):
    """The row's fixed line spacing in EMU: the largest `a:spcPts`, else the builders' spacing for the largest font size."""
    points = [int(n.get('val')) / 100 for line in tr.iter(_q('lnSpc')) for n in line.iter(_q('spcPts'))]  # not spcBef/spcAft
    if not points:
        sizes = [int(n.get('sz')) / 100 for n in tr.iter(_q('rPr'), _q('endParaRPr')) if n.get('sz')]
        points = [line_spacing(max(sizes, default=TABLE_PT)) / 100]
    return int(max(points) * 12700)


def _anchor_top(tr):
    for tc in tr.findall(_q('tc')):
        pr = tc.find(_q('tcPr'))
        if pr is None:
            pr = tc.makeelement(_q('tcPr'), {})
            tc.append(pr)
        pr.set('anchor', 't')


def measure_rows(report, targets, padding=0.06):
    """Return {(slide_index, shape_id, row_index): needed height in EMU}.

    ``targets`` is an iterable of (slide_index, shape_id, row_indices). Rows
    without text are skipped (the caller keeps their declared height).
    ``padding`` (inches) is added to every measured row as a safety margin for
    renderer differences (glyph descent below the font box, PowerPoint vs
    LibreOffice line breaks)."""
    source = Presentation(report)
    probe = Presentation(report)
    layout = probe.slides[0].slide_layout
    jobs = []
    for slide_index, shape_id, rows in targets:
        frame = next(sh for sh in source.slides[slide_index].shapes if sh.shape_id == shape_id)
        trs = frame._element.find('.//' + _q('tbl')).findall(_q('tr'))
        for row_index in rows:
            tr = trs[row_index]
            if not _row_text(tr):
                continue
            slide = add_slide(probe, layout)
            for sh in list(slide.shapes):
                sh._element.getparent().remove(sh._element)
            element = deepcopy(frame._element)
            tbl = element.find('.//' + _q('tbl'))
            for k, other in enumerate(tbl.findall(_q('tr'))):
                if k != row_index:
                    tbl.remove(other)
            kept = tbl.find(_q('tr'))
            tall = probe.slide_height - 2 * PROBE_TOP
            kept.set('h', str(tall))
            _anchor_top(kept)
            # A merged-from-above cell would hide its text once alone.
            for tc in kept.findall(_q('tc')):
                for attr in ('vMerge', 'rowSpan'):
                    tc.attrib.pop(attr, None)
            slide.shapes._spTree.append(element)
            shape = slide.shapes[-1]
            shape.top = PROBE_TOP
            shape.height = tall
            jobs.append(((slide_index, shape_id, row_index), len(probe.slides) - 1,
                         shape.left, shape.left + shape.width, _inset(kept, 'marT'),
                         _inset(kept, 'marB'), _spacing(kept)))
    if not jobs:
        return {}
    # Original slides stay in the probe deck: layout nav links still reference
    # them, so dropping them would leave parts whose names collide on save.
    import pdfplumber
    result = {}
    with tempfile.TemporaryDirectory(prefix='measure-') as temporary:
        root = Path(temporary)
        probe.save(root / 'probe.pptx')
        # LibreOffice's own text placement; the preview shift is not needed for baseline distances.
        pdf_path = export_pdf(root / 'probe.pptx', root / 'probe.pdf', preview=False)
        with pdfplumber.open(pdf_path) as pdf:
            for key, page_index, left, right, top_inset, bottom_inset, spacing in jobs:
                page = pdf.pages[page_index]
                x0, x1 = left / EMU * 72 - 2, right / EMU * 72 + 2
                chars = [c for c in page.chars if c['x1'] >= x0 and c['x0'] <= x1
                         and c['text'].strip()]
                if not chars:
                    continue
                baselines = [page.height - c['matrix'][5] for c in chars]
                span = int((max(baselines) - min(baselines)) / 72 * EMU)
                needed = top_inset + span + spacing + bottom_inset + int(padding * EMU)
                result[key] = max(MIN_ROW, needed)
    return result
