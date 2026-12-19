# /// script
# requires-python = ">=3.12"
# dependencies = ["python-pptx>=1.0.2", "lxml>=5.3", "pdfplumber>=0.11"]
# ///
"""Export RTL PowerPoint tables through LibreOffice without changing the source."""
import argparse
import functools
from pathlib import Path
import shutil
import subprocess
import sys
import tempfile

from pptx import Presentation

sys.path.insert(0, str(Path(__file__).resolve().parents[1]))
from report_common.table_typography import (all_tables, reverse_table_columns, DEFAULT_INSET, TABLE_PT,
                                            line_spacing, set_font, set_line_spacing)
from report_common.status_styles import publish


@functools.lru_cache(maxsize=None)
def abar_installed():
    """True when LibreOffice can find the template font; without it widths and row heights are wrong."""
    try:
        fonts = subprocess.run(['fc-list', ':family'], capture_output=True, text=True, timeout=30).stdout
    except (OSError, subprocess.SubprocessError):
        return False
    return 'abar mid' in fonts.lower()


A = '{http://schemas.openxmlformats.org/drawingml/2006/main}'
# PowerPoint puts the baseline of a line with a fixed spacing at this share of the spacing from the line's top.
FIXED_BASELINE = 0.8


def _measure_descent(executable):
    """Render one 11 pt cell with its fixed line spacing and read where its first baseline falls."""
    import pdfplumber
    from pptx.util import Emu
    size = TABLE_PT
    prs = Presentation()
    slide = prs.slides.add_slide(prs.slide_layouts[6])
    shape = slide.shapes.add_table(1, 1, Emu(914400), Emu(914400), Emu(3000000), Emu(1500000))
    cell = shape.table.cell(0, 0)
    cell.margin_top = cell.margin_bottom = cell.margin_left = cell.margin_right = 0
    cell._tc.get_or_add_tcPr().set('anchor', 't')
    paragraph = cell.text_frame.paragraphs[0]
    run = paragraph.add_run()
    run.text = 'ععع'
    run.font.size = Emu(size * 12700)
    set_font(run._r.get_or_add_rPr())  # Latin, East Asian and Arabic slots: the sample text is Arabic
    set_line_spacing(paragraph._p, size)
    spacing = line_spacing(size) / 100
    with tempfile.TemporaryDirectory(prefix='.baseline-') as temporary:
        deck = Path(temporary) / 'calibrate.pptx'
        prs.save(deck)
        pdf = export_pdf(deck, Path(temporary) / 'calibrate.pdf', soffice=executable, preview=False)
        with pdfplumber.open(pdf) as document:
            page = document.pages[0]
            baselines = [page.height - c['matrix'][5] for c in page.chars if c['text'].strip()]
    if not baselines:
        raise RuntimeError('no text in the calibration render')
    return (spacing - (min(baselines) - 72)) / size


_descent = {}


def libreoffice_descent(soffice=None):
    """Where the installed LibreOffice puts the first baseline of a fixed-spacing line, as `spacing - descent x size`.

    The descent depends on the version (0.7 in 25.2, 0.2 in 26.8), so it is
    measured once per process with a one-cell render. None without soffice or the Abar font, or when the render
    fails: the preview then moves nothing, and a failure is reported on stderr.
    """
    executable = soffice or shutil.which('soffice')
    if not executable or not abar_installed():  # a substitute font would give a wrong value
        return None
    if executable not in _descent:
        try:
            _descent[executable] = round(_measure_descent(executable), 3)
        except Exception as error:  # tried once per process: export_pdf asks for every table
            print(f'WARNING: could not measure where LibreOffice draws table text ({error}); the preview is not shifted.',
                  file=sys.stderr)
            _descent[executable] = None
    return _descent[executable]


def lower_fixed_spacing_text(table):
    """Move the text of `table` down in a disposable copy, to where PowerPoint draws it.

    The tables carry a fixed line spacing of 1.2 times the font size.
    PowerPoint puts the baseline of such a line at 0.8 of the spacing from its
    top; LibreOffice puts it at `spacing - descent x size`, where the descent
    depends on its version (0.7 in 25.2, 0.2 in 26.8) and is measured once by
    `libreoffice_descent` (nothing moves when it cannot be measured). The difference is added to the top cell margin and
    taken from the bottom one, so the row heights and the text block's height
    stay as they are. A negative difference is left alone (under 0.5 pt).
    Preview only: the measure step reads baseline distances, which are the same
    with or without it.
    """
    descent = libreoffice_descent()
    if descent is None:
        return
    for tc in table._tbl.iter(A + 'tc'):
        shifts = []
        for paragraph in tc.iter(A + 'p'):
            exact = paragraph.find(A + 'pPr/' + A + 'lnSpc/' + A + 'spcPts')
            sizes = [int(node.get('sz')) for node in paragraph.iter(A + 'rPr', A + 'endParaRPr') if node.get('sz')]
            if exact is None or not sizes:
                continue
            spacing, size = int(exact.get('val')) / 100, max(sizes) / 100
            shifts.append(FIXED_BASELINE * spacing - (spacing - descent * size))
        shift = round(max(shifts, default=0) * 12700)
        if shift <= 0:
            continue
        props = tc.find(A + 'tcPr')
        if props is None:
            props = tc.makeelement(A + 'tcPr', {})
            tc.append(props)
        top, bottom = int(props.get('marT', DEFAULT_INSET)), int(props.get('marB', DEFAULT_INSET))
        anchor = props.get('anchor', 't')
        taken = min(bottom, shift)
        if anchor == 'ctr':
            # Centred text moves by half the difference of the two margins.
            props.set('marT', str(top + 2 * shift - taken))
            props.set('marB', str(bottom - taken))
        elif anchor == 'b':
            props.set('marB', str(bottom - taken))
        else:
            props.set('marT', str(top + shift))
            props.set('marB', str(bottom - taken))


def export_pdf(report, output, soffice=None, preview=True):
    """Render `report` to PDF through LibreOffice.

    With ``preview`` (default) table text is drawn where PowerPoint puts it
    (see `lower_fixed_spacing_text`); the measure step passes False and reads
    LibreOffice's own placement.
    """
    report, output = Path(report).resolve(), Path(output).resolve()
    if output == report or (output.exists() and output.samefile(report)):
        raise ValueError('PDF output must not overwrite the source PowerPoint')
    executable = soffice or shutil.which('soffice')
    if not executable:
        raise RuntimeError('LibreOffice is required for PDF rendering')
    output.parent.mkdir(parents=True, exist_ok=True)
    with tempfile.TemporaryDirectory(prefix='.report-pdf-', dir=output.parent) as temporary:
        root = Path(temporary)
        prs = Presentation(report)
        for table in all_tables(prs):
            if table._tbl.tblPr.get('rtl') in ('1', 'true'):
                # LibreOffice ignores DrawingML RTL table layout. Materialize its
                # visual order in a disposable LTR copy; keep the editable source RTL.
                reverse_table_columns(table)
                table._tbl.tblPr.set('rtl', '0')
            if preview:
                lower_fixed_spacing_text(table)
        candidate = root / 'report.pptx'
        prs.save(candidate)
        result = subprocess.run([executable, '-env:UserInstallation=' + (root / 'profile').as_uri(),
                                 '--headless', '--convert-to', 'pdf:impress_pdf_Export',
                                 '--outdir', str(root), str(candidate)],
                                capture_output=True, text=True, timeout=300)
        rendered = root / 'report.pdf'
        if result.returncode or not rendered.exists():
            raise RuntimeError('PDF export failed: ' + result.stdout + result.stderr)
        publish(rendered, output)
    return output


if __name__ == '__main__':
    parser = argparse.ArgumentParser(description=__doc__)
    parser.add_argument('--report', required=True)
    parser.add_argument('--output', required=True)
    args = parser.parse_args()
    if not abar_installed():
        print('WARNING: the Abar Mid font is not installed for LibreOffice. The PDF uses substitute '
              'fonts with different widths, so table rows can look clipped or overlapping although '
              'they fit in PowerPoint with Abar. Install Abar before judging row heights or fonts.',
              file=sys.stderr)
    print(export_pdf(args.report, args.output))
