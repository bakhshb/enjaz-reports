# /// script
# requires-python = ">=3.12"
# dependencies = ["openpyxl>=3.1", "python-pptx>=1.0.2", "lxml>=5.3", "pdfplumber>=0.11"]
# ///
"""Read the delivered weekly report and write the facts for the two Minister messages.

Every number and record comes from the delivered PPTX, never from the Excel or
PDF inputs, so the messages match what the Minister will see. The output is:

- ``<stem>.message-facts.json``: every fact both messages use.
- ``<stem>.short-message.draft.txt``: the short message with every point
  written; the digital challenge lines are ``[…]`` for the agent to rewrite.
- ``<stem>.long-message.draft.txt``: the long message with every fixed and
  counted part written; the parts marked ``[…]`` are rewritten by the agent
  (see references/minister-summary.md).

Both messages follow the structure the user set from his own two messages
(references/minister-golden.txt is the masked example of that shape).

``--check <message.txt>`` reads a finished message back and lists what still
needs the agent's hand: a bracket left in, a number that is not in the facts
file, a colloquial word, a machine-sounding phrase or a message that
breaks the skeleton.
"""
import argparse
import json
import re
import sys
from pathlib import Path

from pptx import Presentation

sys.path.insert(0, str(Path(__file__).resolve().parents[2]))
sys.path.insert(0, str(Path(__file__).resolve().parent))
from report_common import notices, pptx_helpers as helpers, wording
from validate_report import SPECS
from weekly_data import COVER_DATE_ID, task_source
from update_format import update_parts

# Number–noun agreement: (one, two, 3-10, 11+) for each noun, as the subject or a list item.
NOUNS = {
    'task': ('مهمة واحدة', 'مهمتان', 'مهام', 'مهمة'),
    'project': ('مشروع واحد', 'مشروعان', 'مشاريع', 'مشروعاً'),
    'transaction': ('معاملة واحدة', 'معاملتان', 'معاملات', 'معاملة'),
}
# The same noun after a verb that governs it («بلغ إجمالي المهام …»، «تم إنجاز …»): the dual is «مهمتين».
ACCUSATIVE_TWO = {'task': 'مهمتين', 'project': 'مشروعين', 'transaction': 'معاملتين'}
STATUS = {
    ('task', 'مكتملة'): ('مكتملة', 'مكتملتان', 'مكتملة', 'مكتملة'),
    ('task', 'متأخرة'): ('متأخرة', 'متأخرتان', 'متأخرة', 'متأخرة'),
    ('task', 'معلقة'): ('معلقة', 'معلقتان', 'معلقة', 'معلقة'),
    ('project', 'مكتملة'): ('مكتمل', 'مكتملان', 'مكتملة', 'مكتملاً'),
    ('project', 'متأخرة'): ('متأخر', 'متأخران', 'متأخرة', 'متأخراً'),
    ('project', 'لم تبدأ'): ('لم يبدأ', 'لم يبدآ', 'لم تبدأ', 'لم يبدأ'),
    ('transaction', 'مكتملة'): ('مكتملة', 'مكتملتان', 'مكتملة', 'مكتملة'),
    ('transaction', 'متأخرة'): ('متأخرة', 'متأخرتان', 'متأخرة', 'متأخرة'),
}
# «تسير وفق المخطط» agrees with the counted noun: (one, two, 3 and more).
RUNS = {'task': ('تسير', 'تسيران', 'تسير'), 'project': ('يسير', 'يسيران', 'تسير'),
        'transaction': ('تسير', 'تسيران', 'تسير')}
PLURALS = {'task': 'مهام', 'project': 'مشاريع', 'transaction': 'معاملات'}
LABELS = {'task': 'المهام', 'project': 'المشاريع', 'transaction': 'المعاملات'}
# The user's own sentence (5 December 2026), word for word.
DISCLAIMER = ('وتعكس هذه النسب مستوى التقدم في استكمال المتطلبات والأدلة ورفع الجاهزية، '
              'ولا تمثل نتائج التقييم النهائي للمؤشر.')
SALUTATION = 'السلام عليكم ورحمة الله وبركاته،'
MINISTER = 'معالي الوزير حفظه الله'
SHORT_CLOSING = 'مع التحية والتقدير'
LONG_CLOSING = 'وتفضلوا معاليكم بقبول خالص التحية والتقدير'
DIGITAL_LINE = 'مؤشر نضج التجربة الرقمية على المخطط'
PERSPECTIVES_LEAD = 'بلغت نسب الإنجاز في مناظير المؤشر:'
EMPTY = {
    'suhail_updates': 'لم يتضمن التقرير مستجدات لمشاريع سهيل.',
    'suhail_challenges': 'لم تُرصد أي تحديات ضمن تقرير مشاريع سهيل لهذا الأسبوع.',
    'digital_challenges': 'لم يتضمن التقرير تحديات قائمة.',
    'support': 'لم يتضمن التقرير طلبات دعم مرفوعة لمعاليكم.',
    'support_digital': 'لم يتضمن التقرير طلبات دعم مرفوعة لمعاليكم، إلا أن استكمال العمل على مؤشر نضج التجربة '
                       'الرقمية يتطلب ما يلي:',
}
ORDINALS = ('أولاً', 'ثانياً', 'ثالثاً', 'رابعاً', 'خامساً')
SECTION_TITLES = {'task': 'المهام المسندة', 'project': 'مشاريع سهيل', 'transaction': 'المعاملات',
                  'digital': 'مؤشر نضج التجربة الرقمية', 'support': 'الموضوعات التي تتطلب المتابعة والدعم'}


def _form(count):
    if count == 1:
        return 0
    if count == 2:
        return 1
    return 2 if 3 <= count % 100 <= 10 else 3


def counted(count, kind, status=None, accusative=False):
    """«مهمتان مكتملتان»، «15 مهمة على المخطط»، «7 مشاريع مكتملة» with the right agreement.

    `accusative` is for a noun a verb governs («بلغ إجمالي المهام مهمتين»، «تم إنجاز مهمتين»).
    """
    form = _form(count)
    noun = ACCUSATIVE_TWO[kind] if accusative and form == 1 else NOUNS[kind][form]
    text = noun if form < 2 else f'{count} {noun}'
    if status == 'على المخطط':
        return f'{text} على المخطط'
    if status == 'تسير':
        return f'{text} {RUNS[kind][min(form, 2)]} وفق المخطط'
    if status:
        adjective = STATUS[(kind, status)][form]
        if accusative and form == 1 and adjective.endswith('ان'):
            adjective = adjective[:-2] + 'ين'  # «متأخرتان» → «متأخرتين»; «لم يبدآ» stays
        return f'{text} {adjective}'
    return text


def _runs(count, kind):
    """«مهمة واحدة تسير وفق المخطط»، «مهمتان تسيران …»، «تسير 14 مهمة وفق المخطط»."""
    if count <= 2:
        return counted(count, kind, 'تسير')
    return f'تسير {counted(count, kind)} وفق المخطط'


def counts_sentence(kind, total, statuses):
    """The opening sentence of a section, in the user's style.

    `statuses` is a list of (status, value) with «مكتملة»، «على المخطط»، «متأخرة» and, for tasks, «معلقة»,
    for projects, «لم تبدأ». Only the non-zero counts are written; a zero is never stated.
    """
    if not total:
        return f'لم يتضمن التقرير {PLURALS[kind]}.' if kind != 'project' else 'لم يتضمن التقرير مشاريع لسهيل.'
    value = dict(statuses)
    label = LABELS[kind]
    head = f'بلغ إجمالي {label} {counted(total, kind, accusative=True)}'
    if kind == 'task':
        clauses = []
        if value.get('مكتملة'):
            clauses.append(f'تم إنجاز {counted(value["مكتملة"], kind, accusative=True)}')
        if value.get('على المخطط'):
            clauses.append(('فيما ' if clauses else '') + _runs(value['على المخطط'], kind))
        sentence_ = head + ''.join('، ' + c for c in clauses)
        late = [counted(value[s], kind, s, accusative=True) for s in ('متأخرة', 'معلقة') if value.get(s)]
        if late:
            sentence_ += '، و' + ' و'.join(late)
    else:
        parts = []
        if value.get('مكتملة'):
            parts.append(counted(value['مكتملة'], kind, 'مكتملة'))
        if value.get('على المخطط'):
            parts.append(counted(value['على المخطط'], kind, 'تسير'))
        for status in ('متأخرة', 'لم تبدأ'):
            if value.get(status):
                parts.append(counted(value[status], kind, status))
        sentence_ = head + ('، منها ' + ' و'.join(parts) if parts else '')
    return sentence_ + '.'


def sentence(text):
    """End a sentence with a full stop unless it already ends with punctuation."""
    text = text.strip()
    return text if not text or text[-1] in '.!؟:' else text + '.'


def _kpis(prs, label, ids):
    slide = helpers.find_slide_with_text(prs, label)
    return [int(helpers.shape_by_id(slide, sid).text.strip() or 0) for sid in ids]


def _rows(shape):
    """Table records keyed by header, in display order, whatever the column storage order."""
    table = shape.table
    headers = [c.text.strip() for c in table.rows[1].cells]
    return [{h: c.text.strip() for h, c in zip(headers, row.cells)} for row in list(table.rows)[2:]]


def _summary_tables(prs, titles, header):
    out = {title: [] for title in titles}
    for slide in prs.slides:
        for shape in helpers.tables(slide):
            title = helpers.table_title(shape)
            if title in out and header in [c.text.strip() for c in shape.table.rows[1].cells]:
                out[title].extend(_rows(shape))
    return out


def _flat(text):
    """One paragraph: drop the leading «تاريخ التحديث …» label and date, and join the update items."""
    lines = [value[date_end:].strip() for value, date_end, _ in update_parts(text)]
    return '، '.join(line.rstrip('.،') for line in lines if line)


def report_date(prs):
    return helpers.shape_by_id(prs.slides[0], COVER_DATE_ID).text.strip()


TITLES = {'التحديات': 'challenges', 'أبرز التحديثات': 'updates'}


def _summary_sections(slide, summary):
    """The updates and the challenges tables of the digital summary slide.

    A hand-edited deck may carry a «التحديات» table (its own table, or a title row inside or after the
    «أبرز التحديثات» one). Each is found by its title cell and read by its «المنظور» header.
    """
    found = {'updates': [], 'challenges': []}
    for shape in slide.shapes:
        if not shape.has_table:
            continue
        target, headers = ('updates' if shape._element is summary._element else None), None
        for number, row in enumerate(shape.table.rows):
            cells = [c.text.strip() for c in row.cells]
            filled = [c for c in cells if c]
            if len(set(filled)) == 1 and filled[0] in TITLES and 'المنظور' not in cells:
                target, headers = TITLES[filled[0]], None
                continue
            if target is None or not filled:
                continue
            if 'المنظور' in cells:
                headers = cells
                continue
            if number == 1 and headers is None and target == 'updates':
                headers = cells  # the approved table's header row
                continue
            if headers is None:
                continue
            record = dict(zip(headers, cells))
            perspective = record.get('المنظور', '')
            # The approved table has a «#» column: the text is the update or challenge column, never the number.
            text = next((v for h, v in record.items() if h not in ('المنظور', '#') and v), '')
            if text:
                found[target].append({'perspective': perspective, 'text': text})
    return found


def facts(path):
    prs = Presentation(path)
    labels = [spec[0] for spec in SPECS]
    tk = _kpis(prs, labels[0], SPECS[0][4])
    pk = _kpis(prs, labels[1], SPECS[1][4])
    xk = _kpis(prs, labels[2], SPECS[2][4])
    tasks = _summary_tables(prs, helpers.TASK_SUMMARY_TITLES, 'المهمة')
    suhail = _summary_tables(prs, helpers.SUHAIL_SUMMARY_TITLES, 'المشروع')
    sources = []
    for slide in prs.slides:
        for shape in helpers.detail_tables(slide, 'task'):
            source = task_source(helpers.table_title(shape))
            if source is not None and source not in sources:
                sources.append(source)
    result = {
        'date': report_date(prs),
        'task_sources': sources,
        'tasks': {'total': tk[0], 'completed': tk[1], 'on_plan': tk[2], 'delayed': tk[3], 'suspended': tk[4],
                  'tables': tasks},
        'suhail': {'total': pk[0], 'completed': pk[1], 'on_plan': pk[2], 'delayed': pk[3], 'not_started': pk[4],
                   'tables': suhail},
        'transactions': {'total': xk[0], 'completed': xk[1], 'on_plan': xk[2], 'delayed': xk[3]},
        'digital': None,
    }
    try:
        import digital_maturity as digital
        slide = digital.digital_slide(prs)
    except (ValueError, ImportError):
        return result
    metrics = {axis: helpers.shape_by_id(slide, ids[1]).text.strip() for axis, ids in digital.CARDS.items()}
    chart = helpers.shape_by_id(slide, digital.SECTOR_CHART_ID).chart
    names = [str(c) for c in chart.plots[0].categories]
    series = {str(s.name): list(s.values) for s in chart.plots[0].series}
    notes = digital.note_boxes(slide)
    sectors = []
    for index, name in enumerate(names):
        values = {axis: series[label][index] for axis, label in zip(digital.AXES, digital.LABELS)}
        sectors.append({'name': name, 'note': notes.get(digital.NOTE_BOX.format(index + 1)),
                        'metrics': {a: (round(v * 100) if v is not None else None) for a, v in values.items()}})
    summary = digital.summary_table_shape(slide)
    sections = _summary_sections(slide, summary)
    details, sector_rows = {}, {}
    for detail in map(digital._DetailSlide, digital.detail_slides(prs)):
        entry = details.setdefault(detail.base, {'headings': [], 'updates': [], 'rows': {}})
        rows = sector_rows.setdefault(detail.base, {'cards': {axis: detail.card(axis) for axis in digital.AXES},
                                                    'rows': []})['rows']
        for row in detail.rows:
            if digital.is_continuation(row):
                continue
            rows.append(row)
            if digital.is_heading(row):
                entry['headings'].append(row[0])
        for table in detail.notes:
            # Digital challenges come only from the summary slide's «التحديات» table, never from a sector.
            if digital.NOTE_KEYS[table.cell(0, 0).text.strip()] == 'updates':
                entry['updates'].extend(digital._plain(r.cells[1].text).strip() for r in list(table.rows)[2:])
    # Requirement rows by perspective, with the same perspective the slides give each row.
    for title, sector in sector_rows.items():
        for index, axis in digital.row_axes(sector).items():
            row = sector['rows'][index]
            if axis and not digital.is_heading(row):
                basis, achievement, task, _code = row
                details[title]['rows'].setdefault(axis, []).append(
                    {'task': task, 'achievement': achievement, 'basis': basis})
    result['digital'] = {
        'metrics': metrics, 'labels': dict(zip(digital.AXES, digital.LABELS)), 'sectors': sectors,
        'summary_updates': sections['updates'],
        'summary_challenges': sections['challenges'],
        'sectors_detail': details,
    }
    return result


def summary_challenges(data):
    """The digital challenges: only the summary slide's «التحديات» table, in its order."""
    return (data['digital'] or {}).get('summary_challenges', [])


def short_challenges(data):
    """The challenge lines of the short message's digital point, as draft lines «[<perspective>: <full text>]»."""
    return [f'[{c["perspective"]}: {c["text"]}]' for c in summary_challenges(data)]


def _with_late(base, parts):
    """«<base>، مع وجود <…>.» where `parts` is a list of (count, singular, plural) late phrases."""
    return base + '، مع وجود ' + ' و'.join(one if n == 1 else many for n, one, many in parts) + '.'


def short_message(data):
    """The short message as a draft: every point is written, the challenge lines are «[…]» for the agent."""
    t, p, x = data['tasks'], data['suhail'], data['transactions']
    sources = ' و'.join(data['task_sources']) or 'الجهات المسندة'
    if not (t['delayed'] or t['suspended']):
        tasks = f'جميع المهام المسندة من {sources} على المخطط.'
    else:
        late = [(v, f'مهمة {w}', f'مهام {w}') for w, v in (('متأخرة', t['delayed']), ('معلقة', t['suspended'])) if v]
        if len(late) == 2:  # one shared noun: «مهام متأخرة ومعلقة»
            noun = 'مهمة' if t['delayed'] == t['suspended'] == 1 else 'مهام'
            late = [(2 if noun == 'مهام' else 1, f'{noun} متأخرة ومعلقة', f'{noun} متأخرة ومعلقة')]
        tasks = _with_late(f'المهام المسندة من {sources} على المخطط', late)
    transactions = ('المعاملات على المخطط.' if not x['delayed']
                    else _with_late('المعاملات على المخطط',
                                    [(x['delayed'], 'معاملة متأخرة', 'معاملات متأخرة')]))
    if not (p['delayed'] or p['not_started']):
        suhail = 'مشاريع سهيل على المخطط.'
    else:
        late = [(v, one, many) for v, one, many in ((p['delayed'], 'مشروع متأخر', 'مشاريع متأخرة'),
                                                    (p['not_started'], 'مشروع لم يبدأ', 'مشاريع لم تبدأ')) if v]
        suhail = _with_late('مشاريع سهيل على المخطط', late)
    lines = [MINISTER, f'- {tasks}', f'- {transactions}', f'- {suhail}']
    if data['digital']:
        challenges = short_challenges(data)
        lines.append(f'- {DIGITAL_LINE} مع وجود تحديات' if challenges else f'- {DIGITAL_LINE}.')
        lines += challenges
    lines += ['', SHORT_CLOSING]
    return '\n'.join(lines) + '\n'


def section_headings(data):
    """The long message's section headings in order; the draft and the check both read this one list."""
    keys = ['task', 'project', 'transaction'] + (['digital'] if data['digital'] else []) + ['support']
    return [f'{ordinal}: {SECTION_TITLES[key]}' for ordinal, key in zip(ORDINALS, keys)]


def long_draft(data):
    t, p, x, digital = data['tasks'], data['suhail'], data['transactions'], data['digital']
    parts = 'مستجدات المهام المسندة، ومشاريع سهيل، والمعاملات' + ('، ومؤشر نضج التجربة الرقمية' if digital else '')
    headings = iter(section_headings(data))
    out = [SALUTATION, '',
           f'أرفع لمعاليكم ملخص تقرير الإنجاز الأسبوعي المحدث بتاريخ {data["date"]}م، والمتضمن {parts}، '
           'وذلك على النحو الآتي:', '']
    out += [next(headings),
            counts_sentence('task', t['total'], [('مكتملة', t['completed']), ('على المخطط', t['on_plan']),
                                                 ('متأخرة', t['delayed']), ('معلقة', t['suspended'])])]
    for title, label in (('المهام المكتملة', 'المهام المنجزة'), ('المهام المتأخرة', 'المهام المتأخرة'),
                         ('المهام المعلقة', 'المهام المعلقة')):
        rows = t['tables'][title]
        if not rows:
            continue  # no rows, no heading: the counts sentence already says what there is
        out.append(f'{label}:')
        for row in rows:
            note = _flat(row.get('ملاحظات', row.get('التحديث', '')))
            out.append(f'[{row["القطاع"]}: {row["المهمة"].strip().rstrip(".")}' + (f'؛ {note}' if note else '') + ']')
    out += ['', next(headings),
            counts_sentence('project', p['total'], [('مكتملة', p['completed']), ('على المخطط', p['on_plan']),
                                                    ('متأخرة', p['delayed']), ('لم تبدأ', p['not_started'])])]
    updates = p['tables']['أبرز التحديثات']
    out.append('أبرز المستجدات:')
    out += [f'{row["المشروع"]}: [{_flat(row["التحديث"])}]' for row in updates] or [EMPTY['suhail_updates']]
    late = p['tables']['المشاريع المتأخرة']
    if late:
        out.append('المشاريع المتأخرة:')
        out += [f'{row["المشروع"]}: [{_flat(row["ملاحظات"])}]' for row in late]
    challenges = p['tables']['التحديات']
    if challenges:
        out.append('أبرز التحديات:')
        out += [f'{row["المشروع"]}: [{_flat(row["التحدي"])}]' for row in challenges]
    else:
        out.append(EMPTY['suhail_challenges'])
    out += ['', next(headings),
            counts_sentence('transaction', x['total'], [('مكتملة', x['completed']), ('على المخطط', x['on_plan']),
                                                        ('متأخرة', x['delayed'])]), '']
    if digital:
        labels, metrics = digital['labels'], digital['metrics']
        out += [next(headings), PERSPECTIVES_LEAD] + [f'{labels[a]}: {metrics[a]}.' for a in labels]
        out += [DISCLAIMER, 'أبرز المستجدات:']
        out += [f'{label}: [المستجدات ونسب الجهات إن لزم]' for label in labels.values()]
        out.append('أبرز التحديات القائمة:')
        out += short_challenges(data) or [EMPTY['digital_challenges']]
        out.append('')
    out.append(next(headings))
    support = t['tables']['طلبات الدعم']
    if support:
        out += [f'{r["المهمة"]} ({r["القطاع"]}): {r["طلب الدعم"]}' for r in support]
    elif digital and summary_challenges(data):
        out += [EMPTY['support_digital'], '[المطلوب سطراً سطراً من تحديات التقرير، أو احذف الجملة الثانية]']
    else:
        out.append(EMPTY['support'])
    out += ['', LONG_CLOSING]
    return '\n'.join(out) + '\n'


NUMBER = re.compile(r'\d+(?:[.,]\d+)?')
ARABIC_DIGITS = str.maketrans('٠١٢٣٤٥٦٧٨٩', '0123456789')
LIST_NUMBER = re.compile(r'^\s*\d+[.)]\s')


def structure_findings(lines, data):
    """Whether a finished message keeps the skeleton of the user's own message (short or long)."""
    findings = []
    nonblank = [line for line in lines if line.strip()]
    if not nonblank:
        return ['الرسالة فارغة.']
    if nonblank[0].strip() == MINISTER:
        if lines[-1:] and not lines[-1].strip():
            lines = lines[:-1]
        if not lines or lines[-1].strip() != SHORT_CLOSING:
            findings.append(f'الرسالة القصيرة تنتهي بسطر «{SHORT_CLOSING}».')
        elif len(lines) < 2 or lines[-2].strip():
            findings.append(f'يلزم سطر فارغ قبل «{SHORT_CLOSING}».')
        points = [line for line in nonblank[1:4]]
        if len(points) < 3 or any(not line.startswith('- ') for line in points):
            findings.append('النقاط الثلاث الأولى في الرسالة القصيرة تبدأ بـ «- ».')
        return findings
    if nonblank[0].strip() != SALUTATION:
        findings.append(f'الرسالة الطويلة تبدأ بسطر «{SALUTATION}»، والرسالة القصيرة تبدأ بسطر «{MINISTER}».')
    present = [line.strip() for line in lines]
    position = -1
    for heading in section_headings(data):
        if heading not in present:
            findings.append(f'عنوان القسم «{heading}» غير موجود كما هو.')
        else:
            index = present.index(heading)
            if index < position:
                findings.append(f'عنوان القسم «{heading}» ليس في ترتيبه.')
            position = max(position, index)
    if data['digital'] and DISCLAIMER not in present:
        findings.append('جملة «وتعكس هذه النسب …» غير موجودة كما هي.')
    if nonblank[-1].strip() != LONG_CLOSING:
        findings.append(f'الرسالة الطويلة تنتهي بسطر «{LONG_CLOSING}» دون نقطة.')
    for number, line in enumerate(lines, 1):
        if line.lstrip().startswith('-') or LIST_NUMBER.match(line.translate(ARABIC_DIGITS)):
            findings.append(f'السطر {number}: الرسالة الطويلة بلا نقاط «-» ولا ترقيم «1.»؛ اكتب كل بند في سطر.')
    return findings


def _values(data):
    """Every text value in the facts (not the keys), for the Latin-word allowance."""
    if isinstance(data, dict):
        for value in data.values():
            yield from _values(value)
    elif isinstance(data, list):
        for value in data:
            yield from _values(value)
    elif isinstance(data, str):
        yield data


ZERO_COUNT = re.compile(r'(?<![\d.,/٠-٩A-Za-z])[0٠](?![\d.,%٠-٩A-Za-z])')
ZERO_PHRASE = re.compile(r'(?:دون وجود|لا توجد)\s+(?:\S+\s+){0,3}?(?:متأخر|معلق|لم تبدأ|منجز)')
SHORT_DIGITAL = '- ' + DIGITAL_LINE


def _challenge_lines(lines, data):
    """(line number, text) of the challenge lines of a short or a long message, up to the blank line."""
    for index, line in enumerate(lines):
        if line.strip().startswith(SHORT_DIGITAL) or line.strip() == 'أبرز التحديات القائمة:':
            block = []
            for number, text in enumerate(lines[index + 1:], index + 2):
                if not text.strip():
                    break
                block.append((number, text))
            return block
    return []


def length_findings(lines, data):
    """A challenge line must keep the meaning of its source row: at least 60% of the source's words."""
    sources = [c['text'] for c in summary_challenges(data)]
    block = _challenge_lines(lines, data)
    if not sources or len(block) != len(sources):
        return []
    findings = []
    for (number, line), source in zip(block, sources):
        described = line.split(':', 1)[1] if ':' in line else line
        if len(described.split()) < 0.6 * len(source.split()):
            findings.append(f'السطر {number}: التحدي مختصر؛ اكتبه كاملاً بمعناه.')
    return findings


def check_message(text, data):
    """What a finished message still needs, as a list of Arabic findings (empty when it is ready).

    A bracket or «…» left from the draft, a number that is not in the facts file, a colloquial word, a
    machine-sounding phrase, markup, a Latin word that the report does not itself use, and a message that
    does not keep the skeleton of the user's own. The user's fixed disclaimer sentence is not reviewed.
    """
    findings = structure_findings(text.splitlines(), data) + length_findings(text.splitlines(), data)
    facts_text = json.dumps(data, ensure_ascii=False)
    report_latin = {w.lower() for w in re.findall(r'[A-Za-z][A-Za-z0-9.]*[A-Za-z0-9]|[A-Za-z]', ' '.join(_values(data)))}
    known = set(NUMBER.findall(facts_text.translate(ARABIC_DIGITS)))
    for number, line in enumerate(text.splitlines(), 1):
        where = f'السطر {number}'
        if '[' in line or ']' in line or '…' in line:
            findings.append(f'{where}: بقي فيه جزء من المسودة بين قوسين أو «…»؛ اكتبه من ملف الحقائق أو احذفه.')
        body = LIST_NUMBER.sub('', line.translate(ARABIC_DIGITS))
        if ZERO_COUNT.search(line) or ZERO_PHRASE.search(line):
            findings.append(f'{where}: لا يُذكر العدد الصفري؛ اكتب الأعداد غير الصفرية فقط.')
        for value in NUMBER.findall(body):
            if value not in known and value.replace(',', '.') not in known:
                findings.append(f'{where}: الرقم {value} غير موجود في ملف الحقائق؛ لا تضف رقما ليس في التقرير.')
        findings += wording.review(line.replace(DISCLAIMER, ''), where)
        latin = [w for w in (w.rstrip('._-') for w in wording.latin_words(line)) if w.lower() not in report_latin]
        if latin:
            findings.append(f'{where}: كلمات بحروف لاتينية ليست في التقرير ({"، ".join(latin)})؛ اكتبها بحروف عربية أو احذفها.')
    return findings


def main(argv=None):
    parser = argparse.ArgumentParser(description=__doc__)
    parser.add_argument('--report', required=True, help='The delivered weekly report (PPTX)')
    parser.add_argument('--output-dir', help='Defaults to the report folder')
    parser.add_argument('--check', action='append', default=[], metavar='MESSAGE.txt',
                        help='Check a finished message against the report instead of writing the drafts')
    args = parser.parse_args(argv)
    report = Path(args.report)
    data = facts(report)
    if args.check:
        total = 0
        for path in args.check:
            findings = check_message(Path(path).read_text(encoding='utf-8-sig'), data)
            total += len(findings)
            print(f'{path}: ' + ('جاهزة' if not findings else f'{len(findings)} ملاحظة'))
            for finding in findings:
                print('  ' + finding)
        return 1 if total else 0
    folder = Path(args.output_dir) if args.output_dir else report.parent
    folder.mkdir(parents=True, exist_ok=True)
    stem = report.stem
    (folder / f'{stem}.message-facts.json').write_text(json.dumps(data, ensure_ascii=False, indent=1), encoding='utf-8')
    short = folder / f'{stem}.short-message.draft.txt'
    short.write_text(short_message(data), encoding='utf-8')
    (folder / f'{stem}.long-message.draft.txt').write_text(long_draft(data), encoding='utf-8')
    notices.save(folder / f'{stem}.message-facts.json')
    print(short)
    print(folder / f'{stem}.long-message.draft.txt')
    return 0


if __name__ == '__main__':
    raise SystemExit(main())
