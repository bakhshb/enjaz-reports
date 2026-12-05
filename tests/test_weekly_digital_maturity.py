"""Digital weekly model re-flows the landscape PDF per sector and rejects unsafe inputs."""
import hashlib
import json
import re
import sys
import tempfile
import unittest
from pathlib import Path

from pptx import Presentation

ROOT = Path(__file__).resolve().parents[1]
sys.path.insert(0, str(ROOT / 'skills/weekly-consolidated-report/scripts'))
import digital_maturity as digital
import build_report as weekly_build
from weekly_artwork import prepare_navigation, DIGITAL_DETAIL_LABEL
from pptx.oxml.ns import qn
from report_common.table_typography import all_tables


def sector_of(slide):
    """Sector title of a digital detail slide, without its output «(k/n)» suffix."""
    return digital.split_title(digital._detail_table(slide).cell(0, 0).text)[0]


def slides_for(prs, title):
    return [slide for slide in digital.detail_slides(prs) if sector_of(slide) == title]


def long_sector_rows(sector, times=3):
    """One perspective heading followed by the sector's body rows repeated and renumbered."""
    body = [row for row in sector['rows'] if not digital.is_heading(row)]
    return [['تجربة المستخدم: 15%', '', '', '']] + [[row[0], row[1], row[2], f'X-{i:02d}'] for i, row in enumerate(body * times, 1)]


def assert_plain_notices(case, messages, allowed=(), dashes=True):
    """Shared by the notice tests: a notice written for the user has no Latin letter (outside `allowed`) and, with `dashes`, no double dash and no em dash."""
    for message in messages:
        text = message
        for word in allowed:
            text = text.replace(word, '')
        case.assertIsNone(re.search('[A-Za-z]', text), message)
        if dashes:
            case.assertNotIn('--', message)
            case.assertNotIn('\u2014', message)


def master_sectors():
    """Build reviewed sectors from the master's own detail examples (design samples only).

    The master shows one sector split over two sample slides; the reviewed data
    keeps one merged record set per sector, as the extractor produces.
    """
    master = Presentation(digital.MASTER)
    sectors = []
    for number, slide in enumerate(digital.detail_slides(master), 2):
        table = digital._detail_table(slide)
        challenge_table = digital._challenge_table(slide)
        # Reviewed notes carry no task codes, so the master samples lose theirs.
        challenges = [] if challenge_table is None else [
            ' '.join(digital.CODE_IN_TEXT.sub('', row.cells[1].text).split()) for row in list(challenge_table.rows)[2:]]
        title = digital.split_title(table.cell(0, 0).text)[0]
        rows = [[cell.text for cell in row.cells] for row in list(table.rows)[2:]]
        if sectors and sectors[-1]['title'] == title:
            sector = sectors[-1]
            if digital.is_heading(rows[0]):
                rows[0][0] = digital.heading_base(rows[0][0])
            sector['rows'].extend(rows)
            sector['source_pages'].append(number)
            sector['challenges'].extend(challenges)
            continue
        sectors.append({
            'title': title,
            'source_pages': [number],
            'cards': {axis: digital.helpers.shape_by_id(slide, shape_id).text_frame.paragraphs[1].text
                      for axis, shape_id in digital.DETAIL_CARD_IDS.items()},
            'rows': rows,
            'source_notes': [],
            'updates': [],
            'challenges': challenges,
        })
    return sectors


def drop_title(text):
    """An update is the statement itself: remove a leading «عنوان قصير:» label from each line."""
    return '\n'.join(digital.UPDATE_LABEL.sub(lambda m: m.group(0)[-1], line) if (found := digital.UPDATE_LABEL.match(line))
                     and len(found.group(1).split()) <= 6 else line for line in text.splitlines())


def classify_as_source(data):
    """A minimal review: file each source note under its source table, without task codes or update titles."""
    strip = lambda text: ' '.join(digital.CODE_IN_TEXT.sub('', text).split())
    for update in data['updates']:
        update['text'] = drop_title(strip(update['text']))
    for sector in data['detail_sectors']:
        sector['updates'] = [drop_title(strip(n['text'])) for n in sector['source_notes'] if n['title'] == 'أبرز التحديثات']
        sector['challenges'] = [strip(n['text']) for n in sector['source_notes'] if n['title'] == 'التحديات']


class VisualTextTests(unittest.TestCase):
    """The landscape PDF stores visual glyph order; extraction restores logical text."""

    def test_arabic_latin_digits_and_brackets(self):
        cases = {
            '(1/3) ﻲﻤﻗﺮﻟا لﻮﺤﺘﻟا ﺔﻟﺎﻛو': 'وكالة التحول الرقمي (1/3)',
            '%15 :مﺪﺨﺘﺴﻤﻟا ﺔﺑﺮﺠﺗ': 'تجربة المستخدم: 15%',
            '(ﺔﻤﺘﺗ) %15 :تاودﻷاو تﺎﻴﻨﻘﺘﻟا': 'التقنيات والأدوات: 15% (تتمة)',
            '(ﺔﻈﺣﻼﻣ 18) ﺞﺣ ﻚﺴﻧ ﺔﺼﻨﻣ': 'منصة نسك حج (18 ملاحظة)',
            'ﻰﻠﻋﺄﻓ %99.99 ﱃإ': 'إلى 99.99% فأعلى',
            '(CS-01..09) ةﺎﻨﻗ ﻞﻜﻟ': 'لكل قناة (CS-01..09)',
            'SIP Trunk (CS-33..34) ﺔﻴﻔﺗﺎﻬﻟا': 'الهاتفية SIP Trunk (CS-33..34)',
            '(SIP Trunk) ﺔﻴﻔﺗﺎﻬﻟا': 'الهاتفية (SIP Trunk)',
            'INF-01': 'INF-01',
            'U-01..09': 'U-01..09',
            'nusuk.sa مﺎﻬﻣ': 'مهام nusuk.sa',
        }
        for visual, logical in cases.items():
            self.assertEqual(digital._logical(visual), logical)
        self.assertEqual(digital._rtl('CS-06/13/\n21/77'), 'CS-06/13/21/77')
        self.assertEqual(digital.split_title('مركز منصة نسك الرقمية (2/6)'), ('مركز منصة نسك الرقمية', 2, 6))
        self.assertEqual(digital.split_title('وكالة شؤون العمرة والزيارة'), ('وكالة شؤون العمرة والزيارة', None, None))


class LandscapeFixtureTests(unittest.TestCase):
    """The committed landscape export is the approved source layout; extraction must keep reading it."""

    FIXTURE = ROOT / 'tests/fixtures/digital-maturity-horizontal.pdf'

    @classmethod
    def setUpClass(cls):
        cls.data = digital.extract_pdf(cls.FIXTURE)

    def test_summary_page(self):
        data = self.data
        self.assertFalse(data['reviewed'])
        self.assertEqual(data['source_date_hijri'], '1448/5/17')
        self.assertEqual(data['metrics'], {'experience': 48, 'satisfaction': 15, 'complaints': 29, 'tools': 40})
        self.assertEqual([s['name'] for s in data['sectors']],
                         ['وكالة التحول الرقمي', 'وكالة شؤون الحج', 'وكالة شؤون العمرة والزيارة',
                          'وكالة تطوير الأعمال وخدمة المستفيدين', 'مركز منصة نسك الرقمية'])
        self.assertEqual(data['sectors'][1]['metrics'], {'experience': 15, 'satisfaction': 15, 'complaints': 15, 'tools': None})
        self.assertEqual(data['sectors'][2]['note'], 'ستدمج في نسك وبالتالي لن تقيم بشكل مستقل')
        self.assertTrue(all(v is None for v in data['sectors'][2]['metrics'].values()))
        self.assertEqual(data['sectors'][4]['metrics'], {'experience': 65, 'satisfaction': 15, 'complaints': 35, 'tools': 75})
        self.assertEqual([c['perspective'] for c in data['source_updates']],
                         ['جميع المناظير', 'تجربة المستخدم ورضا المستفيد', 'التعامل مع الشكاوى', 'جميع المناظير'])
        # The summary table is «أبرز التحديثات»; the draft starts from the source rows for rewriting.
        self.assertEqual(data['updates'], data['source_updates'])
        self.assertIn('nusuk.sa وتطبيق نسك', data['updates'][1]['text'])
        self.assertIn('(15 نوفمبر)', data['updates'][2]['text'])
        # Glyphs the text layer cannot map stay visible for the reviewer instead of being invented.
        self.assertIn('(cid:', data['updates'][3]['text'])

    def test_sectors_merge_source_pages(self):
        sectors = self.data['detail_sectors']
        self.assertEqual([(s['title'], s['source_pages']) for s in sectors], [
            ('وكالة التحول الرقمي', [2, 3, 4]),
            ('وكالة شؤون الحج', [5, 6]),
            ('وكالة شؤون العمرة والزيارة', [7]),
            ('وكالة تطوير الأعمال وخدمة المستفيدين', [8, 9, 10]),
            ('مركز منصة نسك الرقمية', [11, 12, 13, 14, 15, 16]),
        ])
        for sector in sectors:
            self.assertFalse(any(digital.CONTINUATION in row[0] for row in sector['rows'] if digital.is_heading(row)), sector['title'])
            self.assertIsNone(digital.split_title(sector['title'])[1])
        first = sectors[0]
        self.assertEqual(first['cards'], {axis: '15%' for axis in digital.AXES})
        self.assertEqual([row[0] for row in first['rows'] if digital.is_heading(row)],
                         ['تجربة المستخدم: 15%', 'رضا المستفيد: 15%', 'التعامل مع الشكاوى: 15%', 'التقنيات والأدوات: 15%'])
        self.assertEqual([row[3] for row in first['rows'] if not digital.is_heading(row)],
                         [f'INF-{i:02d}' for i in range(1, 8)] + ['S-03'] + ['CS-25', 'CS-28', 'CS-34', 'CS-36', 'CS-43', 'CS-55', 'CS-59']
                         + [f'INF-{i:02d}' for i in range(8, 15)])
        self.assertEqual([n['title'] for n in first['source_notes']], ['أبرز التحديثات'] * 2)
        # Classification into updates and challenges is the reviewer's job.
        self.assertEqual((first['updates'], first['challenges']), ([], []))
        hajj = sectors[1]
        self.assertEqual(hajj['cards']['tools'], 'لا ينطبق')
        self.assertIn(['جاهزية + تحديد التواريخ', '15%', 'معالجة ملاحظات إمكانية الوصول التقنية في منصة نسك حج (18 ملاحظة)', 'TD-01..18'], hajj['rows'])
        umrah = sectors[2]
        self.assertEqual(umrah['cards'], {axis: 'معلق' for axis in digital.AXES})
        self.assertEqual([row[3] for row in umrah['rows']], ['U-01..09', 'TD-01..10', 'S-01..05', 'N-01..05', 'CS-06/13/21/77'])
        business = sectors[3]
        self.assertEqual(business['cards'], {'experience': 'لا ينطبق', 'satisfaction': 'لا ينطبق', 'complaints': '34%', 'tools': 'لا ينطبق'})
        self.assertEqual(business['rows'][0], ['التعامل مع الشكاوى: 34% (متوسط 18 مؤشرا)', '', '', ''])
        self.assertEqual(len([row for row in business['rows'] if not digital.is_heading(row)]), 18)
        tasks = [row[2] for row in business['rows']]
        self.assertIn('نسبة إشغال الدائرة الهاتفية SIP Trunk (CS-33..34)', tasks)
        self.assertIn('حل المشكلة من أول تواصل FCR (CS-58..63)', tasks)
        self.assertIn('دليل الشروط والأحكام لكل قناة (CS-01..09)', tasks)
        self.assertEqual(len(business['source_notes']), 3)
        nusuk = sectors[4]
        self.assertEqual(nusuk['cards'], {'experience': '65%', 'satisfaction': '15%', 'complaints': '35%', 'tools': '75%'})
        self.assertEqual(len([row for row in nusuk['rows'] if not digital.is_heading(row)]), 48)
        self.assertIn(['رضا المستفيد: 15% (10 مهام)', '', '', ''], nusuk['rows'])
        self.assertIn(['تقدم فعلي في التنفيذ', '85%', 'ملاحظات إمكانية الوصول التقنية في منصة نسك (15 ملاحظة، 499 حالة)', 'TD-01..15'], nusuk['rows'])
        self.assertEqual([n['title'] for n in nusuk['source_notes']], ['التحديات'] * 3)

    def test_reviewed_fixture_builds_and_reconciles(self):
        """The fixture, once reviewed, flows into the portrait master without source pagination."""
        data = json.loads(json.dumps(self.data))
        fixes = {'خا(cid:571)(cid:437) نطاق': 'خارج نطاق', 'المق(cid:1319)ح': 'المقترح', '(،W-03 S-02)': '(W-03، S-02)'}
        def fix(text):
            for old, new in fixes.items():
                text = text.replace(old, new)
            return text
        for update in data['updates']:
            update['text'] = drop_title(fix(update['text']))
        for sector in data['detail_sectors']:
            for note in sector['source_notes']:
                note['text'] = fix(note['text'])
        unclassified = json.loads(json.dumps(data, ensure_ascii=False))
        classify_as_source(data)
        data['reviewed'] = True
        unclassified['reviewed'] = True
        with tempfile.TemporaryDirectory() as temp:
            review = Path(temp) / 'review.json'
            review.write_text(json.dumps(unclassified, ensure_ascii=False), encoding='utf-8')
            with self.assertRaisesRegex(ValueError, 'task code|not classified'):
                digital.load_reviewed(review, self.FIXTURE)
            review.write_text(json.dumps(data, ensure_ascii=False), encoding='utf-8')
            reviewed = digital.load_reviewed(review, self.FIXTURE)
            prs = Presentation(digital.MASTER)
            digital.populate(prs, reviewed)
            prepare_navigation(prs)
            report = Path(temp) / 'report.pptx'
            prs.save(report)
            prs = Presentation(report)
            errors = []
            digital.check(prs, report, reviewed, errors)
            self.assertEqual(errors, [])
            slides = digital.detail_slides(prs)
            titles = [digital._detail_table(slide).cell(0, 0).text for slide in slides]
            groups = [sector_of(slide) for slide in slides]
            self.assertEqual(list(dict.fromkeys(groups)), [s['title'] for s in reviewed['detail_sectors']])
            self.assertNotEqual(len(slides), 15, 'one slide per source page is the rejected layout')
            for slide, title in zip(slides, titles):
                base, index, total = digital.split_title(title)
                self.assertEqual(index is None, groups.count(base) == 1, title)
                if total:
                    self.assertEqual(total, groups.count(base), title)
            note_slides = [slide for slide in slides if digital._note_tables(slide)]
            self.assertEqual(len(note_slides), 5)
            for slide in note_slides:
                self.assertEqual(slide, slides_for(prs, sector_of(slide))[-1])
            summary = next(sh.table for sh in digital.digital_slide(prs).shapes if sh.has_table)
            self.assertEqual((summary.cell(0, 0).text, summary.cell(1, 2).text), ('أبرز التحديثات', 'التحديث'))


class MergeTests(unittest.TestCase):
    """Source pages of one sector fold into a single record set without source pagination."""

    def page(self, number, title, rows, challenges=(), cards=None):
        return {'page': number, 'title': title, 'rows': rows,
                'cards': cards or {axis: '15%' for axis in digital.AXES},
                'note_title': 'التحديات' if challenges else None,
                'notes': list(challenges)}

    def test_pages_merge_and_continuation_headings_drop(self):
        pages = [
            self.page(2, 'جهة أ (1/2)', [['تجربة المستخدم: 15%', '', '', ''], ['أ', '15%', 'مهمة 1', 'X-01']], ['تحد 1']),
            self.page(3, 'جهة أ (2/2)', [['تجربة المستخدم: 15% (تتمة)', '', '', ''], ['أ', '15%', 'مهمة 2', 'X-02'],
                                        ['رضا المستفيد: 15%', '', '', ''], ['أ', '15%', 'مهمة 3', 'X-03']], ['تحد 2']),
            self.page(4, 'جهة ب', [['أ', 'معلق', 'مهمة 4', 'Y-01']]),
        ]
        sectors = digital.merge_detail_pages(pages)
        self.assertEqual([s['title'] for s in sectors], ['جهة أ', 'جهة ب'])
        self.assertEqual(sectors[0]['source_pages'], [2, 3])
        self.assertEqual([row[0] for row in sectors[0]['rows'] if digital.is_heading(row)],
                         ['تجربة المستخدم: 15%', 'رضا المستفيد: 15%'])
        self.assertEqual([row[3] for row in sectors[0]['rows'] if not digital.is_heading(row)], ['X-01', 'X-02', 'X-03'])
        self.assertEqual([n['text'] for n in sectors[0]['source_notes']], ['تحد 1', 'تحد 2'])
        self.assertEqual(sectors[1]['source_notes'], [])
        self.assertEqual((sectors[0]['updates'], sectors[0]['challenges']), ([], []))

    def test_broken_sequences_and_card_conflicts_rejected(self):
        with self.assertRaisesRegex(ValueError, 'page sequence'):
            digital.merge_detail_pages([self.page(2, 'جهة أ (1/3)', [['أ', '1%', 'م', 'X-01']]),
                                        self.page(3, 'جهة أ (3/3)', [['أ', '1%', 'م', 'X-02']])])
        with self.assertRaisesRegex(ValueError, 'missing source pages'):
            digital.merge_detail_pages([self.page(2, 'جهة أ (1/2)', [['أ', '1%', 'م', 'X-01']])])
        with self.assertRaisesRegex(ValueError, 'cards differ'):
            digital.merge_detail_pages([self.page(2, 'جهة أ (1/2)', [['أ', '1%', 'م', 'X-01']]),
                                        self.page(3, 'جهة أ (2/2)', [['أ', '1%', 'م', 'X-02']],
                                                  cards={axis: '20%' for axis in digital.AXES})])
        with self.assertRaisesRegex(ValueError, 'appears twice'):
            digital.merge_detail_pages([self.page(2, 'جهة أ', [['أ', '1%', 'م', 'X-01']]),
                                        self.page(3, 'جهة ب', [['أ', '1%', 'م', 'X-02']]),
                                        self.page(4, 'جهة أ', [['أ', '1%', 'م', 'X-03']])])


class DigitalMaturityTests(unittest.TestCase):
    def setUp(self):
        self.temp = tempfile.TemporaryDirectory()
        self.addCleanup(self.temp.cleanup)
        self.root = Path(self.temp.name)
        self.pdf = self.root / 'source.pdf'
        self.pdf.write_bytes(b'synthetic source identity')
        self.data = {
            'source_pdf_sha256': hashlib.sha256(self.pdf.read_bytes()).hexdigest(),
            'source_date_hijri': '1448/1/1',
            'reviewed': True,
            'metrics': {'experience': 15, 'satisfaction': 10, 'complaints': 20, 'tools': 65},
            'sectors': [
                {'name': 'القطاع الأول', 'metrics': {'experience': 15, 'satisfaction': 10, 'complaints': 20, 'tools': 65}, 'note': None},
                {'name': 'القطاع الثاني', 'metrics': {'experience': None, 'satisfaction': None, 'complaints': None, 'tools': None}, 'note': 'قيد الدراسة'},
                {'name': 'القطاع الثالث', 'metrics': {'experience': 25, 'satisfaction': None, 'complaints': None, 'tools': 70}, 'note': None},
                {'name': 'القطاع الرابع', 'metrics': {'experience': 5, 'satisfaction': 15, 'complaints': 30, 'tools': None}, 'note': None},
                {'name': 'القطاع الخامس', 'metrics': {'experience': 10, 'satisfaction': 20, 'complaints': 25, 'tools': 75}, 'note': None},
            ],
            'updates': [{'perspective': 'عام', 'text': 'تحديث أول'}, {'perspective': 'تجربة المستخدم', 'text': 'تحديث ثان'}],
            'detail_sectors': master_sectors(),
        }
        self.review = self.root / 'review.json'

    def load(self):
        self.review.write_text(json.dumps(self.data, ensure_ascii=False), encoding='utf-8')
        return digital.load_reviewed(self.review, self.pdf)

    def wording_notices(self, word):
        """Load without stopping; the wording notices that mention `word`."""
        digital.notices.reset()
        self.load()
        return [n['message'] for n in digital.notices.collected() if n['kind'] == 'wording' and word in n['message']]

    def test_unapproved_card_status_is_kept_with_a_notice(self):
        digital.notices.reset()
        self.data['detail_sectors'][0]['cards']['tools'] = 'قيد الدراسة'
        data = self.load()
        self.assertEqual(data['detail_sectors'][0]['cards']['tools'], 'قيد الدراسة')
        self.assertTrue(any(n['kind'] == 'status' and 'قيد الدراسة' in n['message'] for n in digital.notices.collected()))

    def test_empty_card_and_orphan_heading_are_notices_not_stops(self):
        digital.notices.reset()
        first = self.data['detail_sectors'][0]
        first['cards']['tools'] = ''
        body = [row for row in first['rows'] if not digital.is_heading(row)]
        first['rows'] = body + [['عنوان بلا سجلات', '', '', '']]
        data = self.load()
        self.assertEqual(data['detail_sectors'][0]['cards']['tools'], '')
        self.assertEqual(data['detail_sectors'][0]['rows'], body)
        messages = [n['message'] for n in digital.notices.collected()]
        self.assertTrue(any('بطاقة فارغة' in m for m in messages), messages)
        self.assertTrue(any('عنوان قسم بلا سجلات' in m for m in messages), messages)
        self.build()

    def place_alone(self, prs, slide, shape, measured, sizes=None):
        """The digital summary planned on its own, the way `populate` does it (the weekly build plans all four together)."""
        margin = digital.compact_margin(prs)
        candidate = digital.summary_candidate(prs, slide, shape, measured, margin)
        plan = digital.plan_summaries([candidate], 'shrink', *digital.floors(None))
        digital.announce_plan(plan, {digital.SUMMARY_LABELS[3]: digital._label(prs, slide)})
        return digital.place_summary(prs, slide, shape, candidate, plan, sizes, margin)

    def test_squeeze_notice_names_the_slide(self):
        self.load()
        prs = Presentation(digital.MASTER)
        slide = digital.digital_slide(prs)
        shape = next(sh for sh in slide.shapes if sh.has_table and len(sh.table.columns) == 3)
        free = digital.content_bottom(prs, slide) - shape.top
        for row in list(shape.table.rows)[:2]:
            row.height = free
        digital.notices.reset()
        self.place_alone(prs, slide, shape, {'summary': [50] * (len(shape.table.rows) - 2), 'summary_compact': {}})
        number = list(prs.slides).index(slide) + 1
        self.assertTrue(any(f'الشريحة {number}' in n['message'] for n in digital.notices.collected()))

    def test_squeeze_never_gives_negative_row_heights(self):
        self.load()
        prs = Presentation(digital.MASTER)
        slide = digital.digital_slide(prs)
        shape = next(sh for sh in slide.shapes if sh.has_table and len(sh.table.columns) == 3)
        # Fixed rows taller than the whole free space.
        free = digital.content_bottom(prs, slide) - shape.top
        for row in list(shape.table.rows)[:2]:
            row.height = free
        measured = {'summary': [50] * (len(shape.table.rows) - 2), 'summary_compact': {}}
        digital.notices.reset()
        self.place_alone(prs, slide, shape, measured)
        self.assertTrue(all(row.height > 0 for row in shape.table.rows))
        self.assertTrue(any(n['kind'] == 'space' for n in digital.notices.collected()))

    def build(self):
        data = self.load()
        prs = Presentation(digital.MASTER)
        digital.populate(prs, data)
        prepare_navigation(prs)
        report = self.root / 'report.pptx'
        prs.save(report)
        return data, Presentation(report), report

    def test_review_and_pdf_identity_are_required(self):
        self.data['reviewed'] = False
        with self.assertRaisesRegex(ValueError, 'Review'):
            self.load()
        self.data['reviewed'] = True
        self.load()
        self.pdf.write_bytes(b'a different PDF')
        with self.assertRaisesRegex(ValueError, 'does not match'):
            digital.load_reviewed(self.review, self.pdf)

    def test_calculation_note_is_required(self):
        slide = digital.digital_slide(Presentation(digital.MASTER))
        self.assertIn('آلية الاحتساب', digital.calculation_note(slide).text)
        digital.helpers.shape_by_id(slide, digital.CALCULATION_NOTE_ID).text = 'ملاحظة ناقصة'
        with self.assertRaisesRegex(ValueError, 'calculation note'):
            digital.calculation_note(slide)

    def test_conflicting_note_rejected(self):
        self.data['sectors'][1]['metrics']['experience'] = 5
        with self.assertRaisesRegex(ValueError, 'cannot have percentages'):
            self.load()

    def test_new_rows_sectors_and_headings_do_not_stop_the_build(self):
        """26-11-2026: a fifth update row and a new kind of section heading stopped the digital part."""
        self.data['updates'] = [{'perspective': 'تجربة المستخدم', 'text': f'تحديث رقم {i}'} for i in range(1, 7)]
        self.data['sectors'].append({'name': 'القطاع السادس', 'note': None,
                                     'metrics': {'experience': 40, 'satisfaction': 30, 'complaints': None, 'tools': 20}})
        first = self.data['detail_sectors'][0]
        body = [row for row in first['rows'] if not digital.is_heading(row)]
        first['rows'] = ([['خدمات المستفيدين: 87% (12 متطلبا)', '', '', '']] + body[:2]
                         + [['الجهات المساندة: الاتصال المؤسسي 73%', '', '', '']] + body[2:4]
                         + [['رضا المستفيد: 15%', '', '', '']] + body[4:5])
        data, prs, report = self.build()
        summary = next(sh.table for sh in digital.digital_slide(prs).shapes if sh.has_table and len(sh.table.columns) == 3)
        self.assertEqual([row.cells[2].text for row in list(summary.rows)[2:]], [u['text'] for u in data['updates']])
        chart = digital.helpers.shape_by_id(digital.digital_slide(prs), 93).chart
        self.assertEqual(len(list(chart.plots[0].categories)), 6)
        # A heading that names no perspective takes the sector's first perspective with a percentage.
        pattern = digital.DetailPattern(Presentation(digital.MASTER), digital.detail_slides(Presentation(digital.MASTER))[0])
        default = next(axis for axis in digital.AXES if '%' in first['cards'][axis])
        def fill(tr):
            colour = tr.find('.//' + qn('a:tcPr')).find(qn('a:solidFill'))[0]
            return colour.tag, dict(colour.attrib)
        expected = fill(pattern.heading_rows[default])
        table = digital._detail_table(slides_for(prs, first['title'])[0])
        headings = [row for row in list(table.rows)[2:] if row.cells[0].span_width == 4]
        self.assertEqual(fill(headings[0]._tr), expected)
        self.assertEqual(fill(headings[1]._tr), expected)
        errors = []
        digital.check(prs, report, data, errors)
        self.assertEqual(errors, [])

    def test_updates_have_no_title_and_notes_are_formal(self):
        """26-11-2026: an update is the statement itself; notes use formal government Arabic."""
        self.data['updates'][0]['text'] = 'تقدم ملحوظ: اكتمل متطلب توافرية المنصات.'
        self.assertTrue(self.wording_notices('عنوان'))
        self.data['updates'][0]['text'] = 'اكتمل متطلب توافرية المنصات.'
        self.data['detail_sectors'][0]['updates'] = ['نقل المحتوى: اكتمل نقل المحتوى.']
        self.assertTrue(self.wording_notices('عنوان'))
        self.data['detail_sectors'][0]['updates'] = ['اكتمل نقل المحتوى.']
        self.data['detail_sectors'][0]['challenges'] = ['تأخر التقدم: الحين شغالين على الملف.']
        found = self.wording_notices('عامية')
        self.assertEqual(len(found), 2, found)  # one notice per word: checked once, not twice
        # A challenge keeps its short title.
        self.data['detail_sectors'][0]['challenges'] = ['تأخر التقدم: لم يسجل أي تقدم في الملف حتى الآن.']
        self.load()

    def test_measured_digital_summary_stays_on_one_slide(self):
        """Measured update rows that overflow shrink the table on the summary slide instead of stopping."""
        self.data['updates'] = [{'perspective': 'عام', 'text': f'تحديث رقم {i}'} for i in range(1, 7)]
        data = self.load()
        prs = Presentation(digital.MASTER)
        shape = next(sh for sh in digital.digital_slide(prs).shapes if sh.has_table and len(sh.table.columns) == 3)
        room = digital.content_bottom(prs, digital.digital_slide(prs)) - shape.top
        tall = room / 6 / 12700  # pt: six rows alone fill the space at 11 pt
        measured = {'summary': [tall] * 6, 'summary_compact': {'9': [tall * .6] * 6},
                    'sectors': {s['title']: {'rows': [20] * len(s['rows']), 'updates': [20] * len(s['updates']),
                                             'challenges': [20] * len(s['challenges'])} for s in data['detail_sectors']}}
        sizes = []
        digital.populate(prs, data, measured, sizes)
        shape = next(sh for sh in digital.digital_slide(prs).shapes if sh.has_table and len(sh.table.columns) == 3)
        margin = digital.compact_margin(prs)
        # Sizes without a measurement fall back to the bound, so the table lands at the largest size that fits: below 11, with compact margins.
        self.assertEqual([s.shape_id for s, _, _ in sizes], [shape.shape_id])
        (_, size, used), = sizes
        self.assertTrue(8 <= size < 11)
        self.assertEqual(used, margin)
        self.assertLessEqual(shape.top + shape.height, digital.content_bottom(prs, digital.digital_slide(prs)))
        measured['summary'] = [tall * 3] * 6
        measured['summary_compact'] = {key: [tall * 3] * 6 for key in ('11', '10.5', '10', '9.5', '9', '8.5', '8')}
        # Even the smallest size does not fit: the build goes on and asks for shorter updates.
        digital.notices.reset()
        prs = Presentation(digital.MASTER)
        sizes = []
        digital.populate(prs, data, measured, sizes)
        shape = digital.summary_table_shape(digital.digital_slide(prs))
        self.assertLessEqual(shape.top + shape.height, digital.content_bottom(prs, digital.digital_slide(prs)))
        self.assertIn((shape.shape_id, 8, margin), [(s.shape_id, size, used) for s, size, used in sizes])
        self.assertTrue(any(n['kind'] == 'space' and 'اختصار التحديثات' in n['message'] for n in digital.notices.collected()))

    def test_source_pagination_artifacts_rejected(self):
        self.data['detail_sectors'][0]['title'] += ' (1/3)'
        with self.assertRaisesRegex(ValueError, 'without a page suffix'):
            self.load()
        self.data['detail_sectors'][0]['title'] = self.data['detail_sectors'][0]['title'][:-6]
        self.data['detail_sectors'][0]['rows'].insert(2, ['تجربة المستخدم: 15% (تتمة)', '', '', ''])
        with self.assertRaisesRegex(ValueError, 'continuation headings'):
            self.load()
        del self.data['detail_sectors'][0]['rows'][2]
        self.load()

    def test_charts_and_challenges_match_reviewed_data(self):
        data, prs, report = self.build()
        self.assertTrue(all(t._tbl.tblPr.get('rtl') == '1' for t in all_tables(prs)))
        errors = []
        digital.check(prs, report, data, errors)
        self.assertEqual(errors, [])
        card = digital.helpers.shape_by_id(digital.digital_slide(prs), digital.CARDS['experience'][1])
        card.text = '99%'
        prs.save(report)
        errors = []
        digital.check(Presentation(report), report, data, errors)
        self.assertTrue(any('card label differs' in error for error in errors))
        card.text = '15%'
        sector = digital.helpers.shape_by_id(digital.digital_slide(prs), 93)
        sector.chart.series[0].data_labels.number_format = 'General'
        prs.save(report)
        errors = []
        digital.check(Presentation(report), report, data, errors)
        self.assertTrue(any('must display percentages' in error for error in errors))

    def test_sector_overflow_reflows_into_continuation_slides(self):
        """A long sector paginates by the portrait slide, never by the source pages."""
        first = self.data['detail_sectors'][0]
        body = [row for row in first['rows'] if not digital.is_heading(row)]
        first['rows'] = (long_sector_rows(first)
                         + [['رضا المستفيد: 15%', '', '', '']]
                         + [[row[0], row[1], row[2], f'Y-{i:02d}'] for i, row in enumerate(body, 1)])
        first['updates'] = ['تحديث أول عن سير العمل', 'تحديث ثان']
        first['challenges'] = ['تحد قائم']
        data, prs, report = self.build()
        slides = digital.detail_slides(prs)
        group = slides_for(prs, first['title'])
        self.assertGreater(len(group), 1)
        titles = [digital._detail_table(slide).cell(0, 0).text for slide in group]
        self.assertEqual(titles, [f'{first["title"]} ({i}/{len(group)})' for i in range(1, len(group)+1)])
        for slide in group:
            table = digital._detail_table(slide)
            shape = digital._detail_shape(slide)
            self.assertLessEqual(shape.top + shape.height, digital.content_bottom(prs, slide))
            for axis, sid in digital.DETAIL_CARD_IDS.items():
                self.assertEqual(digital.helpers.shape_by_id(slide, sid).text_frame.paragraphs[1].text, first['cards'][axis])
            self.assertFalse(digital.is_heading(digital._slide_rows(table)[-1]))
        continuation = digital._slide_rows(digital._detail_table(group[1]))[0]
        self.assertTrue(digital.is_heading(continuation))
        self.assertTrue(continuation[0].endswith(digital.CONTINUATION))
        self.assertEqual([bool(digital._note_tables(slide)) for slide in group], [False] * (len(group)-1) + [True])
        updates, challenges = digital._note_tables(group[-1])
        self.assertEqual((updates.cell(0, 0).text, updates.cell(1, 1).text), ('أبرز التحديثات', 'التحديث'))
        self.assertEqual((challenges.cell(0, 0).text, challenges.cell(1, 1).text), ('التحديات', 'التحدي'))
        self.assertEqual([digital._plain(row.cells[1].text) for row in list(updates.rows)[2:]], first['updates'])
        self.assertEqual([digital._plain(row.cells[1].text) for row in list(challenges.rows)[2:]], first['challenges'])
        # Sector order and the closing slide are preserved; sample master pages are gone.
        self.assertEqual(list(prs.slides).index(slides[-1]), len(prs.slides) - 2)
        errors = []
        digital.check(prs, report, data, errors)
        self.assertEqual(errors, [])

    def test_premature_page_break_is_rejected(self):
        """Moving a record that still fits onto the next slide is the last-week failure."""
        first = self.data['detail_sectors'][0]
        first['rows'] = long_sector_rows(first)
        data, prs, report = self.build()
        group = slides_for(prs, first['title'])
        self.assertGreater(len(group), 1)
        source, target = digital._detail_shape(group[0]), digital._detail_shape(group[1])
        moved = source.table._tbl.tr_lst[-1]
        source.table._tbl.remove(moved)
        source.height = sum(row.height for row in source.table.rows)
        target.table._tbl.tr_lst[2].addnext(moved)
        target.height = sum(row.height for row in target.table.rows)
        prs.save(report)
        errors = []
        digital.check(Presentation(report), report, data, errors)
        self.assertTrue(any('breaks the page early' in error for error in errors), errors)
        self.assertFalse(any('rows differ' in error for error in errors), errors)

    def test_stale_source_suffix_and_misplaced_challenges_rejected(self):
        data, prs, report = self.build()
        slides = digital.detail_slides(prs)
        table = digital._detail_table(slides[0])
        digital.set_cell_exact(table.cell(0, 0), table.cell(0, 0).text + ' (1/3)')
        prs.save(report)
        errors = []
        digital.check(Presentation(report), report, data, errors)
        self.assertTrue(any('suffix' in error or 'differ' in error for error in errors), errors)

    def test_rewritten_notes_drop_task_codes_but_keep_dates(self):
        self.data['detail_sectors'][4]['challenges'] = ['تحد مرتبط بالمهمة W-03']
        self.assertTrue(self.wording_notices('W-03'))
        self.data['detail_sectors'][4]['challenges'] = ['تأخر التجاوب: آخر متابعة بتاريخ 4 نوفمبر 2026']
        self.data['updates'][0]['text'] = 'ترتفع المتطلبات INF-05..07 إلى 80%'
        self.assertTrue(self.wording_notices('INF-05'))
        self.data['updates'][0]['text'] = 'ترتفع ثلاثة متطلبات إلى 80% بعد اعتماد الدمج\nتأخر اعتماد الشواهد'
        data, prs, report = self.build()
        summary = next(sh.table for sh in digital.digital_slide(prs).shapes if sh.has_table)
        bullets = [p._p.pPr.find(qn('a:buChar')) for p in summary.cell(2, 2).text_frame.paragraphs]
        self.assertEqual([b is not None and b.get('char') for b in bullets], ['\u2022', '\u2022'])
        group = slides_for(prs, data['detail_sectors'][4]['title'])
        (challenges,) = digital._note_tables(group[-1])
        self.assertEqual([row.cells[1].text for row in list(challenges.rows)[2:]], data['detail_sectors'][4]['challenges'])

    def test_empty_note_list_drops_its_table(self):
        sector = self.data['detail_sectors'][4]
        sector['updates'], sector['challenges'] = ['تحديث وحيد'], []
        data, prs, report = self.build()
        tables = digital._note_tables(slides_for(prs, sector['title'])[-1])
        self.assertEqual([t.cell(0, 0).text for t in tables], ['أبرز التحديثات'])
        sector = self.data['detail_sectors'][4]
        sector['source_notes'] = [{'title': 'التحديات', 'text': 'ملاحظة'}]
        sector['updates'] = []
        with self.assertRaisesRegex(ValueError, 'not classified'):
            self.load()

    def test_latin_codes_keep_direction(self):
        self.data['detail_sectors'][4]['rows'][1][3] = 'U-01..09'
        data, prs, report = self.build()
        group = slides_for(prs, data['detail_sectors'][4]['title'])
        code = next(row.cells[list(digital._detail_columns(table, row))[3]] for s in group for table in [digital._detail_table(s)]
                    for row in list(table.rows)[2:] if digital._plain(row.cells[list(digital._detail_columns(table, row))[3]].text) == 'U-01..09')
        self.assertEqual(code.text_frame.paragraphs[0]._p.get_or_add_pPr().get('rtl'), '0')
        # PowerPoint lays out Arabic-tagged runs RTL; each code must be its own English run.
        self.assertEqual([(r.text, r._r.get_or_add_rPr().get('lang')) for p in code.text_frame.paragraphs for r in p.runs],
                         [('U-01..09', 'en-US')])
        mixed = next(row.cells[c] for s in group for table in [digital._detail_table(s)]
                     for row in list(table.rows)[2:] for c in digital._detail_columns(table, row)
                     if digital.CODE_IN_TEXT.search(row.cells[c].text) and not digital.CODE.fullmatch(row.cells[c].text))
        for run in (r for p in mixed.text_frame.paragraphs for r in p.runs):
            lang = run._r.get_or_add_rPr().get('lang')
            self.assertEqual(lang == 'en-US', bool(digital.CODE_IN_TEXT.fullmatch(run.text)), run.text)

    def test_all_indicator_details_appear_in_their_section(self):
        for number, sector in enumerate(self.data['detail_sectors'], 2):
            sector['title'] = f'تفاصيل الجهة {number}'
            sector['rows'][1][2] = f'مهمة الصفحة {number}'
        data, prs, report = self.build()
        slides = digital.detail_slides(prs)
        indexes = [list(prs.slides).index(slide) for slide in slides]
        self.assertGreaterEqual(len(slides), len(data['detail_sectors']))
        self.assertEqual(indexes, list(range(11, 11 + len(slides))))
        self.assertEqual(indexes[-1], len(prs.slides) - 2)
        firsts = [slide for slide in slides if digital.split_title(digital._detail_table(slide).cell(0, 0).text)[1] in (None, 1)]
        self.assertEqual([sector_of(s) for s in firsts], [sector['title'] for sector in data['detail_sectors']])
        for slide, sector in zip(firsts, data['detail_sectors']):
            self.assertEqual(digital._detail_table(slide).cell(3, 1).text, sector['rows'][1][2])
        divider = prs.slides[5]
        button = next(shape for shape in divider.shapes if getattr(shape, 'has_text_frame', False)
                      and shape.text == DIGITAL_DETAIL_LABEL)
        links = list(button.element.iter(qn('a:hlinkClick')))
        self.assertEqual(len(links), 1)
        self.assertEqual(divider.part.rels[links[0].get(qn('r:id'))].target_part, slides[0].part)

    def test_summary_tables_include_auto_height_headers_in_spacing(self):
        prs = Presentation(digital.MASTER)
        slide = prs.slides[1]
        patterns = list(weekly_build.builder.tables(slide))
        sections = [(weekly_build.builder.table_title(pattern),
                     [['1', 'مهمة تجريبية', 'قطاع تجريبي', 'ملاحظة تجريبية']], pattern)
                    for pattern in patterns]
        weekly_build.flow(prs, slide, sections, summary=True)
        tables = sorted(weekly_build.builder.tables(slide), key=lambda shape: shape.top)
        self.assertEqual(len(tables), len(patterns))
        self.assertTrue(all(table.table.rows[0].height > 0 and table.table.rows[1].height > 0
                            for table in tables))
        self.assertTrue(all(first.top + first.height < second.top
                            for first, second in zip(tables, tables[1:])))

    def test_support_requests_use_task_table_header_heights(self):
        for master in (digital.MASTER, weekly_build.MASTER):
            slide = Presentation(master).slides[1]
            heights = {weekly_build.builder.table_title(pattern): weekly_build.header_heights(pattern)
                       for pattern in weekly_build.builder.tables(slide)}
            self.assertIn('طلبات الدعم', heights)
            self.assertEqual(set(map(tuple, heights.values())),
                             {(weekly_build.TASK_HEADER_HEIGHT,) * 2})
        self.assertEqual(weekly_build.TABLE_GAP, 200000)

    def test_transactions_header_fits_two_lines(self):
        for master in (digital.MASTER, weekly_build.MASTER):
            slide = Presentation(master).slides[3]
            pattern = next(shape for shape in weekly_build.builder.tables(slide)
                           if weekly_build.builder.table_title(shape) == weekly_build.TRANSACTION_TITLE)
            title, header = weekly_build.header_heights(pattern)
            self.assertEqual(title, pattern.table.rows[0].height)
            self.assertEqual(header, weekly_build.TRANSACTION_HEADER_HEIGHT)

    def test_full_digital_model_builds_rtl_tables_and_rejects_disabled_direction(self):
        import contextlib
        import io
        import run_weekly_workflow as workflow
        inputs = self.root / 'inputs'
        first = self.data['detail_sectors'][0]
        first['rows'] = long_sector_rows(first)
        self.load()
        report = self.root / 'digital.pptx'
        with contextlib.redirect_stdout(io.StringIO()):
            workflow.scenario(inputs, 'normal')
            weekly_build.main(['--tasks', str(inputs / 'tasks.xlsx'),
                               '--suhail', str(inputs / 'projects.xlsx'),
                               '--transactions', str(inputs / 'transactions.xlsx'),
                               '--model', 'digital', '--digital-pdf', str(self.pdf),
                               '--digital-data', str(self.review), '--output', str(report)])
        prs = Presentation(report)
        tables = list(all_tables(prs))
        self.assertTrue(all(t._tbl.tblPr.get('rtl') == '1' for t in tables))
        self.assertGreater(len(digital.detail_slides(prs)), len(self.data['detail_sectors']))
        table = digital._detail_table(digital.detail_slides(prs)[0])
        table._tbl.tblPr.set('rtl', '0')
        prs.save(report)
        before = report.read_bytes()
        with self.assertRaisesRegex(ValueError, 'Table direction must be RTL'):
            workflow.weekly_validation.validate(report, inputs / 'tasks.xlsx',
                inputs / 'projects.xlsx', inputs / 'transactions.xlsx',
                digital.MASTER, 'digital', self.pdf, self.review)
        self.assertEqual(report.read_bytes(), before)


if __name__ == '__main__':
    unittest.main()
