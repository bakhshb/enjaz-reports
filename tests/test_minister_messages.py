# /// script
# requires-python = ">=3.12"
# dependencies = ["pandas>=2.2,<3", "openpyxl>=3.1,<4", "python-pptx>=1.0.2", "lxml>=5.3", "pillow", "pdfplumber>=0.11", "xlrd>=2"]
# ///
"""The two Minister messages come from the delivered report and keep the structure of the user's own messages."""
import contextlib
import io
import sys
import tempfile
import unittest
from pathlib import Path

ROOT = Path(__file__).resolve().parents[1]
sys.path.insert(0, str(ROOT / 'skills'))
sys.path.insert(0, str(ROOT / 'skills/weekly-consolidated-report/scripts'))
import minister_messages as messages


GOLDEN = (ROOT / 'skills/weekly-consolidated-report/references/minister-golden.txt').read_text(encoding='utf-8')


def golden_messages():
    short, long = GOLDEN.split('=== الرسالة الطويلة ===\n')
    return short.split('=== الرسالة القصيرة ===\n')[1], long


def align(draft, golden):
    """Every fixed draft line equals the golden line at its place; a «[…]» line stands for one or more golden lines."""
    d, g = draft.splitlines(), golden.splitlines()
    i = j = 0
    while j < len(d):
        if '[' not in d[j]:
            assert i < len(g) and g[i] == d[j], f'draft line {j + 1} {d[j]!r} is not golden line {i + 1} {g[i:i + 1]!r}'
            i, j = i + 1, j + 1
            continue
        run = 0
        while j < len(d) and '[' in d[j]:
            run, j = run + 1, j + 1
        stop = next((m for m in range(i + run, len(g)) if j < len(d) and g[m] == d[j]), len(g) if j == len(d) else None)
        assert stop is not None, f'no golden line {d[j]!r} after the bracket lines'
        assert all(g[m].strip() for m in range(i, stop)), 'a bracket line stands for blank golden lines'
        i = stop
    assert i == len(g), 'the golden message has lines the draft does not reach'


def synthetic_facts():
    rows = lambda *names: [{'القطاع': n, 'المهمة': 'مهمة ' + n, 'ملاحظات': ''} for n in names]
    perspective = {'experience': 'تجربة المستخدم', 'satisfaction': 'رضا المستفيد',
                   'complaints': 'التعامل مع الشكاوى', 'tools': 'التقنيات والأدوات'}
    return {
        'date': '10 ديسمبر 2026', 'task_sources': ['الاجتماع الأول', 'الاجتماع الثاني', 'لجنة المتابعة'],
        'tasks': {'total': 18, 'completed': 4, 'on_plan': 14, 'delayed': 0, 'suspended': 0,
                  'tables': {'المهام المكتملة': rows('القطاع الأول', 'القطاع الثاني', 'القطاع الأول', 'القطاع الثالث'),
                             'المهام المتأخرة': [], 'المهام المعلقة': [], 'طلبات الدعم': []}},
        'suhail': {'total': 19, 'completed': 8, 'on_plan': 11, 'delayed': 0, 'not_started': 0,
                   'tables': {'أبرز التحديثات': [{'المشروع': n, 'التحديث': 'تحديث'} for n in
                                                 ('مشروع تجريبي أول', 'مشروع تجريبي ثانٍ', 'مشروع تجريبي ثالث', 'مشروع تجريبي رابع')],
                              'المشاريع المتأخرة': [], 'التحديات': []}},
        'transactions': {'total': 994, 'completed': 675, 'on_plan': 319, 'delayed': 0},
        'digital': {'metrics': {'experience': '70%', 'satisfaction': '45%', 'complaints': '71%', 'tools': '79%'},
                    'labels': perspective, 'sectors': [],
                    'summary_updates': [{'perspective': 'تجربة المستخدم', 'text': '85% 81% 93% 87% 95% 50%'}],
                    'summary_challenges': [{'perspective': 'x', 'text': t} for t in ('أول', 'ثان', 'ثالث')],
                    'sectors_detail': {}},
    }


class AgreementTests(unittest.TestCase):
    def test_number_noun_agreement(self):
        cases = [((1, 'task', 'مكتملة'), 'مهمة واحدة مكتملة'), ((2, 'task', 'مكتملة'), 'مهمتان مكتملتان'),
                 ((3, 'task', 'متأخرة'), '3 مهام متأخرة'), ((15, 'task', 'على المخطط'), '15 مهمة على المخطط'),
                 ((7, 'project', 'مكتملة'), '7 مشاريع مكتملة'), ((12, 'project', 'مكتملة'), '12 مشروعاً مكتملاً'),
                 ((2, 'project', 'لم تبدأ'), 'مشروعان لم يبدآ'), ((19, 'project', None), '19 مشروعاً'),
                 ((1032, 'transaction', None), '1032 معاملة'), ((105, 'transaction', None), '105 معاملات'),
                 ((1, 'project', 'تسير'), 'مشروع واحد يسير وفق المخطط'), ((2, 'transaction', 'تسير'), 'معاملتان تسيران وفق المخطط'),
                 ((11, 'project', 'تسير'), '11 مشروعاً تسير وفق المخطط')]
        for args, expected in cases:
            self.assertEqual(messages.counted(*args), expected)

    def test_accusative_after_a_verb(self):
        for count, expected in ((1, 'مهمة واحدة'), (2, 'مهمتين'), (3, '3 مهام'), (11, '11 مهمة')):
            self.assertEqual(messages.counted(count, 'task', accusative=True), expected)
        self.assertEqual(messages.counted(2, 'project', accusative=True), 'مشروعين')
        self.assertEqual(messages.counted(2, 'project', 'لم تبدأ', accusative=True), 'مشروعين لم يبدآ')
        self.assertEqual(messages.counted(2, 'task', 'متأخرة', accusative=True), 'مهمتين متأخرتين')
        for count, expected in ((1, 'مهمة واحدة تسير وفق المخطط'), (2, 'مهمتان تسيران وفق المخطط'),
                                (5, 'تسير 5 مهام وفق المخطط'), (14, 'تسير 14 مهمة وفق المخطط')):
            self.assertEqual(messages._runs(count, 'task'), expected)
        self.assertEqual(messages.counts_sentence('task', 3, [('مكتملة', 1), ('على المخطط', 2), ('متأخرة', 0), ('معلقة', 0)]),
                         'بلغ إجمالي المهام 3 مهام، تم إنجاز مهمة واحدة، فيما مهمتان تسيران وفق المخطط، دون وجود مهام متأخرة أو معلقة.')
        self.assertEqual(messages.counts_sentence('task', 2, [('مكتملة', 2), ('على المخطط', 0), ('متأخرة', 0), ('معلقة', 0)]),
                         'بلغ إجمالي المهام مهمتين، تم إنجاز مهمتين، دون وجود مهام متأخرة أو معلقة.')

    def test_counts_sentences_follow_the_users_wording(self):
        self.assertEqual(messages.counts_sentence('task', 18, [('مكتملة', 4), ('على المخطط', 14), ('متأخرة', 0), ('معلقة', 0)]),
                         'بلغ إجمالي المهام 18 مهمة، تم إنجاز 4 مهام، فيما تسير 14 مهمة وفق المخطط، دون وجود مهام متأخرة أو معلقة.')
        self.assertEqual(messages.counts_sentence('project', 19, [('مكتملة', 8), ('على المخطط', 11), ('متأخرة', 0), ('لم تبدأ', 0)]),
                         'بلغ إجمالي المشاريع 19 مشروعاً، منها 8 مشاريع مكتملة و11 مشروعاً تسير وفق المخطط، دون وجود مشاريع متأخرة.')
        self.assertEqual(messages.counts_sentence('transaction', 994, [('مكتملة', 675), ('على المخطط', 319), ('متأخرة', 0)]),
                         'بلغ إجمالي المعاملات 994 معاملة، منها 675 معاملة مكتملة و319 معاملة تسير وفق المخطط، دون وجود معاملات متأخرة.')
        # A non-zero problem count is written in the same style and leaves the «دون وجود» tail.
        self.assertEqual(messages.counts_sentence('task', 5, [('مكتملة', 1), ('على المخطط', 2), ('متأخرة', 2), ('معلقة', 0)]),
                         'بلغ إجمالي المهام 5 مهام، تم إنجاز مهمة واحدة، فيما مهمتان تسيران وفق المخطط، ومهمتين متأخرتين، دون وجود مهام معلقة.')
        self.assertEqual(messages.counts_sentence('project', 12, [('مكتملة', 1), ('على المخطط', 8), ('متأخرة', 1), ('لم تبدأ', 2)]),
                         'بلغ إجمالي المشاريع 12 مشروعاً، منها مشروع واحد مكتمل و8 مشاريع تسير وفق المخطط ومشروع واحد متأخر ومشروعان لم يبدآ.')
        self.assertEqual(messages.counts_sentence('task', 0, []), 'لم يتضمن التقرير مهام.')
        self.assertEqual(messages.counts_sentence('project', 0, []), 'لم يتضمن التقرير مشاريع لسهيل.')


class GoldenTests(unittest.TestCase):
    def test_drafts_keep_the_golden_shape(self):
        short, long = golden_messages()
        data = synthetic_facts()
        align(messages.short_message(data), short)
        align(messages.long_draft(data), long)

    def test_golden_messages_pass_the_check(self):
        short, long = golden_messages()
        data = synthetic_facts()
        self.assertEqual(messages.check_message(short, data), [])
        self.assertEqual(messages.check_message(long, data), [])
        self.assertEqual(messages.section_headings(data)[:2], ['أولاً: المهام المسندة', 'ثانياً: مشاريع سهيل'])

    def test_short_message_without_digital_challenges(self):
        data = synthetic_facts()
        data['digital']['summary_challenges'] = []
        short = messages.short_message(data).splitlines()
        self.assertEqual(short, ['معالي الوزير حفظه الله'] + short[1:4] + ['- مؤشر نضج التجربة الرقمية على المخطط.', '', 'مع التحية والتقدير'])
        data['digital'] = None
        short = messages.short_message(data).splitlines()
        self.assertEqual((len(short), short[-2:]), (6, ['', 'مع التحية والتقدير']))

    def test_the_standard_model_has_no_digital_section(self):
        data = synthetic_facts()
        data['digital'] = None
        long = messages.long_draft(data)
        self.assertIn('والمتضمن مستجدات المهام المسندة، ومشاريع سهيل، والمعاملات، وذلك على النحو الآتي:', long)
        self.assertIn('رابعاً: الموضوعات التي تتطلب المتابعة والدعم\n' + messages.EMPTY['support'], long)
        self.assertNotIn('مؤشر نضج', long)

    def test_fixed_disclaimer_only(self):
        short, long = golden_messages()
        data = synthetic_facts()
        self.assertEqual(messages.check_message(long, data), [])
        other = long.replace('ولا تمثل نتائج التقييم النهائي للمؤشر.', 'وتعكس النتائج ما تحقق.')
        self.assertTrue(any('آلية' in f for f in messages.check_message(other, data)))
        self.assertTrue(any('وتعكس هذه النسب' in f for f in messages.check_message(other, data)))

    def test_latin_words_the_report_uses_are_fine(self):
        short, long = golden_messages()
        data = synthetic_facts()
        data['digital']['summary_updates'][0]['text'] += ' Contentsquare nusuk.sa'
        text = long.replace('استكمال ملف تجريبي', 'استكمال ملف Contentsquare (nusuk.sa)')
        self.assertEqual(messages.check_message(text, data), [])
        self.assertTrue(any('Other' in f for f in messages.check_message(text + 'Other\n', data)))
        # The facts file's own English keys are not report text.
        self.assertTrue(any('digital' in f for f in messages.check_message(text + 'digital task\n', data)))

    def test_structure_check(self):
        short, long = golden_messages()
        data = synthetic_facts()
        self.assertTrue(any('-' in f for f in messages.check_message(long.replace('البت في قرار', '- البت في قرار'), data)))
        self.assertTrue(any('1.' in f for f in messages.check_message(long.replace('البت في قرار', '1. البت في قرار'), data)))
        self.assertTrue(any('عنوان القسم' in f for f in messages.check_message(long.replace('ثالثاً', 'ثالثا'), data)))
        self.assertTrue(any('تنتهي' in f for f in messages.check_message(long.rstrip() + '.\n', data)))
        self.assertTrue(any('فارغ' in f for f in messages.check_message(short.replace('\n\nمع', '\nمع'), data)))
        self.assertTrue(any('تبدأ' in f for f in messages.check_message('أرفع لمعاليكم.\n', data)))

    def test_summary_challenges_are_found_by_their_title(self):
        from pptx import Presentation
        from pptx.util import Inches
        prs = Presentation()
        slide = prs.slides.add_slide(prs.slide_layouts[6])

        def table(rows):
            shape = slide.shapes.add_table(len(rows), 3, Inches(0), Inches(0), Inches(6), Inches(3))
            for r, values in enumerate(rows):
                for c, value in enumerate(values):
                    shape.table.cell(r, c).text = value
            return shape
        summary = table([('أبرز التحديثات', '', ''), ('المنظور', 'التحديث', ''), ('تجربة المستخدم', 'تحديث أول', ''),
                         ('التحديات', '', ''), ('المنظور', 'التحدي', ''), ('رضا المستفيد', 'تحد أول', '')])
        table([('التحديات', '', ''), ('المنظور', 'التحدي', ''), ('التقنيات', 'تحد ثان', '')])
        found = messages._summary_sections(slide, summary)
        self.assertEqual(found['updates'], [{'perspective': 'تجربة المستخدم', 'text': 'تحديث أول'}])
        self.assertEqual([c['text'] for c in found['challenges']], ['تحد أول', 'تحد ثان'])


class ReportMessageTests(unittest.TestCase):
    def build(self, name):
        import run_weekly_workflow as workflow
        root = Path(self.temp.name) / name
        with contextlib.redirect_stdout(io.StringIO()):
            workflow.scenario(root, name)
        return root / 'weekly.pptx'

    def setUp(self):
        self.temp = tempfile.TemporaryDirectory()
        self.addCleanup(self.temp.cleanup)

    def test_messages_follow_the_report(self):
        deck = self.build('normal')
        data = messages.facts(deck)
        short = messages.short_message(data).splitlines()
        self.assertEqual((short[0], short[-1]), ('معالي الوزير حفظه الله', 'مع التحية والتقدير'))
        self.assertEqual(len(short), 6, 'standard model: no digital line, a blank line before the closing')
        self.assertIn('عدا', short[1])  # the scenario has a delayed and a suspended task
        long = messages.long_draft(data)
        t = data['tasks']
        self.assertIn(f'بلغ إجمالي المهام {messages.counted(t["total"], "task", accusative=True)}', long)
        for heading in messages.section_headings(data):
            self.assertIn(heading, long)
        self.assertNotIn('مؤشر نضج التجربة الرقمية', long)
        self.assertIn('المهام المتأخرة:', long)
        self.assertIn('طلب دعم تجريبي', long)
        self.assertTrue(long.startswith('السلام عليكم ورحمة الله وبركاته،\n\nأرفع'))
        self.assertTrue(long.rstrip().endswith('وتفضلوا معاليكم بقبول خالص التحية والتقدير'))
        self.assertEqual(messages.check_message(messages.short_message(data), data), [])
        self.assertIn(data['date'], long)

    def test_empty_sections_get_a_formal_sentence(self):
        long = messages.long_draft(messages.facts(self.build('empty')))
        for key in ('completed_tasks', 'suhail_updates', 'suhail_challenges'):
            self.assertIn(messages.EMPTY[key], long)
        self.assertIn(messages.EMPTY['support'], long)
        self.assertIn('لم يتضمن التقرير مهام.', long)


class DigitalMessageTests(unittest.TestCase):
    def test_digital_facts_and_drafts(self):
        import json
        import hashlib
        from pptx import Presentation
        import digital_maturity as digital
        from report_common import notices, wording
        from test_weekly_digital_maturity import master_sectors
        with tempfile.TemporaryDirectory() as directory:
            root = Path(directory)
            pdf = root / 'source.pdf'; pdf.write_bytes(b'synthetic source identity')
            sectors = master_sectors()
            sectors[0]['challenges'] = ['تأخر التقدم: لم يسجل أي تقدم في الملف حتى الآن.']
            review = root / 'review.json'
            review.write_text(json.dumps({
                'source_pdf_sha256': hashlib.sha256(pdf.read_bytes()).hexdigest(), 'reviewed': True,
                'metrics': {'experience': 66, 'satisfaction': 45, 'complaints': 67, 'tools': 77},
                'sectors': [{'name': 'القطاع الأول', 'note': None, 'metrics': {'experience': 83, 'satisfaction': 50, 'complaints': None, 'tools': 79}},
                            {'name': 'القطاع الثاني', 'note': 'قيد الدراسة', 'metrics': dict.fromkeys(digital.AXES)}],
                'updates': [{'perspective': 'تجربة المستخدم', 'text': 'اكتمل متطلب توافرية المنصات.'}],
                'detail_sectors': sectors}, ensure_ascii=False), encoding='utf-8')
            prs = Presentation(digital.MASTER)
            digital.populate(prs, digital.load_reviewed(review, pdf))
            deck = root / 'digital.pptx'; prs.save(deck)
            data = messages.facts(deck)
        d = data['digital']
        self.assertEqual(d['metrics'], {'experience': '66%', 'satisfaction': '45%', 'complaints': '67%', 'tools': '77%'})
        self.assertEqual(d['summary_challenges'], [])
        self.assertEqual(len(d['summary_updates']), 1)
        first = d['sectors_detail'][sectors[0]['title']]
        body = [r for r in sectors[0]['rows'] if not digital.is_heading(r)]
        self.assertEqual(sum(len(v) for v in first['rows'].values()), len(body))
        notices.reset()
        short = messages.short_message(data)
        self.assertTrue(any('التحديات' in n['message'] for n in notices.collected()))  # the sector fallback is noted
        lines = short.splitlines()
        self.assertEqual(lines[4], '- مؤشر نضج التجربة الرقمية على المخطط مع وجود تحديات')
        self.assertEqual(lines[5], '[تأخر التقدم: لم يسجل أي تقدم في الملف حتى الآن.]')
        self.assertEqual(lines[-2:], ['', 'مع التحية والتقدير'])
        long = messages.long_draft(data)
        self.assertIn(messages.DISCLAIMER, long)
        self.assertIn('خامساً: الموضوعات التي تتطلب المتابعة والدعم', long)
        self.assertIn('تجربة المستخدم: 66%.', long)
        self.assertNotIn('نسبة الإنجاز لدى', long)  # no automatic per-sector percentage sentences
        self.assertNotIn('قيد الدراسة', long)       # and no note about a sector that is not assessed
        self.assertTrue(long.endswith(messages.LONG_CLOSING + '\n'))
        # Every fixed phrase the script writes is free of machine-sounding patterns (the user's own sentence aside).
        for text in (short, long):
            self.assertEqual([], [f for line in text.splitlines()
                                  for f in wording.review(line.replace(messages.DISCLAIMER, ''), 'x')])
        # The draft is not a finished message: its brackets are reported, and so is an invented number.
        self.assertTrue(any('المسودة' in f for f in messages.check_message(long, data)))
        self.assertTrue(any('91' in f for f in messages.check_message(long + 'بلغت النسبة 91%.\n', data)))
        self.assertTrue(any('عامية' in f for f in messages.check_message('شغالين على الملف.', data)))


if __name__ == '__main__':
    unittest.main()
