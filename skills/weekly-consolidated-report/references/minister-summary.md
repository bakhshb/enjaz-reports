# Minister messages (رسالتا معالي الوزير)

After the final report is delivered, reply with two Arabic messages to the Minister, each in its own fenced code block (```` ```text ````) so the user can copy it, and save both as text files next to the report:

1. the **short message** (`رسالة معالي الوزير - مختصرة.txt`), and
2. the **long message** (`رسالة معالي الوزير - مفصلة.txt`).

Write nothing inside a code block except the message.

## Source

Both messages are built only from the delivered report. Run:

```bash
uv run scripts/minister_messages.py --report "<delivered.pptx>"
```

It reads the delivered PPTX (never the Excel or PDF inputs) and writes next to it:

- `<report>.message-facts.json`: every count, table row, percentage, note and challenge the messages may use;
- `<report>.short-message.draft.txt`: the short message with every point written; the challenge lines under the digital point are drafts in `[…]`;
- `<report>.long-message.draft.txt`: the long message with every fixed and counted part written (salutation, date, section headings, counts sentences with number–noun agreement, the four percentages, the user's sentence about them, the closing). The parts in `[…]` are left to write;
- `<report>.message-facts.json.notices.json`: the notices of this run, when there are any. Repeat each one in the reply.

Never change a number, date or count the script wrote, and never add a fact, number or name that is not in the facts file. When the report is rebuilt, run the script again on the new report.

When both messages are written, check them before sending:

```bash
uv run scripts/minister_messages.py --report "<delivered.pptx>" --check "<long message.txt>" --check "<short message.txt>"
```

The check lists, line by line: a bracket or «…» left from the draft, a number that is not in the facts file, a colloquial word, a machine-sounding phrase, a dash or other markup, a word in Latin letters that the report itself does not use, and any break of the skeleton below (the opening and closing lines, the section headings and their order, the user's sentence about the percentages, a line that starts with «-» or «1.» in the long message). Fix every finding yourself and run it again; do not ask the user.

## Structure

The structure of both messages was set by the user on 5 December 2026 from his own two messages; his style wins over the wording rules below where they differ. `minister-golden.txt` in this folder holds both messages in that exact shape with synthetic content: the script's drafts and `--check` are tested against it, and it is the reference for blank lines, headings and fixed wording. Read it before writing.

## Wording

The Minister reads these messages as he reads a memo from his office: formal government Arabic written by a person. فصحى رسمية، جمل خبرية قصيرة، بلا عامية. Plain text only: no Markdown, emoji or tables.

Write each line so that it states one fact from the report:

- Start with what happened or what the number is: «اكتمل…»، «اعتمد…»، «بلغت نسبة الإنجاز…»، «تأخر…»، «يجري العمل على…». A line may also start with a verbal noun («استكمال…»، «عدم التوصل…») or «تم», as the user writes them.
- Keep the report's own names, as the report writes them (a company name or an address stays as it is). One name for one thing through the whole message: «مشاريع سهيل» stays «مشاريع سهيل», a sector keeps the name the report gives it.
- Keep every number, date and percentage as the report shows it. No «نحو» or «قرابة», no rounding.
- Join with «و» and «ثم». A line that needs more than two clauses is two lines.
- Say a need as a need.

Never write the patterns below. They are what makes a text read as machine-written. `report_common/wording.py` catches the common ones («يعكس»، «بالإضافة إلى» at the start of a sentence، «ليس فقط … بل»، «يشار إلى أن»، «ختاما»), but the list in this file is what you follow, and a clean check does not replace rereading the text. The one exception is the user's own fixed sentence «وتعكس هذه النسب …», which the script writes and the check does not review.

| Pattern | Examples | Write instead |
| --- | --- | --- |
| Inflated importance | «يعدّ من أبرز»، «يلعب دورا محوريا»، «حيوي»، «جوهري»، «رائد»، «نقلة نوعية» | the fact and its number |
| A tail the report did not state | «، مما يعكس…»، «، مما يسهم في…»، «، ما يؤكد…» | end the sentence at the fact |
| Lead-ins | «تجدر الإشارة»، «لا يخفى»، «من المهم الإشارة»، «في إطار الجهود»، «في ظل»، «حرصا على» | the information itself |
| Sentence openers | «علاوة على ذلك»، «بالإضافة إلى ذلك» | start with the subject |
| Continuity filler | «تتضافر الجهود» | what was done and its percentage |
| The challenge formula | «رغم … إلا أنه يواجه تحديات» then a hopeful line | the obstacle alone |
| Denying what no one said | «ليس مجرد … بل …» | what it is |
| Closing summaries | «في الختام»، «خلاصة القول»، «باختصار» | nothing; the closing line is fixed |
| Vague sources | «يرى المختصون»، «يشير المراقبون» | the entity by name, or leave it out |
| Dashes | the long and the short dash | a comma, a full stop or brackets |

Do not line up three adjectives or three short phrases for effect, and do not use a new name for the same thing to avoid repeating a word; repeat the word. «رحلة الحاج» and «رحلة المستفيد» are the ministry's own terms and are fine.

## Message 1: short

```text
معالي الوزير حفظه الله
- <المهام>
- <المعاملات>
- <مشاريع سهيل>
- مؤشر نضج التجربة الرقمية على المخطط مع وجود تحديات        (digital model only, no full stop)
<الموضوع>: <الوصف>
<الموضوع>: <الوصف>

مع التحية والتقدير
```

The blank line before the closing is always there. The four points start with «- »; the challenge lines do not. The script applies these rules:

- **المهام**: no delayed or suspended task → «جميع المهام المسندة من <مصادر المهام> على المخطط.», the sources taken from the report's «تفاصيل المهام (…)» titles; otherwise «المهام المسندة من <مصادر المهام> على المخطط، عدا <العدد> متأخرة/معلقة.»
- **المعاملات**: «لا توجد معاملات متأخرة.», or «توجد <العدد> معاملات متأخرة.»
- **مشاريع سهيل**: «مشاريع سهيل على المخطط.», or «مشاريع سهيل على المخطط، عدا <العدد> متأخرة/لم تبدأ.»
- **مؤشر نضج التجربة الرقمية**: with no challenge, «- مؤشر نضج التجربة الرقمية على المخطط.» and nothing under it. With challenges, the line without a full stop, then one line per challenge. The standard model has no digital point.

The challenge lines come from the «التحديات» table on the digital summary slide when the delivered deck has one (a hand-edited deck may). When it has none, the draft takes the sectors' challenges from the detail slides and records a notice: cut them to the main challenges. The draft writes each as `[<source text>]`. Rewrite each into one line «الموضوع: الوصف» with no dash and nothing the report does not say; one source row that has two subjects becomes two lines. Draft lines left in brackets fail the check.

## Message 2: long

No «-» bullets and no «1.» numbering anywhere. A heading is followed at once by its content (no blank line between them); a blank line separates the sections.

```text
السلام عليكم ورحمة الله وبركاته،

أرفع لمعاليكم ملخص تقرير الإنجاز الأسبوعي المحدث بتاريخ <تاريخ الغلاف>م، والمتضمن مستجدات المهام المسندة، ومشاريع سهيل، والمعاملات، ومؤشر نضج التجربة الرقمية، وذلك على النحو الآتي:

أولاً: المهام المسندة
<جملة العدد>
المهام المنجزة:
<الجهة>: <ما تم>
(ثم «المهام المتأخرة:» و«المهام المعلقة:» بالشكل نفسه إن وجدت)

ثانياً: مشاريع سهيل
<جملة العدد>
أبرز المستجدات:
<المشروع>: <التحديث>
(ثم «المشاريع المتأخرة:» إن وجدت)
<لم تُرصد أي تحديات ضمن تقرير مشاريع سهيل لهذا الأسبوع.>   (or «أبرز التحديات:» then <المشروع>: <التحدي> lines)

ثالثاً: المعاملات
<جملة العدد>

رابعاً: مؤشر نضج التجربة الرقمية
بلغت نسب الإنجاز في مناظير المؤشر:
تجربة المستخدم: <النسبة>.
رضا المستفيد: <النسبة>.
التعامل مع الشكاوى: <النسبة>.
التقنيات والأدوات: <النسبة>.
وتعكس هذه النسب مستوى التقدم في استكمال المتطلبات والأدلة ورفع الجاهزية، ولا تمثل نتائج التقييم النهائي للمؤشر.
أبرز المستجدات:
<المنظور>: <المستجدات>        (a line for each of the four perspectives)
أبرز التحديات القائمة:
<الموضوع>: <الوصف>

خامساً: الموضوعات التي تتطلب المتابعة والدعم
<الطلبات، أو جملة عدم وجودها>

وتفضلوا معاليكم بقبول خالص التحية والتقدير
```

The closing line has no full stop and the message does not start with «معالي الوزير حفظه الله». For the `standard` model the intro lists «مستجدات المهام المسندة، ومشاريع سهيل، والمعاملات، وذلك على النحو الآتي:», the digital section is left out and the support section becomes «رابعاً»; the script numbers the sections.

The counts sentences are the user's: «بلغ إجمالي المهام 18 مهمة، تم إنجاز 4 مهام، فيما تسير 14 مهمة وفق المخطط، دون وجود مهام متأخرة أو معلقة.»; «بلغ إجمالي المشاريع 19 مشروعاً، منها 8 مشاريع مكتملة و11 مشروعاً تسير وفق المخطط، دون وجود مشاريع متأخرة.»; the same for transactions. The script writes them from the report's counts with the Arabic agreement for 1, 2, 3 to 10 and 11 and more; a non-zero delayed, suspended or not-started count is written in the same style and leaves the «دون وجود» tail. Never rewrite them.

What the agent writes in the `[…]` parts:

- **Completed, delayed and suspended tasks**: one line per row, `[<الجهة>: <المهمة والملاحظة>]` in the draft, rewritten into one line «الجهة: ما تم». Correct grammar, keep the meaning and every number and date. Where the source sentence says «تم + مصدر» it may stay; fix only its agreement («تمت مشاركة … مع مركز»).
- **Suhail «أبرز المستجدات», delayed projects and challenges**: one line per row of the report's tables, in order, «المشروع: …» with no dash. Condense the update into one or two formal sentences; keep its dates, counts and targets, drop the «تاريخ التحديث» line. With no challenge row, the script's sentence «لم تُرصد أي تحديات …» stays with no heading.
- **Digital «أبرز المستجدات»**: one line per perspective, from the facts file (summary updates, sector updates and the most telling requirement rows of that perspective). A sector's percentage is written here only when it makes the update clear; the script writes no per-sector list, and no note about a sector that is not assessed.
- **Digital «أبرز التحديات القائمة»**: one line «الموضوع: الوصف» per challenge, grouped by subject and not by perspective; a sector's percentage may appear inside a challenge about that sector. When the report has no challenge at all, write «لم يتضمن التقرير تحديات قائمة.»
- **Support**: with rows in the report, the script writes one line per request, «<المهمة> (<القطاع>): <طلب الدعم>». With none, the digital model gets «لم يتضمن التقرير طلبات دعم مرفوعة لمعاليكم، إلا أن استكمال العمل على مؤشر نضج التجربة الرقمية يتطلب ما يلي:» and under it one line per need taken from the report's challenges; when the report calls for nothing, keep only the first clause: «لم يتضمن التقرير طلبات دعم مرفوعة لمعاليكم.» The standard model gets that sentence.

### Empty sections

| Case | Sentence |
| --- | --- |
| No completed tasks | لا توجد مهام منجزة ضمن التقرير. |
| No Suhail updates | لم يتضمن التقرير مستجدات لمشاريع سهيل. |
| No Suhail challenges | لم تُرصد أي تحديات ضمن تقرير مشاريع سهيل لهذا الأسبوع. |
| No support request | لم يتضمن التقرير طلبات دعم مرفوعة لمعاليكم. |
| A zero total | لم يتضمن التقرير مهام. / لم يتضمن التقرير مشاريع لسهيل. / لم يتضمن التقرير معاملات. |

Delayed and suspended task blocks and the delayed-project block appear only when the report has rows for them; their absence is already stated in the counts sentence.
