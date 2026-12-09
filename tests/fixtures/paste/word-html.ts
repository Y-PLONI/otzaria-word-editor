/**
 * מה ש-Word שם בלוח כ-`text/html` (CF_HTML, כפי ש-Chrome מוסר אותו), ומה ש-
 * `doc.clipboard.parse` של superdoc 2.37 בונה ממנו.
 *
 * ה-HTML נוצר ב-Word 365 (שמירה כ-HTML של מסמך עם הפסקאות האלה) וקוצר: מתוך
 * ה-`<style>` נשארו הגדרת גופן אחת, כלל ה-MsoNormal ו-`@page` — כלומר גם
 * הכללים שאינם נוגעים לכיוון, שהקורא צריך לדלג עליהם. התכניות הן הפלט של
 * `parse` על ה-HTML המלא, כפי שנמדד על ה-dist הארוז (issue #170), בלי ה-
 * `sourcePath` של הריצות, שאין לו תפקיד כאן. הכיוון (`dir=RTL`,
 * `direction:rtl`) אינו נשמר בהן, ו-`alignment` הוא ה-`text-align` הפיזי של
 * ה-CSS.
 */

const FONT_FACE = `@font-face
	{font-family:Calibri;
	panose-1:2 15 5 2 2 2 4 3 2 4;
	mso-font-charset:0;}`;

const PAGE = `@page WordSection1
	{size:595.3pt 841.9pt;
	margin:72.0pt 72.0pt 72.0pt 72.0pt;
	mso-header-margin:35.4pt;}
div.WordSection1
	{page:WordSection1;}`;

/** ה-MsoNormal של Word עברי: הכיוון והיישור יושבים בכלל ה-class. */
const NORMAL_RTL = `p.MsoNormal, li.MsoNormal, div.MsoNormal
	{mso-style-unhide:no;
	margin-top:0cm;
	margin-right:0cm;
	margin-bottom:8.0pt;
	margin-left:0cm;
	text-align:right;
	line-height:115%;
	direction:rtl;
	unicode-bidi:embed;
	font-size:12.0pt;
	font-family:"Calibri",sans-serif;
	mso-bidi-font-family:Arial;}`;

/** ה-MsoNormal של Word שברירת המחדל שלו LTR: בלי כיוון ובלי יישור. */
const NORMAL_LTR = `p.MsoNormal, li.MsoNormal, div.MsoNormal
	{mso-style-unhide:no;
	margin-top:0cm;
	margin-right:0cm;
	margin-bottom:8.0pt;
	margin-left:0cm;
	line-height:115%;
	font-size:12.0pt;
	font-family:"Calibri",sans-serif;
	mso-bidi-font-family:Arial;}`;

function cfHtml(normal: string, fragment: string): string {
  return `<html xmlns:o="urn:schemas-microsoft-com:office:office"
xmlns:w="urn:schemas-microsoft-com:office:word"
xmlns="http://www.w3.org/TR/REC-html40">

<head>
<meta http-equiv=Content-Type content="text/html; charset=utf-8">
<meta name=Generator content="Microsoft Word 15">
<style>
<!--
 /* Font Definitions */
 ${FONT_FACE}
 /* Style Definitions */
 ${normal}
${PAGE}
-->
</style>
</head>

<body lang=EN-US style='tab-interval:36.0pt;word-wrap:break-word'>
<!--StartFragment-->

${fragment}

<!--EndFragment-->
</body>

</html>`.replace(/\n/g, '\r\n');
}

const HE_SPAN = `<span lang=HE style='font-family:"Arial",sans-serif;
mso-ascii-font-family:Calibri;mso-hansi-font-family:Calibri;mso-bidi-theme-font:minor-bidi'>`;

/** Word עברי (Normal = RTL): שתי פסקאות עבריות מיושרות לימין, `dir=RTL` על כל אחת. */
export const WORD_RTL_NORMAL_HTML = cfHtml(
  NORMAL_RTL,
  `<p class=MsoNormal dir=RTL>${HE_SPAN}שלום
עולם, (בדיקה) 123.<o:p></o:p></span></p>

<p class=MsoNormal dir=RTL>${HE_SPAN}שורה
שנייה: </span><span dir=LTR>ABC</span><span dir=RTL></span>${HE_SPAN}<span dir=RTL></span> טקסט.</span></p>`,
);

/** Word שה-Normal שלו LTR: הכיוון והיישור של הפסקה העברית ב-`style` שלה. */
export const WORD_LTR_NORMAL_HTML = cfHtml(
  NORMAL_LTR,
  `<p class=MsoNormal dir=RTL style='text-align:right;direction:rtl;unicode-bidi:
embed'>${HE_SPAN}שלום עולם,
(בדיקה) 123</span><span dir=LTR></span><span dir=LTR><span dir=LTR></span>.</span></p>

<p class=MsoNormal dir=RTL style='text-align:right;direction:rtl;unicode-bidi:
embed'>${HE_SPAN}שורה שנייה</span><span
dir=LTR></span><span dir=LTR><span dir=LTR></span>: ABC </span>${HE_SPAN}טקסט</span><span dir=LTR></span><span dir=LTR><span
dir=LTR></span>.</span></p>`,
);

/** פסקה בלי `dir` ובלי `style`: הכיוון מגיע רק מכלל ה-MsoNormal שב-`<style>`. */
export const WORD_CLASS_ONLY_HTML = cfHtml(
  NORMAL_RTL,
  `<p class=MsoNormal>${HE_SPAN}שלום עולם.</span></p>

<p class=MsoNormal>${HE_SPAN}שורה שנייה.</span></p>`,
);

/**
 * Word עברי עם ארבעת היישורים ושתי פסקאות אנגליות LTR. כך Word כותב אותן:
 * היישור בפסקה העברית „לשמאל” הוא `text-align:left` (לצד `align=right`
 * הסותר, שה-`style` גובר עליו), והפסקאות האנגליות דורסות את ה-`direction`
 * של ה-class ב-`style` שלהן.
 */
export const WORD_MIXED_HTML = cfHtml(
  NORMAL_RTL,
  `<p class=MsoNormal dir=RTL>${HE_SPAN}פסקה מיושרת לימין.</span></p>

<p class=MsoNormal align=center dir=RTL style='text-align:center'>${HE_SPAN}פסקה
ממורכזת.</span></p>

<p class=MsoNormal dir=RTL style='text-align:justify'>${HE_SPAN}פסקה
מיושרת לשני הצדדים.</span></p>

<p class=MsoNormal align=right dir=RTL style='text-align:left'>${HE_SPAN}פסקה
מיושרת לשמאל.</span></p>

<p class=MsoNormal align=right dir=LTR style='text-align:right;direction:ltr;
unicode-bidi:embed'><span style='mso-bidi-font-family:Arial'>English paragraph A.</span></p>

<p class=MsoNormal dir=LTR style='text-align:left;direction:ltr;unicode-bidi:
embed'><span style='mso-bidi-font-family:Arial'>English paragraph B.</span></p>`,
);

/** Word אנגלי (Normal = LTR): שתי פסקאות LTR, לשמאל ולשני הצדדים. */
export const WORD_ENGLISH_HTML = cfHtml(
  NORMAL_LTR,
  `<p class=MsoNormal dir=LTR>English paragraph, left aligned.</p>

<p class=MsoNormal dir=LTR style='text-align:justify'>English paragraph, justified on both sides.</p>`,
);

/** בלי `<style>` ובלי CSS בפסקה — `dir=RTL` בלבד, ולכן `parse` אינו מחזיר `paragraphProps`. */
export const BARE_DIR_RTL_HTML = `<html><body><!--StartFragment--><p class=MsoNormal dir=RTL><span lang=HE>שלום
עולם.</span></p>
<p class=MsoNormal dir=RTL><span lang=HE>שורה שנייה.</span></p><!--EndFragment--></body></html>`.replace(/\n/g, '\r\n');

/* ------------------------------------------------------------------ */
/* מה ש-parse מחזיר                                                    */
/* ------------------------------------------------------------------ */

const WORD_SPACING = { before: 0, after: 8, line: 1.15, lineRule: 'auto' } as const;
const WORD_INDENT = { right: 0, left: 0 } as const;

function wordProps(alignment?: 'left' | 'center' | 'right' | 'justify') {
  return { ...(alignment ? { alignment } : {}), indent: { ...WORD_INDENT }, spacing: { ...WORD_SPACING } };
}

function plan(blocks: unknown[]) {
  return {
    fragment: { kind: 'superdoc.clipboard.fragment', version: 'v2.1', blocks, diagnostics: [] },
    diagnostics: [],
    summary: { sourceKind: 'html', blockCount: blocks.length, assetCount: 0, imageRefCount: 0, plainFallback: false },
  };
}

/**
 * ה-parse מוסיף בלוק ריק בסוף כשה-`text/plain` שלצד ה-HTML מסתיים בשורה חדשה —
 * כמו בהעתקה מ-Word שכוללת את סימן הפסקה האחרונה.
 */
const TAIL = { kind: 'paragraph', runs: [] };

const arial = { fontSizePt: 12, fontFamily: 'Arial' };
const calibri = { fontSizePt: 12, fontFamily: 'Calibri' };

/** `parse(WORD_RTL_NORMAL_HTML)`: שתי פסקאות `right`, בלי כיוון. */
export function wordHebrewPlan() {
  return plan([
    { kind: 'paragraph', sourcePath: [0], paragraphProps: wordProps('right'), runs: [{ text: 'שלום עולם, (בדיקה) 123.', marks: arial }] },
    {
      kind: 'paragraph',
      sourcePath: [1],
      paragraphProps: wordProps('right'),
      runs: [{ text: 'שורה שנייה: ', marks: arial }, { text: 'ABC', marks: calibri }, { text: ' טקסט.', marks: arial }],
    },
    TAIL,
  ]);
}

/**
 * `parse(WORD_LTR_NORMAL_HTML)`: אותן פסקאות, והריצות מפוצלות לפי ה-`span`-ים של
 * Word (הנקודה וה-ABC ב-Calibri של ה-Normal) — ושוב בלי כיוון.
 */
export function wordLtrNormalPlan() {
  return plan([
    {
      kind: 'paragraph',
      sourcePath: [0],
      paragraphProps: wordProps('right'),
      runs: [{ text: 'שלום עולם, (בדיקה) 123', marks: arial }, { text: '.', marks: calibri }],
    },
    {
      kind: 'paragraph',
      sourcePath: [1],
      paragraphProps: wordProps('right'),
      runs: [
        { text: 'שורה שנייה', marks: arial },
        { text: ': ABC ', marks: calibri },
        { text: 'טקסט', marks: arial },
        { text: '.', marks: calibri },
      ],
    },
    TAIL,
  ]);
}

export function wordClassOnlyPlan() {
  return plan([
    { kind: 'paragraph', sourcePath: [0], paragraphProps: wordProps('right'), runs: [{ text: 'שלום עולם.', marks: arial }] },
    { kind: 'paragraph', sourcePath: [1], paragraphProps: wordProps('right'), runs: [{ text: 'שורה שנייה.', marks: arial }] },
    TAIL,
  ]);
}

export function wordMixedPlan() {
  return plan([
    { kind: 'paragraph', sourcePath: [0], paragraphProps: wordProps('right'), runs: [{ text: 'פסקה מיושרת לימין.', marks: arial }] },
    { kind: 'paragraph', sourcePath: [1], paragraphProps: wordProps('center'), runs: [{ text: 'פסקה ממורכזת.', marks: arial }] },
    { kind: 'paragraph', sourcePath: [2], paragraphProps: wordProps('justify'), runs: [{ text: 'פסקה מיושרת לשני הצדדים.', marks: arial }] },
    { kind: 'paragraph', sourcePath: [3], paragraphProps: wordProps('left'), runs: [{ text: 'פסקה מיושרת לשמאל.', marks: arial }] },
    { kind: 'paragraph', sourcePath: [4], paragraphProps: wordProps('right'), runs: [{ text: 'English paragraph A.', marks: calibri }] },
    { kind: 'paragraph', sourcePath: [5], paragraphProps: wordProps('left'), runs: [{ text: 'English paragraph B.', marks: calibri }] },
    TAIL,
  ]);
}

export function wordEnglishPlan() {
  return plan([
    { kind: 'paragraph', sourcePath: [0], paragraphProps: wordProps(), runs: [{ text: 'English paragraph, left aligned.', marks: calibri }] },
    { kind: 'paragraph', sourcePath: [1], paragraphProps: wordProps('justify'), runs: [{ text: 'English paragraph, justified on both sides.', marks: calibri }] },
    TAIL,
  ]);
}

export function bareDirRtlPlan() {
  return plan([
    { kind: 'paragraph', sourcePath: [0], runs: [{ text: 'שלום עולם.' }] },
    { kind: 'paragraph', sourcePath: [1], runs: [{ text: 'שורה שנייה.' }] },
    TAIL,
  ]);
}
