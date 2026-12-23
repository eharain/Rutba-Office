// What four kinds of program put on the clipboard as a page, written by hand
// for the paste tests in the shapes those programs use, with made-up words:
// a browser, Word, Google Docs and a mail program. Each holds the same things,
// so that one list of expectations reads all four: a heading, a line with
// bold, italic, underlined, struck-out and coloured words, a link, bullets
// with bullets inside them, a numbered list with a lettered one inside it, a
// table and a picture the clipboard itself carries.

/** A 4 × 3 picture, red, as PNG. */
export const PICTURE = 'iVBORw0KGgoAAAANSUhEUgAAAAQAAAADCAIAAAA7ljmRAAAAEElEQVR4nGP4z8AARwzEcQCukw/x0F8jngAAAABJRU5ErkJggg==';

const FILE_ONLY = 'file:///C:/Users/nobody/AppData/Local/Temp/msohtmlclip1/01/clip_image002.jpg';

/** Copied from a page in a browser: computed styles written on every element. */
const browser = `<html>
<body>
<!--StartFragment--><h2 style="box-sizing: border-box; font-size: 24px; font-weight: 600; color: rgb(31, 35, 40); font-family: Arial, sans-serif; background-color: rgb(255, 255, 255);">Garden notes</h2><p style="margin: 0px 0px 16px; color: rgb(31, 35, 40); font-family: Arial, sans-serif; font-size: 16px; white-space: normal; background-color: rgb(255, 255, 255);">Water the <strong>beans</strong> in the <em>morning</em>, <u>not</u> at <s>noon</s>, says the <span style="color: rgb(192, 0, 0);">red</span> label on <a href="https://example.test/beans?a=1&amp;b=2" style="color: rgb(9, 105, 218); text-decoration: underline;">the packet</a>.</p><ul style="margin: 0px 0px 16px; padding-left: 32px;"><li>Seeds<ul><li>Round ones</li></ul></li><li>Pots</li></ul><ol style="padding-left: 32px;"><li>Dig</li><li>Sow<ol type="a"><li>Two to a hole</li></ol></li><li>Wait</li></ol><table style="border-collapse: collapse;"><thead><tr><th style="border: 1px solid rgb(208, 215, 222); padding: 6px 13px;">Plant</th><th style="border: 1px solid rgb(208, 215, 222); padding: 6px 13px;">Weeks</th></tr></thead><tbody><tr><td style="border: 1px solid rgb(208, 215, 222);">Bean</td><td style="border: 1px solid rgb(208, 215, 222); background-color: rgb(255, 242, 204);">Nine</td></tr></tbody></table><p><img src="data:image/png;base64,${PICTURE}" alt="A red square" width="40" height="30"></p><!--EndFragment-->
</body>
</html>`;

const wordItem = (list, level, mark, words) => `<p class=MsoListParagraphCxSpMiddle style='margin-left:${0.5 * level}in;mso-add-space:auto;text-indent:-.25in;mso-list:l${list} level${level} lfo${list + 1}'><![if !supportLists]><span style='mso-bidi-font-family:Calibri'><span style='mso-list:Ignore'>${mark}<span style='font:7.0pt "Times New Roman"'>&nbsp;&nbsp;&nbsp;&nbsp; </span></span></span><![endif]>${words}<o:p></o:p></p>\n`;

/** Copied from Word: its own markup, lists as paragraphs, styles in the head, conditional comments. */
const word = `<html xmlns:v="urn:schemas-microsoft-com:vml"
xmlns:o="urn:schemas-microsoft-com:office:office"
xmlns:w="urn:schemas-microsoft-com:office:word"
xmlns="http://www.w3.org/TR/REC-html40">
<head>
<meta http-equiv=Content-Type content="text/html; charset=utf-8">
<meta name=ProgId content=Word.Document>
<!--[if gte mso 9]><xml><w:WordDocument><w:View>Normal</w:View></w:WordDocument></xml><![endif]-->
<style>
<!--
 /* Style Definitions */
 p.MsoNormal, li.MsoNormal, div.MsoNormal
	{mso-style-unhide:no; margin-top:0in; margin-bottom:8.0pt; font-size:11.0pt; font-family:"Calibri",sans-serif;}
h2
	{mso-style-next:Normal; font-size:13.0pt; color:#2F5496;}
 /* List Definitions */
 @list l0
	{mso-list-id:101; mso-list-type:hybrid; mso-list-template-ids:1 2 3;}
@list l0:level1
	{mso-level-number-format:bullet; mso-level-text:\\F0B7; font-family:Symbol;}
@list l0:level2
	{mso-level-number-format:bullet; mso-level-text:o; font-family:"Courier New";}
@list l1
	{mso-list-id:102; mso-list-type:hybrid; mso-list-template-ids:4 5 6;}
@list l1:level1
	{mso-level-tab-stop:none; mso-level-number-position:left;}
@list l1:level2
	{mso-level-number-format:alpha-lower; mso-level-tab-stop:none;}
-->
</style>
</head>
<body lang=EN-US style='tab-interval:.5in;word-wrap:break-word'>
<!--StartFragment-->
<h2>Garden notes<o:p></o:p></h2>
<p class=MsoNormal>Water the <b>beans</b> in the <i>morning</i>, <u>not</u> at <s>noon</s>, says the <span style='color:#C00000'>red</span> label on <a href="https://example.test/beans?a=1&amp;b=2">the packet</a>.<o:p></o:p></p>
${wordItem(0, 1, "<span style='font-family:Symbol'>·</span>", 'Seeds')}${wordItem(0, 2, 'o', 'Round ones')}${wordItem(0, 1, "<span style='font-family:Symbol'>·</span>", 'Pots')}${wordItem(1, 1, '1.', 'Dig')}${wordItem(1, 1, '2.', 'Sow')}${wordItem(1, 2, 'a.', 'Two to a hole')}${wordItem(1, 1, '3.', 'Wait')}<table class=MsoTableGrid border=1 cellspacing=0 cellpadding=0 style='border-collapse:collapse;border:none;mso-border-alt:solid windowtext .5pt'>
 <tr style='mso-yfti-irow:0'>
  <td width=200 valign=top style='width:150.0pt;border:solid windowtext 1.0pt;padding:0in 5.4pt'><p class=MsoNormal><b>Plant<o:p></o:p></b></p></td>
  <td width=100 valign=top style='width:75.0pt;border:solid windowtext 1.0pt;border-left:none'><p class=MsoNormal><b>Weeks<o:p></o:p></b></p></td>
 </tr>
 <tr style='mso-yfti-irow:1;mso-yfti-lastrow:yes'>
  <td width=200 style='border:solid windowtext 1.0pt;border-top:none'><p class=MsoNormal>Bean<o:p></o:p></p></td>
  <td width=100 style='border:solid windowtext 1.0pt;background:#FFF2CC'><p class=MsoNormal>Nine<o:p></o:p></p></td>
 </tr>
</table>
<p class=MsoNormal><!--[if gte vml 1]><v:shape id="x" style='width:30pt'><v:imagedata src="${FILE_ONLY}"/></v:shape><![endif]--><![if !vml]><img width=40 height=30 src="data:image/png;base64,${PICTURE}" alt="A red square" v:shapes="x"><![endif]><o:p></o:p></p>
<!--EndFragment-->
</body>
</html>`;

const docsSpan = (words, more = '') => `<span style="font-size:11pt;font-family:Arial,sans-serif;color:#000000;background-color:transparent;font-weight:400;font-style:normal;font-variant:normal;text-decoration:none;vertical-align:baseline;white-space:pre;white-space:pre-wrap;${more}">${words}</span>`;
const docsItem = (level, kind, words, inner = '') => `<li dir="ltr" style="list-style-type:${kind};font-size:11pt;font-family:Arial,sans-serif;color:#000000;font-weight:400;" aria-level="${level}"><p dir="ltr" style="line-height:1.38;margin-top:0pt;margin-bottom:0pt;" role="presentation">${docsSpan(words)}</p></li>${inner}`;

/** Copied from Google Docs: all of it in a bold tag that is not bold, inner lists beside their item. */
const googleDocs = `<meta charset='utf-8'><meta charset="utf-8"><b style="font-weight:normal;" id="docs-internal-guid-00000000-7fff-0000-0000-000000000000"><h2 dir="ltr" style="line-height:1.38;margin-top:18pt;margin-bottom:6pt;">${docsSpan('Garden notes', 'font-size:16pt;')}</h2><p dir="ltr" style="line-height:1.38;margin-top:0pt;margin-bottom:0pt;">${docsSpan('Water the ')}${docsSpan('beans', 'font-weight:700;')}${docsSpan(' in the ')}${docsSpan('morning', 'font-style:italic;')}${docsSpan(', ')}${docsSpan('not', 'text-decoration:underline;')}${docsSpan(' at ')}${docsSpan('noon', 'text-decoration:line-through;')}${docsSpan(', says the ')}${docsSpan('red', 'color:#c00000;')}${docsSpan(' label on ')}<a href="https://example.test/beans?a=1&amp;b=2" style="text-decoration:none;">${docsSpan('the packet', 'color:#1155cc;text-decoration:underline;')}</a>${docsSpan('.')}</p><ul style="margin-top:0;margin-bottom:0;padding-inline-start:48px;">${docsItem(1, 'disc', 'Seeds', `<ul style="margin-top:0;">${docsItem(2, 'circle', 'Round ones')}</ul>`)}${docsItem(1, 'disc', 'Pots')}</ul><ol style="margin-top:0;">${docsItem(1, 'decimal', 'Dig')}${docsItem(1, 'decimal', 'Sow', `<ol>${docsItem(2, 'lower-alpha', 'Two to a hole')}</ol>`)}${docsItem(1, 'decimal', 'Wait')}</ol><div dir="ltr" style="margin-left:0pt;" align="left"><table style="border:none;border-collapse:collapse;"><colgroup><col width="200" /><col width="100" /></colgroup><tbody><tr style="height:0pt"><td style="border-left:solid #000000 1pt;border-right:solid #000000 1pt;border-bottom:solid #000000 1pt;border-top:solid #000000 1pt;vertical-align:top;padding:5pt;"><p dir="ltr">${docsSpan('Plant', 'font-weight:700;')}</p></td><td style="border:solid #000000 1pt;"><p dir="ltr">${docsSpan('Weeks', 'font-weight:700;')}</p></td></tr><tr><td style="border:solid #000000 1pt;"><p dir="ltr">${docsSpan('Bean')}</p></td><td style="border:solid #000000 1pt;background-color:#fff2cc;"><p dir="ltr">${docsSpan('Nine')}</p></td></tr></tbody></table></div><p dir="ltr"><span style="border:none;display:inline-block;overflow:hidden;width:40px;height:30px;"><img src="data:image/png;base64,${PICTURE}" alt="A red square" width="40" height="30" style="margin-left:0px;margin-top:0px;" /></span></p></b><br class="Apple-interchange-newline">`;

/** Copied from a message in a mail program: old tags, every line a div, a quoted answer's furniture. */
const mail = `<html><head><style type="text/css">.gmail_quote { margin: 0 } </style></head><body><!--StartFragment--><div dir="ltr"><h2>Garden notes</h2><div>Water the <b>beans</b> in the <i>morning</i>, <u>not</u> at <strike>noon</strike>, says the <font color="#C00000">red</font> label on <a href="https://example.test/beans?a=1&amp;b=2" target="_blank" rel="noopener">the packet</a>.</div><div><ul><li>Seeds</li><ul><li>Round ones</li></ul><li>Pots</li></ul></div><div><ol><li>Dig</li><li>Sow</li><ol type="a"><li>Two to a hole</li></ol><li>Wait</li></ol></div><table border="1" cellpadding="4" cellspacing="0"><tbody><tr><td width="200"><b>Plant</b></td><td width="100"><b>Weeks</b></td></tr><tr><td>Bean</td><td bgcolor="#FFF2CC">Nine</td></tr></tbody></table><div><img src="data:image/png;base64,${PICTURE}" alt="A red square" width="40" height="30"></div><img src="https://track.example.test/open.gif" width="1" height="1" alt=""></div><!--EndFragment--></body></html>`;

/** The same copy as each program's plain words, beside its page. */
export const WORDS = 'Garden notes\r\nWater the beans in the morning, not at noon, says the red label on the packet.\r\nSeeds\r\nRound ones\r\nPots\r\nDig\r\nSow\r\nTwo to a hole\r\nWait\r\nPlant\tWeeks\r\nBean\tNine\r\n';

export const SAMPLES = { browser, word, 'google docs': googleDocs, mail };

/** The page as Windows keeps it: behind lines that say where it begins and ends. */
export const onWindows = (html) => `Version:0.9\r\nStartHTML:0000000105\r\nEndHTML:${String(105 + html.length).padStart(10, '0')}\r\nStartFragment:0000000141\r\nEndFragment:0000000999\r\nSourceURL:https://example.test/garden\r\n${html}\0`;
