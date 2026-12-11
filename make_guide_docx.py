#!/usr/bin/env python3
"""Build the trilingual how-to-update guide for the RAC reminder register."""

import os

from docx import Document
from docx.enum.text import WD_ALIGN_PARAGRAPH
from docx.oxml.ns import qn
from docx.shared import Pt, RGBColor, Inches

# The register's own address. Not hard-coded: a sheet id identifies a real
# department's records, so it is passed in rather than published.
#   RAC_SHEET_URL="https://docs.google.com/spreadsheets/d/<id>/edit" python3 make_guide_docx.py
SHEET_URL = os.environ.get(
    "RAC_SHEET_URL",
    "https://docs.google.com/spreadsheets/d/YOUR_SHEET_ID_HERE/edit")

# Likewise the office address the copies land in, and who the guide is for.
OFFICE_EMAIL = os.environ.get("RAC_OFFICE_EMAIL", "phd-office@example.ac.in")
PREPARED_FOR = os.environ.get("RAC_PREPARED_FOR",
                              "the Coordinator, Ph.D. Programme")
PREPARED_DATE = os.environ.get("RAC_PREPARED_DATE", "")
OUT = "RAC Reminder - How to Update the Register.docx"

NAVY = RGBColor(0x1F, 0x3A, 0x5F)
GREY = RGBColor(0x55, 0x55, 0x55)

doc = Document()
for s in doc.sections:
    s.left_margin = s.right_margin = Inches(0.9)
    s.top_margin = s.bottom_margin = Inches(0.8)

normal = doc.styles["Normal"]
normal.font.name = "Calibri"
normal.font.size = Pt(10.5)


def setfont(run, name="Calibri"):
    """Apply the font to latin AND complex-script slots (needed for Indic)."""
    run.font.name = name
    rpr = run._element.get_or_add_rPr()
    rf = rpr.find(qn("w:rFonts"))
    if rf is None:
        rf = rpr.makeelement(qn("w:rFonts"), {})
        rpr.append(rf)
    for attr in ("w:ascii", "w:hAnsi", "w:cs", "w:eastAsia"):
        rf.set(qn(attr), name)


def set_cs(run, size_pt=None, bold=False):
    """Word sizes complex scripts (Malayalam, Devanagari) from w:szCs / w:bCs,
    not w:sz - without these the Indic text ignores the size and weight."""
    rpr = run._element.get_or_add_rPr()
    if size_pt is not None:
        sz = rpr.makeelement(qn("w:szCs"), {})
        sz.set(qn("w:val"), str(int(size_pt * 2)))
        rpr.append(sz)
    if bold:
        b = rpr.makeelement(qn("w:bCs"), {})
        b.set(qn("w:val"), "1")
        rpr.append(b)


def para(text="", size=10.5, bold=False, color=None, font="Calibri",
         space_after=6, align=None, indent=None):
    p = doc.add_paragraph()
    if align:
        p.alignment = align
    p.paragraph_format.space_after = Pt(space_after)
    if indent:
        p.paragraph_format.left_indent = Inches(indent)
    if text:
        r = p.add_run(text)
        r.bold = bold
        r.font.size = Pt(size)
        if color:
            r.font.color.rgb = color
        setfont(r, font)
        set_cs(r, size, bold)
    return p


def rule():
    p = doc.add_paragraph()
    p.paragraph_format.space_before = Pt(2)
    p.paragraph_format.space_after = Pt(8)
    pbdr = p._p.get_or_add_pPr().makeelement(qn("w:pBdr"), {})
    bot = pbdr.makeelement(qn("w:bottom"), {})
    for k, v in (("w:val", "single"), ("w:sz", "6"),
                 ("w:space", "1"), ("w:color", "BFC8D4")):
        bot.set(qn(k), v)
    pbdr.append(bot)
    p._p.get_or_add_pPr().append(pbdr)


def lang_heading(text, font="Calibri"):
    para(text, size=15, bold=True, color=NAVY, font=font, space_after=2)
    rule()


def section(num, title, font="Calibri"):
    para(f"{num}.  {title}", size=11.5, bold=True, color=NAVY,
         font=font, space_after=3)


def bullet(text, font="Calibri"):
    para("•  " + text, font=font, space_after=3, indent=0.18)


def link(p, url, label=None):
    """Real clickable hyperlink."""
    part = p.part
    r_id = part.relate_to(
        url,
        "http://schemas.openxmlformats.org/officeDocument/2006/relationships/hyperlink",
        is_external=True)
    h = p._p.makeelement(qn("w:hyperlink"), {})
    h.set(qn("r:id"), r_id)
    run = p.add_run()
    run.text = label or url
    run.font.color.rgb = RGBColor(0x0B, 0x4F, 0xA8)
    run.font.underline = True
    run.font.size = Pt(10.5)
    setfont(run)
    set_cs(run, 10.5)
    h.append(run._element)
    p._p.append(h)
    return p


# ------------------------------------------------------------------ cover
para("Department of Physical Education", size=11, bold=True, color=GREY,
     align=WD_ALIGN_PARAGRAPH.CENTER, space_after=1)
para("Guru Ghasidas Vishwavidyalaya, Bilaspur (C.G.)", size=10, color=GREY,
     align=WD_ALIGN_PARAGRAPH.CENTER, space_after=12)
para("Ph.D. Six-Monthly (RAC) Reminder System", size=19, bold=True, color=NAVY,
     align=WD_ALIGN_PARAGRAPH.CENTER, space_after=2)
para("How to keep the register up to date", size=12, color=GREY,
     align=WD_ALIGN_PARAGRAPH.CENTER, space_after=2)
para("രജിസ്റ്റർ എങ്ങനെ പുതുക്കാം   ·   रजिस्टर कैसे अपडेट करें",
     size=11, color=GREY, font="Nirmala UI",
     align=WD_ALIGN_PARAGRAPH.CENTER, space_after=14)

p = para("The one file that matters / ഏക പ്രധാന ഫയൽ / बस यही एक file:",
         bold=True, font="Nirmala UI", space_after=2)
p = doc.add_paragraph()
p.paragraph_format.space_after = Pt(14)
link(p, SHEET_URL, "RAC Master – Scholar Details (Google Sheet)")

doc.add_page_break()

# ------------------------------------------------------------------ ENGLISH
lang_heading("English")

section(1, "What the system does")
para("Every day at about 9:00 a.m. a script running on Google's servers reads the "
     "register and e-mails each supervisor 15 days before a scholar's six-monthly "
     "(RAC) presentation. If a presentation is more than 10 days past its date and "
     "has not been marked complete, a reminder goes out and repeats every 30 days "
     "until the register is updated. A copy of every reminder also arrives in the "
     f"{OFFICE_EMAIL} inbox.")
para("Nothing runs on anybody's computer. Whose laptop is switched on or off makes "
     "no difference, and reformatting a machine does not affect it.", space_after=10)

section(2, "The one file that matters")
p = para("The reminders read only this Google Sheet: ", space_after=2)
link(p, SHEET_URL, "RAC Master – Scholar Details")
para("The Excel file on the desktop is now only a record. Editing it changes nothing. "
     "Every correction must be made in the Google Sheet above.", space_after=10)

section(3, "Adding newly admitted scholars")
bullet("Make a new tab named after the admission batch, exactly like 2026-27.")
bullet("Copy the 2025-26 tab and clear its rows, so the column order stays the same.")
bullet("Each row needs at least: scholar's name, supervisor's name, supervisor's "
       "e-mail address, and the six-monthly periods.")
bullet("The tab name must be in the YYYY-YY form. 2026-2027 also works. A name such "
       "as \"New Admissions\" will be skipped, so please keep to the pattern.")
para("New batches are picked up on their own. Nobody needs to edit the script.",
     space_after=10)

section(4, "Dates")
bullet("Write dates as DD/MM/YYYY, for example 08/12/2027.")
bullet("Write each six-monthly slot as a range: 08-12-2027 to 07-06-2028.")
bullet("The reminder is counted from the END date of the range.")
para("", space_after=4)

section(5, "Marking a presentation as done")
para("Put the Roman numeral (I, II, III, IV, V, VI) in the SIX MONTHLY REPORT "
     "COMPLETED column. The script then moves to the next slot and stops reminding "
     "about the finished one. Until this is filled in, reminders will keep coming.",
     space_after=10)

section(6, "When a scholar finishes the RAC stage")
para("Fill in the PRE-SUBMISSION / THESIS SUBMISSION / VIVA VOCE columns. The "
     "six-monthly reminders for that scholar stop automatically.", space_after=10)

section(7, "Checking without sending anything")
para("Open the sheet → Extensions → Apps Script → choose previewSchedule → Run. It "
     "lists every scholar's next RAC date and sends no mail at all. selfTest checks "
     "that the settings are intact.", space_after=10)

section(8, "If something looks wrong")
para("Please do not edit the script. Send a note saying the scholar's name, what the "
     "register shows and what you expected, and it will be looked into.",
     space_after=10)

doc.add_page_break()

# ------------------------------------------------------------------ MALAYALAM
ML = "Nirmala UI"
lang_heading("മലയാളം", font=ML)

section(1, "ഈ സംവിധാനം എന്തു ചെയ്യുന്നു", font=ML)
para("എല്ലാ ദിവസവും രാവിലെ ഏകദേശം 9 മണിക്ക് ഗൂഗിളിന്റെ സെർവറിൽ പ്രവർത്തിക്കുന്ന ഒരു സ്ക്രിപ്റ്റ് "
     "രജിസ്റ്റർ വായിക്കുന്നു. ഓരോ ഗവേഷകന്റെയും ആറുമാസ (RAC) അവതരണത്തിന് 15 ദിവസം മുൻപ് അതത് "
     "ഗൈഡിന് ഇ-മെയിൽ അയയ്ക്കുന്നു. അവതരണ തീയതി കഴിഞ്ഞ് 10 ദിവസത്തിലധികമായിട്ടും പൂർത്തിയായതായി "
     "രേഖപ്പെടുത്തിയിട്ടില്ലെങ്കിൽ ഓർമ്മക്കുറിപ്പ് അയയ്ക്കുകയും, രജിസ്റ്റർ പുതുക്കുന്നതുവരെ 30 ദിവസം "
     "കൂടുമ്പോൾ അത് ആവർത്തിക്കുകയും ചെയ്യും. ഓരോ ഓർമ്മക്കുറിപ്പിന്റെയും ഒരു പകർപ്പ് "
     f"{OFFICE_EMAIL} എന്ന ഇൻബോക്സിലും എത്തും.", font=ML)
para("ഇത് ആരുടെയും കമ്പ്യൂട്ടറിൽ അല്ല പ്രവർത്തിക്കുന്നത്. ആരുടെ ലാപ്ടോപ്പ് ഓൺ ആണോ ഓഫ് ആണോ എന്നത് "
     "പ്രശ്നമല്ല; കമ്പ്യൂട്ടർ ഫോർമാറ്റ് ചെയ്താലും ഇതിനെ ബാധിക്കില്ല.", font=ML, space_after=10)

section(2, "പ്രധാനപ്പെട്ട ഒരേയൊരു ഫയൽ", font=ML)
p = para("ഓർമ്മക്കുറിപ്പുകൾ ഈ ഗൂഗിൾ ഷീറ്റ് മാത്രമാണ് വായിക്കുന്നത്: ", font=ML, space_after=2)
link(p, SHEET_URL, "RAC Master – Scholar Details")
para("ഡെസ്ക്ടോപ്പിലെ എക്സൽ ഫയൽ ഇപ്പോൾ ഒരു രേഖ മാത്രമാണ്. അത് തിരുത്തിയാൽ ഒന്നും മാറില്ല. "
     "എല്ലാ തിരുത്തലുകളും മുകളിലെ ഗൂഗിൾ ഷീറ്റിൽ തന്നെ വരുത്തണം.", font=ML, space_after=10)

section(3, "പുതുതായി പ്രവേശനം നേടിയ ഗവേഷകരെ ചേർക്കാൻ", font=ML)
bullet("പ്രവേശന ബാച്ചിന്റെ പേരിൽ, കൃത്യമായി 2026-27 എന്ന മട്ടിൽ, പുതിയ ടാബ് ഉണ്ടാക്കുക.", font=ML)
bullet("2025-26 ടാബ് പകർത്തി വരികൾ മായ്ക്കുക; അങ്ങനെ കോളം ക്രമം അതേപടി നിലനിൽക്കും.", font=ML)
bullet("ഓരോ വരിയിലും കുറഞ്ഞത് വേണ്ടത്: ഗവേഷകന്റെ പേര്, ഗൈഡിന്റെ പേര്, ഗൈഡിന്റെ ഇ-മെയിൽ "
       "വിലാസം, ആറുമാസ കാലയളവുകൾ.", font=ML)
bullet("ടാബിന്റെ പേര് YYYY-YY രൂപത്തിൽ വേണം. 2026-2027 എന്നതും സ്വീകരിക്കും. "
       "\"New Admissions\" പോലുള്ള പേരുകൾ ഒഴിവാക്കപ്പെടും, അതിനാൽ ഈ രീതി പാലിക്കുക.", font=ML)
para("പുതിയ ബാച്ചുകൾ തനിയെ ഉൾപ്പെടും. സ്ക്രിപ്റ്റിൽ ആർക്കും മാറ്റം വരുത്തേണ്ടതില്ല.",
     font=ML, space_after=10)

section(4, "തീയതികൾ", font=ML)
bullet("തീയതി DD/MM/YYYY രൂപത്തിൽ എഴുതുക, ഉദാഹരണത്തിന് 08/12/2027.", font=ML)
bullet("ഓരോ ആറുമാസ കളവും ഒരു ശ്രേണിയായി എഴുതുക: 08-12-2027 to 07-06-2028.", font=ML)
bullet("ഓർമ്മക്കുറിപ്പ് കണക്കാക്കുന്നത് ശ്രേണിയുടെ അവസാന തീയതിയിൽ നിന്നാണ്.", font=ML)
para("", space_after=4)

section(5, "അവതരണം പൂർത്തിയായി എന്ന് രേഖപ്പെടുത്താൻ", font=ML)
para("SIX MONTHLY REPORT COMPLETED എന്ന കോളത്തിൽ റോമൻ അക്കം (I, II, III, IV, V, VI) "
     "ചേർക്കുക. അതോടെ സ്ക്രിപ്റ്റ് അടുത്ത കളത്തിലേക്ക് നീങ്ങുകയും പൂർത്തിയായതിനെക്കുറിച്ച് "
     "ഓർമ്മിപ്പിക്കുന്നത് നിർത്തുകയും ചെയ്യും. ഇത് രേഖപ്പെടുത്താത്തിടത്തോളം ഓർമ്മക്കുറിപ്പുകൾ "
     "വന്നുകൊണ്ടിരിക്കും.", font=ML, space_after=10)

section(6, "ഗവേഷകൻ RAC ഘട്ടം പൂർത്തിയാക്കുമ്പോൾ", font=ML)
para("PRE-SUBMISSION / THESIS SUBMISSION / VIVA VOCE കോളങ്ങൾ പൂരിപ്പിക്കുക. ആ ഗവേഷകനുള്ള "
     "ആറുമാസ ഓർമ്മക്കുറിപ്പുകൾ തനിയെ നിലയ്ക്കും.", font=ML, space_after=10)

section(7, "ഒന്നും അയയ്ക്കാതെ പരിശോധിക്കാൻ", font=ML)
para("ഷീറ്റ് തുറക്കുക → Extensions → Apps Script → previewSchedule തിരഞ്ഞെടുക്കുക → Run. "
     "ഓരോ ഗവേഷകന്റെയും അടുത്ത RAC തീയതി ഇത് കാണിക്കും; ഒരു മെയിലും അയയ്ക്കില്ല. ക്രമീകരണങ്ങൾ "
     "ശരിയാണോ എന്ന് selfTest പരിശോധിക്കും.", font=ML, space_after=10)

section(8, "എന്തെങ്കിലും തെറ്റായി തോന്നിയാൽ", font=ML)
para("ദയവായി സ്ക്രിപ്റ്റ് തിരുത്തരുത്. ഗവേഷകന്റെ പേര്, രജിസ്റ്ററിൽ കാണുന്നത്, "
     "പ്രതീക്ഷിച്ചത് എന്ത് — ഇത്രയും എഴുതി അറിയിച്ചാൽ പരിശോധിക്കാം.", font=ML, space_after=10)

doc.add_page_break()

# ------------------------------------------------------------------ HINDI
HI = "Nirmala UI"
lang_heading("हिन्दी", font=HI)

section(1, "ये सिस्टम करता क्या है", font=HI)
para("रोज़ सुबह करीब 9 बजे Google के server पर एक script register पढ़ता है, और हर scholar की "
     "छह-माही (RAC) presentation से 15 दिन पहले उनके guide को mail भेज देता है. अगर "
     "presentation की तारीख़ को 10 दिन से ज़्यादा बीत चुके हैं और register में \"हो गया\" दर्ज "
     "नहीं है, तो reminder जाता है और हर 30 दिन पर दोहराता रहता है — जब तक register अपडेट "
     f"न हो जाए. हर reminder की एक copy {OFFICE_EMAIL} के Inbox में भी आती है.", font=HI)
para("ये किसी के computer पर नहीं चलता. किसका laptop चालू है या बंद, इससे कोई फ़र्क़ नहीं "
     "पड़ता — और machine format हो जाए तब भी कुछ नहीं बिगड़ता.", font=HI, space_after=10)

section(2, "बस यही एक file मायने रखती है", font=HI)
p = para("Reminders सिर्फ़ इसी Google Sheet को पढ़ते हैं: ", font=HI, space_after=2)
link(p, SHEET_URL, "RAC Master – Scholar Details")
para("Desktop वाली Excel file अब सिर्फ़ record है. उसमें बदलाव करने से कुछ नहीं होगा. हर "
     "सुधार ऊपर वाली Google Sheet में ही करना होगा.", font=HI, space_after=10)

section(3, "नए admission वाले scholars जोड़ने के लिए", font=HI)
bullet("admission batch के नाम से नया tab बनाइए, ठीक इसी तरह — 2026-27.", font=HI)
bullet("2025-26 वाला tab copy करके उसकी rows मिटा दीजिए, ताकि columns का क्रम वही रहे.", font=HI)
bullet("हर row में कम से कम ये ज़रूरी हैं: scholar का नाम, guide का नाम, guide का e-mail, "
       "और छह-माही अवधियाँ.", font=HI)
bullet("tab का नाम YYYY-YY रूप में होना चाहिए. 2026-2027 भी चलेगा. \"New Admissions\" जैसा "
       "नाम छूट जाएगा, इसलिए यही ढाँचा रखिए.", font=HI)
para("नए batch अपने आप जुड़ जाएँगे. script को छूने की ज़रूरत किसी को नहीं पड़ेगी.",
     font=HI, space_after=10)

section(4, "तारीख़ें", font=HI)
bullet("तारीख़ DD/MM/YYYY में लिखिए, जैसे 08/12/2027.", font=HI)
bullet("हर छह-माही खाना एक range की तरह लिखिए: 08-12-2027 to 07-06-2028.", font=HI)
bullet("Reminder range की आख़िरी तारीख़ से गिना जाता है.", font=HI)
para("", space_after=4)

section(5, "presentation हो गई, ये दर्ज करने के लिए", font=HI)
para("SIX MONTHLY REPORT COMPLETED वाले column में रोमन अंक (I, II, III, IV, V, VI) लिख "
     "दीजिए. script अगले खाने पर चला जाएगा और पूरी हो चुकी presentation के लिए reminder "
     "भेजना बंद कर देगा. जब तक ये दर्ज नहीं होगा, reminder आते रहेंगे.", font=HI, space_after=10)

section(6, "जब scholar का RAC चरण पूरा हो जाए", font=HI)
para("PRE-SUBMISSION / THESIS SUBMISSION / VIVA VOCE वाले columns भर दीजिए. उस scholar के "
     "छह-माही reminder अपने आप बंद हो जाएँगे.", font=HI, space_after=10)

section(7, "बिना कुछ भेजे जाँचने के लिए", font=HI)
para("Sheet खोलिए → Extensions → Apps Script → previewSchedule चुनिए → Run. ये हर scholar "
     "की अगली RAC तारीख़ दिखा देगा और एक भी mail नहीं भेजेगा. selfTest settings की जाँच "
     "करता है.", font=HI, space_after=10)

section(8, "कुछ गड़बड़ लगे तो", font=HI)
para("script में बदलाव मत कीजिएगा. scholar का नाम, register में क्या दिख रहा है, और आप क्या "
     "उम्मीद कर रहे थे — इतना लिखकर भेज दीजिए, देख लिया जाएगा.", font=HI, space_after=14)

rule()
para(f"Prepared for {PREPARED_FOR}  ·  Department of Physical Education, "
     f"GGV Bilaspur{'  ·  ' + PREPARED_DATE if PREPARED_DATE else ''}",
     size=9, color=GREY, align=WD_ALIGN_PARAGRAPH.CENTER)

doc.save(OUT)
print("written:", OUT)
