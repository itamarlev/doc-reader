"""Interface language (English / Hebrew).

tr("English text", name=value) returns the text in the current interface
language, with {name} fields filled in.  The language is chosen once at
start-up (set_language); changing it takes effect after a restart.
Strings are keyed by their English text, so a missing Hebrew entry simply
shows the English.
"""

from __future__ import annotations

LANGUAGES = {"en": "English", "he": "עברית"}

_lang = "en"

FSI, PDI, LRM, RLM = "⁨", "⁩", "‎", "‏"


def set_language(lang: str) -> None:
    global _lang
    _lang = lang if lang in LANGUAGES else "en"


def language() -> str:
    return _lang


def is_rtl() -> bool:
    return _lang == "he"


def iso(value) -> str:
    """Keep a file name or path in one piece inside a Hebrew sentence."""
    return f"{FSI}{value}{PDI}" if _lang == "he" else str(value)


def tr(text: str, **fields) -> str:
    if _lang == "he":
        he = HE.get(text)
        if he is not None:
            # a line that starts with a Latin word ("Doc Reader ...") would
            # otherwise be laid out left-to-right
            text = "\n".join(RLM + line if line else line for line in he.split("\n"))
        fields = {k: iso(v) for k, v in fields.items()}
    return text.format(**fields) if fields else text


# --------------------------------------------------------------------------- #
# Hebrew

_D = LRM  # keeps ".docx" and the like in the right order inside Hebrew text

HE: dict[str, str] = {
    # -- menus
    "&File": "&קובץ",
    "&New Document": "מסמך &חדש",
    "&Open…": "&פתיחה…",
    "Open &Recent": "קבצים &אחרונים",
    "Re&load": "&טעינה מחדש",
    "Show in &Folder": "הצגה ב&תיקייה",
    "&Edit Document": "&עריכת המסמך",
    "&Save": "&שמירה",
    "Save &As…": "שמירה &בשם…",
    "&Done Editing": "&סיום עריכה",
    "&Print…": "ה&דפסה…",
    "Open &Backups Folder": "פתיחת תיקיית ה&גיבויים",
    "E&xit": "&יציאה",
    "&Edit": "&עריכה",
    "&Undo": "&ביטול פעולה",
    "&Redo": "ביצוע &מחדש",
    "Cu&t": "&גזירה",
    "&Copy": "ה&עתקה",
    "&Paste": "ה&דבקה",
    "Copy &All Text": "העתקת &כל הטקסט",
    "Select &All": "בחירת הכו&ל",
    "&Find…": "&חיפוש…",
    "Find &Next": "חיפוש הב&א",
    "Find &Previous": "חיפוש ה&קודם",
    "Check &Spelling While Typing": "בדיקת איו&ת בזמן הקלדה",
    "&View": "&תצוגה",
    "Zoom &In": "&הגדלה",
    "Zoom &Out": "ה&קטנה",
    "&Reset Zoom": "&גודל רגיל",
    "&Settings": "&הגדרות",
    "Make Doc Reader open &Word files…": "פתיחת קובצי &Word ב-Doc Reader…",
    "&Stop opening Word files with Doc Reader": "&הפסקת פתיחת קובצי Word ב-Doc Reader",
    "&Help": "ע&זרה",
    "&About": "&אודות",
    "(none)": "(אין)",
    "Clear list": "ניקוי הרשימה",

    # -- language switch
    "Doc Reader will use the new language after it restarts. Restart now?":
        "Doc Reader יעבור לשפה החדשה אחרי הפעלה מחדש. להפעיל מחדש עכשיו?",
    "Restart Now": "הפעלה מחדש עכשיו",
    "Later": "אחר כך",

    # -- viewer
    "Copy\tCtrl+C": "העתקה\tCtrl+C",
    "Copy All Text": "העתקת כל הטקסט",
    "Select All\tCtrl+A": "בחירת הכול\tCtrl+A",
    "[image in unsupported format]": "[תמונה בפורמט לא נתמך]",
    "[linked image not loaded]": "[תמונה מקושרת לא נטענה]",
    "Find:": "חיפוש:",
    "Text to find (Enter = next, Shift+Enter = previous)":
        "טקסט לחיפוש (Enter = הבא, Shift+Enter = הקודם)",
    "Previous": "הקודם",
    "Next": "הבא",
    "Wrapped": "חזרה להתחלה",
    "Not found": "לא נמצא",

    # -- documents
    "Open Word document": "פתיחת מסמך Word",
    "Word documents": "מסמכי Word",
    "All files": "כל הקבצים",
    "Cannot open “{name}”.\n\n{error}": "לא ניתן לפתוח את “{name}”.\n\n{error}",
    "Cannot open “{name}”.\n\nUnexpected error: {error}":
        "לא ניתן לפתוח את “{name}”.\n\nשגיאה לא צפויה: {error}",
    "{name} (editing)": "{name} (עריכה)",
    "All text copied to the clipboard.": "כל הטקסט הועתק ללוח.",

    # -- editing
    "Grey paragraphs contain tracked changes or complex fields; "
    "Doc Reader keeps them exactly as they are, so leave them unchanged.":
        "פסקאות אפורות מכילות שינויים במעקב או שדות מורכבים. "
        "Doc Reader שומר אותן בדיוק כפי שהן, לכן אין לשנות אותן.",
    "Doc Reader can't edit this document.\n\n{error}":
        "Doc Reader לא יכול לערוך את המסמך הזה.\n\n{error}",
    "“{name}” is in an older format that Doc Reader can only read as text.\n\n"
    "You can edit its text as a new .docx document. The original file is not changed; "
    "you choose where to save the new one.\n\nContinue?":
        "“{name}” שמור בפורמט ישן ש-Doc Reader יכול לקרוא רק כטקסט.\n\n"
        f"אפשר לערוך את הטקסט שלו כמסמך {_D}.docx חדש. הקובץ המקורי לא משתנה, "
        "ואת מקום השמירה של הקובץ החדש בוחרים בעצמכם.\n\nלהמשיך?",
    "New .docx made from the text of “{name}”. Use Save to choose where to keep it.":
        f"מסמך {_D}.docx חדש שנוצר מהטקסט של “{{name}}”. בחרו בשמירה כדי לקבוע היכן לשמור אותו.",
    "Save the changes to “{name}”?": "לשמור את השינויים ב-“{name}”?",
    "Save": "שמירה",
    "Don't Save": "לא לשמור",
    "Cancel": "ביטול",
    "The document was not saved.\n\n{error}": "המסמך לא נשמר.\n\n{error}",
    "The document was not saved (unexpected error).\n\n{error}":
        "המסמך לא נשמר (שגיאה לא צפויה).\n\n{error}",
    "Saved with notes:": "נשמר, עם הערות:",
    "“{name}” was changed by another program after you opened it.\n\n"
    "Saving now would replace those changes.":
        "“{name}” שונה בתוכנה אחרת אחרי שנפתח כאן.\n\n"
        "שמירה עכשיו תמחק את השינויים האלה.",
    "Replace Anyway": "להחליף בכל זאת",
    "Save As…": "שמירה בשם…",
    "Save As": "שמירה בשם",
    "Word document": "מסמך Word",
    "Word macro-enabled document": "מסמך Word עם פקודות מאקרו",
    "Word template": "תבנית Word",
    "Word macro-enabled template": "תבנית Word עם פקודות מאקרו",
    "“{name}” already exists. Replace it?": "“{name}” כבר קיים. להחליף אותו?",
    "Saved {path}": "נשמר: {path}",
    "Saved {path}   •   the previous version was copied to the backups folder":
        "נשמר: {path}   •   הגרסה הקודמת הועתקה לתיקיית הגיבויים",

    # -- registration / about
    "File types can only be registered from the installed DocReader.exe "
    "(not when running from source).":
        "אפשר לרשום סוגי קבצים רק מתוך DocReader.exe המותקן (לא בהרצה מקוד המקור).",
    "Registration failed: {error}": "הרישום נכשל: {error}",
    "Doc Reader is now registered for: {exts}.\n\n"
    "Windows requires you to confirm the default app yourself. "
    "Settings will open on Doc Reader's page: click each file type "
    "(.docx, .doc, …) and choose Doc Reader.\n\n"
    "Alternatively: right-click any Word file → Open with → Choose another app → "
    "Doc Reader → Always.":
        "Doc Reader רשום עכשיו עבור: {exts}.\n\n"
        "ב-Windows צריך לאשר בעצמכם את אפליקציית ברירת המחדל. "
        "ההגדרות ייפתחו בדף של Doc Reader: לחצו על כל סוג קובץ "
        f"({_D}.docx, {_D}.doc, …) ובחרו ב-Doc Reader.\n\n"
        "אפשרות אחרת: לחיצה ימנית על קובץ Word ← פתיחה באמצעות ← בחירת אפליקציה אחרת ← "
        "Doc Reader ← תמיד.",
    "Failed: {error}": "הפעולה נכשלה: {error}",
    "Doc Reader is no longer registered for Word files.":
        "Doc Reader כבר לא רשום לפתיחת קובצי Word.",
    "About {app}": "אודות {app}",
    "A simple viewer and editor for Microsoft Word documents.":
        "מציג ועורך פשוט למסמכי Microsoft Word.",
    "Formats:": "פורמטים:",
    "Older .doc and .rtf files are shown as text only; editing them creates a new .docx.":
        f"קובצי {_D}.doc ו-{_D}.rtf ישנים מוצגים כטקסט בלבד; עריכה שלהם יוצרת קובץ {_D}.docx חדש.",
    "When you save over a file, the previous version is first copied to:":
        "כששומרים על קובץ קיים, הגרסה הקודמת מועתקת קודם אל:",

    # -- welcome page
    "Open a Word document with <b>Ctrl+O</b>, or drag a file into this window.":
        "פתחו מסמך Word עם <b>Ctrl+O</b>, או גררו קובץ לחלון הזה.",
    "Start a new document with <b>Ctrl+N</b>.": "התחילו מסמך חדש עם <b>Ctrl+N</b>.",
    "Supported:": "נתמכים:",

    # -- editing toolbar
    "Formatting": "עיצוב",
    "Normal": "רגיל",
    "Heading 1": "כותרת 1",
    "Heading 2": "כותרת 2",
    "Heading 3": "כותרת 3",
    "Paragraph style": "סגנון פסקה",
    "Bold": "מודגש",
    "Italic": "נטוי",
    "Underline": "קו תחתון",
    "Font size": "גודל גופן",
    "Text colour": "צבע טקסט",
    "Automatic": "אוטומטי",
    "More colours…": "צבעים נוספים…",
    "Align left": "יישור לשמאל",
    "Center": "מרכוז",
    "Align right": "יישור לימין",
    "Justify": "יישור לשני הצדדים",
    "Right-to-left paragraph (Hebrew)": "פסקה מימין לשמאל (עברית)",
    "Left-to-right paragraph": "פסקה משמאל לימין",
    "• List": "• רשימה",
    "1. List": "1. רשימה",
    "Bulleted list": "רשימת תבליטים",
    "Numbered list": "רשימה ממוספרת",

    # -- spelling
    "Spelling": "איות",
    "Check spelling while typing (Hebrew and English)": "בדיקת איות בזמן הקלדה (עברית ואנגלית)",
    "Windows spell checking is not available on this computer.":
        "בדיקת האיות של Windows לא זמינה במחשב הזה.",
    "Add to Dictionary": "הוספה למילון",
    "Ignore All": "התעלמות מכל המופעים",
    "(no suggestions)": "(אין הצעות)",

    # -- keyboard
    "Keyboard language: {name}. Click to switch, or pick from the list.":
        "שפת המקלדת: {name}. לחצו כדי להחליף, או בחרו מהרשימה.",

    # -- objects shown in the editor
    "[footnote]": "[הערת שוליים]",
    "[endnote]": "[הערת סיום]",
    "[comment]": "[הערה]",
    "[fn]": "[ה״ש]",
    "[en]": "[ה״ס]",
    "[separator]": "[קו מפריד]",
    "[object]": "[אובייקט]",
    "[picture]": "[תמונה]",
    "[ruby]": "[טקסט רובי]",
    "[ink]": "[דיו]",
    "[symbol]": "[סמל]",
    "[field]": "[שדה]",
    "[equation]": "[משוואה]",
    "[page break]": "[מעבר עמוד]",
    "[break]": "[מעבר שורה]",

    # -- loading
    "The file is damaged (bad ZIP container).": "הקובץ פגום (מבנה ZIP שגוי).",
    "This is an OpenDocument (.odt) file, not a Word document.":
        f"זהו קובץ OpenDocument ({_D}.odt), לא מסמך Word.",
    "This is an Excel workbook, not a Word document.": "זוהי חוברת עבודה של Excel, לא מסמך Word.",
    "This is a PowerPoint presentation, not a Word document.": "זוהי מצגת PowerPoint, לא מסמך Word.",
    "This ZIP file does not contain a Word document.": "קובץ ה-ZIP הזה לא מכיל מסמך Word.",
    "Could not read the document: {error}": "לא ניתן לקרוא את המסמך: {error}",
    "Some custom styles are shown with default formatting.":
        "חלק מהסגנונות המותאמים מוצגים בעיצוב ברירת המחדל.",
    "Some shapes, text boxes or drawing elements are not shown.":
        "חלק מהצורות, תיבות הטקסט או רכיבי השרטוט לא מוצגים.",
    "The file is damaged: {error}": "הקובץ פגום: {error}",
    "This document is password protected and cannot be opened.":
        "המסמך מוגן בסיסמה ולא ניתן לפתוח אותו.",
    "This file is not a Word document.": "הקובץ הזה אינו מסמך Word.",
    "Older Word document (.doc)": f"מסמך Word בפורמט ישן ({_D}.doc)",
    "Older Word format (.doc): showing text only, without formatting or images.":
        f"פורמט Word ישן ({_D}.doc): מוצג טקסט בלבד, בלי עיצוב ותמונות.",
    "Could not read the RTF file: {error}": "לא ניתן לקרוא את קובץ ה-RTF: {error}",
    "Rich Text document": "מסמך Rich Text",
    "Rich Text (.rtf): showing text only, without formatting or images.":
        f"Rich Text ({_D}.rtf): מוצג טקסט בלבד, בלי עיצוב ותמונות.",
    "Web page saved as Word document": "דף אינטרנט שנשמר כמסמך Word",
    "This file is a web page (HTML) saved with a Word extension.":
        "הקובץ הזה הוא דף אינטרנט (HTML) שנשמר עם סיומת של Word.",
    "The file is empty.": "הקובץ ריק.",
    "Word 2003 XML documents are not supported.": "מסמכי XML של Word 2003 אינם נתמכים.",
    "Plain text document": "מסמך טקסט פשוט",
    "This file is plain text saved with a Word extension.":
        "הקובץ הזה הוא טקסט פשוט שנשמר עם סיומת של Word.",
    "This file is not in a recognised Word format, or it is damaged.":
        "הקובץ הזה אינו בפורמט Word מוכר, או שהוא פגום.",
    "File not found:\n{path}": "הקובץ לא נמצא:\n{path}",
    "Windows denied access to the file (is it open elsewhere?):\n{path}":
        "Windows חסם את הגישה לקובץ (אולי הוא פתוח בתוכנה אחרת?):\n{path}",
    "Could not read the file:\n{error}": "לא ניתן לקרוא את הקובץ:\n{error}",

    # -- saving
    "The file is not a valid Word document.": "הקובץ אינו מסמך Word תקין.",
    "The document has no body.": "למסמך אין תוכן גוף.",
    "This file does not contain a Word document.": "הקובץ הזה לא מכיל מסמך Word.",
    "A paragraph with tracked changes or a multi-paragraph field was edited "
    "or deleted. Doc Reader can't save such edits. Undo that change and save again.":
        "פסקה עם שינויים במעקב או עם שדה שמשתרע על כמה פסקאות נערכה או נמחקה. "
        "Doc Reader לא יכול לשמור עריכות כאלה. בטלו את השינוי הזה ושמרו שוב.",
    "An object (picture, field, ...) appeared twice; only the first copy was saved.":
        "אובייקט (תמונה, שדה וכו׳) הופיע פעמיים; רק העותק הראשון נשמר.",
    "Windows doesn't allow writing in this folder:\n{folder}":
        "Windows לא מאפשר לכתוב בתיקייה הזו:\n{folder}",
    "Could not write the file: {error}": "לא ניתן לכתוב את הקובץ: {error}",
    "The saved document failed its check, so nothing was changed.\n\n{error}":
        "המסמך השמור לא עבר את הבדיקה, ולכן שום דבר לא שונה.\n\n{error}",
    "“{name}” is open in another program (for example Word), so it can't be "
    "replaced. Close it there and save again, or use Save As.":
        "“{name}” פתוח בתוכנה אחרת (למשל Word), ולכן אי אפשר להחליף אותו. "
        "סגרו אותו שם ושמרו שוב, או השתמשו בשמירה בשם.",
    "Could not save: {error}": "לא ניתן לשמור: {error}",
}
