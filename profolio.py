# -*- coding: utf-8 -*-
"""ProFolio - PDF viewer / editor / printer for Windows (PySide6 + PyMuPDF)."""
import sys, os, re, html, shutil, math, time, json, uuid
from collections import OrderedDict
import bisect
try:
    import pymupdf as fitz
except ImportError:
    import fitz
from PySide6.QtCore import (Qt, QTimer, Signal, QRectF, QPointF, QLineF, QSettings, QSize, QUrl, QEvent, QObject,
                            QTranslator, QLibraryInfo, QMimeData, QPoint, QPropertyAnimation, QEasingCurve, QByteArray, Property)
from PySide6.QtGui import (QAction, QActionGroup, QColor, QImage, QPixmap, QPainter, QPen, QBrush,
                           QPalette, QPainterPath, QIcon, QKeySequence, QPageSize, QPageLayout, QFont, QLinearGradient,
                           QDesktopServices, QDrag, QFontMetrics, QRadialGradient)
from PySide6.QtCore import QVariantAnimation, QPropertyAnimation, QEasingCurve
from PySide6.QtSvg import QSvgRenderer
from PySide6.QtPrintSupport import QPrinter, QPrinterInfo
from PySide6.QtWidgets import *

APP, VER = "ProFolio", "5.1.0"
FONT_DIR = os.path.join(os.environ.get("WINDIR", "C:/Windows"), "Fonts")
STAMPS = {"APPROVED": (0, .5, 0), "DRAFT": (.6, .6, .6), "CONFIDENTIAL": (.8, 0, 0),
          "PAID": (0, .4, .8), "VOID": (.8, 0, 0), "COPY": (.4, .4, .4),
          "مدفوع": (0, .4, .8), "معتمد": (0, .5, 0), "سري": (.8, 0, 0)}
GRID = {1: (1, 1), 2: (2, 1), 4: (2, 2), 6: (3, 2), 9: (3, 3), 16: (4, 4)}

# ───────────────────────── settings store ─────────────────────────
CFG = QSettings("ProFolio", "ProFolio")
DEFAULTS = dict(
    toolbar_mode="Floating Pill", toolbar_size="Compact", show_tool_names=False, luxury_glass=False, glass_opacity=88, glass_blur=True, sepia_mode=False, measure_unit="cm", measure_scale=1, smooth_scroll=True,
    density="Comfortable", show_tooltips=True, icon_style="Duotone", mica=False, titlebar_blend=True, sel_toolbar=True, menu_icons=True, page_shadow=True,
    render_quality="Standard", hl_opacity=50, redact_color="#000000", author="", save_optimize=True, autosave_min=0,
    print_sizing="Fit", print_duplex="Off", print_per="1", print_remember=True, hidden_tools="",
    language="en", default_tool="Hand", show_splash=True, show_welcome=True, remember_geom=True,
    zoom_step=20, layout="Single page", page_border=True, search_color="#ffeb3b", icon_color="Auto", rounded=True,
    default_zoom="Fit width", remember_pos=True, sidebar=True, recent_max=10, undo_levels=15, confirm_delete=True,
    restore_session=False, night=False,
    theme="Light", accent="#8E1B32", ui_font="Segoe UI", ui_size=10, show_status=True,
    main_style="Icon only", tools_style="Icon only", tools_pos="Top", icon_size=22,
    show_main=True, show_tools=True, show_opts=True,
    view_bg="#E5E7EB", gap=12, thumb=110,
    color="#e53935", width=2, fsize=14, hl_color="#ffeb3b", text_font="Arial", sig="",
    corner_style="Round", bar_style="Floating", btn_shape="Rounded", glass_ui=True, ambient_glow=True, anim_level="Smooth", reduce_motion=False, bar_px="{}", bar_w="{}", bar_a="{}", bars_state="", theme_dark_from=19, theme_dark_to=7, show_advanced=False, perf_adaptive=True, large_file_pages=300, lazy_thumbs=True, cache_mb=256, print_dpi=300, print_paper="Printer default", print_gray=False, print_annots=True)
FONTS = {"Arial": ("arial.ttf", "arialbd.ttf"), "Tahoma": ("tahoma.ttf", "tahomabd.ttf"),
         "Times New Roman": ("times.ttf", "timesbd.ttf"), "Segoe UI": ("segoeui.ttf", "segoeuib.ttf"),
         "Calibri": ("calibri.ttf", "calibrib.ttf")}
TEXT_FONT = FONTS["Arial"]
STYLES = {"Icon only": Qt.ToolButtonStyle.ToolButtonIconOnly, "Icon + text": Qt.ToolButtonStyle.ToolButtonIconOnly,
          "Icon above text": Qt.ToolButtonStyle.ToolButtonTextUnderIcon, "Text only": Qt.ToolButtonStyle.ToolButtonTextOnly}


TOOLS = [("pointer", "Pointer"), ("hand", "Hand"), ("select", "Select text"), ("highlight", "Highlight"),
         ("underline", "Underline"), ("strike", "Strikeout"), ("note", "Note"), ("text", "Add text"),
         ("edit", "Edit text"), ("ink", "Draw"), ("rect", "Rectangle"), ("ellipse", "Ellipse"), ("line", "Line"),
         ("arrow", "Arrow"), ("image", "Image/Signature"), ("stamp", "Stamp"), ("redact", "Redact"), ("eraser", "Eraser"), ("measure", "Measure")]
MENU_ICONS = {"Home": "home", "New document": "add", "Open…": "open", "Save": "save", "Save as…": "saveas", "Print…": "print", "Merge PDFs…": "merge",
              "Split PDF…": "split", "Images to PDF…": "image", "Export pages as images…": "export",
              "Extract text to .txt…": "doc", "Document properties…": "info", "Close tab": "close", "Exit": "exit",
              "Undo": "undo", "Redo": "redo", "Find…": "search", "Zoom in": "zoomin", "Zoom out": "zoomout",
              "Fit width": "fitw", "Fit page": "fitp", "Dark interface": "moon", "Night mode for pages": "moon",
              "Full screen": "fullscreen", "Show/hide sidebar": "sidebar", "Next page": "down", "Previous page": "up", "Rotate right": "rotr", "Rotate left": "rotl",
              "Delete selected pages": "trash", "Insert blank page after": "addpage", "Duplicate pages": "copy",
              "Extract pages to new PDF…": "extract", "Insert pages from another PDF…": "insert", "Crop pages…": "crop",
              "Add page numbers / header / footer…": "hash", "Add watermark…": "drop", "Add bookmark here…": "bookmark",
              "Fill form fields…": "form", "Redact text by search…": "redact", "Apply redactions (permanent)": "apply",
              "Flatten annotations && forms": "flatten", "OCR (make scanned PDF searchable)…": "ocr",
              "Compress / optimize (save copy)…": "compress", "Protect with password (save copy)…": "lock",
              "Remove password (save copy)…": "unlock", "Remove metadata": "meta", "Preferences…": "settings", "About": "info", "Copy selected text": "copy", "Command palette…": "command"}


def cget(k):
    if k == "measure_scale" and str(CFG.value(k, "")) == "1.0":
        CFG.setValue(k, 1)
    d, v = DEFAULTS[k], CFG.value(k, DEFAULTS[k])
    try:
        if isinstance(d, bool):
            return v in (True, "true", "True", 1, "1")
        if isinstance(d, int):
            return int(v)
    except (TypeError, ValueError):
        return d
    return str(v)

def asset(name):
    return os.path.join(getattr(sys, "_MEIPASS", os.path.dirname(os.path.abspath(__file__))), name)


# ───────────────────────── translation (English / العربية) ─────────────────────────
LANG, _QT_TR, IS_DARK = "en", None, False
AR = {
 "File": "ملف", "Edit": "تحرير", "View": "عرض", "Pages": "الصفحات", "Tools": "أدوات",
 "Settings": "الإعدادات", "Help": "مساعدة", "Open…": "فتح…", "Open recent": "الملفات الأخيرة", "Save": "حفظ",
 "Save as…": "حفظ باسم…", "Print…": "طباعة…", "Merge PDFs…": "دمج ملفات PDF…", "Split PDF…": "تقسيم PDF…",
 "Images to PDF…": "تحويل صور إلى PDF…", "Export pages as images…": "تصدير الصفحات كصور…",
 "Extract text to .txt…": "استخراج النص إلى ملف txt…", "Document properties…": "خصائص المستند…",
 "Close tab": "إغلاق التبويب", "Exit": "خروج", "Undo": "تراجع", "Redo": "إعادة", "Find…": "بحث…",
 "Find next": "التالي", "Find previous": "السابق", "Zoom in": "تكبير", "Zoom out": "تصغير",
 "Fit width": "ملاءمة العرض", "Fit page": "ملاءمة الصفحة", "Actual size (100%)": "الحجم الفعلي (100%)",
 "Dark interface": "واجهة داكنة", "Night mode for pages": "الوضع الليلي للصفحات", "Full screen": "ملء الشاشة",
 "Show/hide sidebar": "إظهار/إخفاء الشريط الجانبي", "Next page": "الصفحة التالية", "Previous page": "الصفحة السابقة", "Rotate right": "تدوير لليمين", "Rotate left": "تدوير لليسار",
 "Delete selected pages": "حذف الصفحات المحددة", "Insert blank page after": "إدراج صفحة فارغة بعد",
 "Duplicate pages": "تكرار الصفحات", "Extract pages to new PDF…": "استخراج الصفحات إلى ملف جديد…",
 "Insert pages from another PDF…": "إدراج صفحات من ملف آخر…", "Crop pages…": "قص الصفحات…",
 "Add page numbers / header / footer…": "إضافة ترقيم / رأس / تذييل…", "Add watermark…": "إضافة علامة مائية…",
 "Add bookmark here…": "إضافة إشارة مرجعية هنا…", "Fill form fields…": "تعبئة حقول النموذج…",
 "Redact text by search…": "حجب نص بالبحث…", "Apply redactions (permanent)": "تطبيق الحجب (نهائي)",
 "Flatten annotations && forms": "تثبيت التعليقات والنماذج", "OCR (make scanned PDF searchable)…": "التعرف على النص OCR (جعل الملف الممسوح قابلًا للبحث)…",
 "Compress / optimize (save copy)…": "ضغط / تحسين (حفظ نسخة)…", "Protect with password (save copy)…": "حماية بكلمة مرور (حفظ نسخة)…",
 "Remove password (save copy)…": "إزالة كلمة المرور (حفظ نسخة)…", "Remove metadata": "إزالة البيانات الوصفية",
 "Preferences…": "التفضيلات…", "About": "حول البرنامج", "Open": "فتح", "Print": "طباعة",
 "Previous match": "النتيجة السابقة", "Next match": "النتيجة التالية", "Search…": "بحث…", "Color": "اللون",
 "Width": "السُمك", "Font size": "حجم الخط", "Pointer": "مؤشر", "Hand": "يد", "Select text": "تحديد نص",
 "Highlight": "تظليل", "Underline": "تسطير", "Strikeout": "شطب", "Note": "ملاحظة", "Add text": "إضافة نص",
 "Edit text": "تعديل نص", "Draw": "رسم حر", "Rectangle": "مستطيل", "Ellipse": "بيضاوي", "Line": "خط",
 "Arrow": "سهم", "Image/Signature": "صورة / توقيع", "Stamp": "ختم", "Redact": "حجب", "Eraser": "ممحاة",
 "Bookmarks": "الإشارات المرجعية",
 # print
 "Printer": "الطابعة", "Print to PDF file instead": "طباعة إلى ملف PDF بدلًا من ذلك", "Copies": "عدد النسخ",
 "Collate": "ترتيب النسخ", "Grayscale (black & white)": "تدرج رمادي (أبيض وأسود)", "Duplex": "الطباعة على الوجهين",
 "Paper": "الورق", "Orientation": "الاتجاه", "Pages to print": "الصفحات المراد طباعتها", "Range": "النطاق",
 "Reverse order": "عكس الترتيب", "Page handling": "التعامل مع الصفحة", "Pages per sheet": "صفحات في الورقة",
 "Booklet (print duplex, flip on short edge)": "كتيّب (طباعة وجهين، القلب على الحافة القصيرة)", "Sizing": "الحجم",
 "Scale": "النسبة", "Page borders": "حدود الصفحات", "Print comments && form fields": "طباعة التعليقات وحقول النموذج",
 "Quality (DPI)": "الجودة (DPI)", "Cancel": "إلغاء", "Preview sheet": "معاينة الورقة", "All": "الكل",
 "Current page": "الصفحة الحالية", "Odd pages": "الصفحات الفردية", "Even pages": "الصفحات الزوجية", "Custom": "مخصص",
 "Fit": "ملاءمة", "Actual size": "الحجم الفعلي", "Shrink oversized": "تصغير الكبير فقط", "Custom scale": "نسبة مخصصة",
 "Auto": "تلقائي", "Portrait": "طولي", "Landscape": "عرضي", "Off": "إيقاف", "Long edge": "الحافة الطويلة",
 "Short edge": "الحافة القصيرة", "Printer default": "افتراضي الطابعة", "e.g. 1-5, 8, 11-13": "مثال: 1-5, 8, 11-13",
 "No pages selected.": "لم يتم تحديد صفحات.", "Printing…": "جاري الطباعة…", "Print to PDF": "طباعة إلى PDF",
 # messages / dialogs
 "Open a PDF first.": "افتح ملف PDF أولًا.", "Password required": "كلمة المرور مطلوبة", "Enter password:": "أدخل كلمة المرور:",
 "Save as": "حفظ باسم", "Save changes?": "هل تريد حفظ التغييرات؟", "Discard": "تجاهل",
 "Drag over text to highlight": "اسحب فوق النص لتظليله", "Click a line of text to edit it": "اضغط على سطر نص لتعديله",
 "Click or drag to place a stamp": "اضغط أو اسحب لوضع ختم",
 "Drag to mark an area, then Tools ▸ Apply redactions": "اسحب لتحديد منطقة ثم من أدوات ◂ تطبيق الحجب",
 "Click an annotation to delete it": "اضغط على تعليق لحذفه", "Drag over text to select it, then use the floating toolbar": "اسحب فوق النص لتحديده ثم استخدم الشريط العائم",
 "Click an annotation to select it · Delete removes it · double-click edits a note": "اضغط على تعليق لتحديده · Delete يحذفه · الضغط مرتين يعدّل الملاحظة",
 "No selectable text there (try OCR for scanned files)": "لا يوجد نص قابل للتحديد هنا (جرّب OCR للملفات الممسوحة)",
 "No text under the cursor": "لا يوجد نص تحت المؤشر", "Note text:": "نص الملاحظة:", "Edit note": "تعديل الملاحظة",
 "Text (Arabic supported):": "النص (العربي مدعوم):", "Image / signature": "صورة / توقيع", "Stamp:": "الختم:", "Text:": "النص:",
 "Can't delete all pages.": "لا يمكن حذف كل الصفحات.", "Save extracted pages": "حفظ الصفحات المستخرجة",
 "Insert pages from": "إدراج صفحات من", "Crop": "قص", "Trim margin from every side (points, 72 = 1 inch):": "قص الهامش من كل الجوانب (نقاط، 72 = بوصة واحدة):",
 "Header / footer / page numbers": "رأس / تذييل / ترقيم", "Text ({n} = number, {total})": "النص ({n} = رقم الصفحة، {total} = الإجمالي)",
 "Position": "الموضع", "Footer center": "تذييل في المنتصف", "Footer right": "تذييل يمين", "Footer left": "تذييل يسار",
 "Header center": "رأس في المنتصف", "Header right": "رأس يمين", "Header left": "رأس يسار",
 "all pages (or e.g. 2-10)": "كل الصفحات (أو مثال 2-10)", "Watermark": "علامة مائية", "Text": "النص", "Size": "الحجم",
 "Angle": "الزاوية", "Opacity": "الشفافية", "Bookmark": "إشارة مرجعية", "Title:": "العنوان:",
 "This PDF has no fillable form fields.": "لا يحتوي هذا الملف على حقول نموذج قابلة للتعبئة.", "Fill form": "تعبئة النموذج",
 "Text to find and black out (everywhere):": "النص المراد البحث عنه وحجبه (في كل المستند):", "Nothing found.": "لم يتم العثور على شيء.",
 "Permanently remove the content under all redaction boxes?": "إزالة المحتوى تحت كل مربعات الحجب نهائيًا؟",
 "OCR needs Tesseract. Install it from the link below (tick Arabic during setup), then try again.": "يحتاج OCR إلى برنامج Tesseract. ثبّته من الرابط التالي (فعّل العربية أثناء التثبيت) ثم أعد المحاولة.",
 "OCR language": "لغة OCR", "Language:": "اللغة:", "Running OCR…": "جاري التعرف على النص…", "Compress": "ضغط",
 "Image quality:": "جودة الصور:", "Light (keep quality)": "خفيف (الحفاظ على الجودة)", "Medium (150 dpi)": "متوسط (150 dpi)",
 "Strong (96 dpi)": "قوي (96 dpi)", "Save compressed copy": "حفظ نسخة مضغوطة", "Protect": "حماية",
 "Open password": "كلمة مرور الفتح", "Owner password": "كلمة مرور المالك", "Allow printing": "السماح بالطباعة",
 "Allow copying text": "السماح بنسخ النص", "Allow editing": "السماح بالتعديل", "Save protected copy": "حفظ نسخة محمية",
 "Save copy without password": "حفظ نسخة بدون كلمة مرور", "Document properties": "خصائص المستند", "Title": "العنوان",
 "Author": "المؤلف", "Subject": "الموضوع", "Keywords": "الكلمات المفتاحية", "Producer": "المنتج",
 "Choose PDFs to merge (in order)": "اختر ملفات PDF للدمج (بالترتيب)", "Merge - drag to reorder": "دمج - اسحب لإعادة الترتيب",
 "Split": "تقسيم", "Pages per file:": "عدد الصفحات في كل ملف:", "Output folder": "مجلد الإخراج", "Choose images": "اختر الصور",
 "Export": "تصدير", "DPI:": "الدقة DPI:", "Exported": "تم التصدير", "Save text": "حفظ النص",
 "PDF viewer, editor and printer.": "عارض ومحرر وطابعة ملفات PDF.", "Built with PySide6 + PyMuPDF.": "مبني باستخدام PySide6 + PyMuPDF.",
 # welcome / splash
 "View, edit and print PDF files": "اعرض وعدّل واطبع ملفات PDF", "Open a PDF": "فتح ملف PDF", "Merge PDFs": "دمج ملفات",
 "Images to PDF": "صور إلى PDF", "Recent files": "الملفات الأخيرة", "No recent files": "لا توجد ملفات حديثة",
 "Drag a PDF here to open it": "اسحب ملف PDF هنا لفتحه", "Loading…": "جاري التحميل…",
 # settings
 "General": "عام", "Appearance": "المظهر", "Toolbars": "أشرطة الأدوات", "Viewer": "العارض", "Printing": "الطباعة",
 "Language": "اللغة", "Default tool": "الأداة الافتراضية", "Show splash screen on start": "إظهار شاشة البداية عند التشغيل",
 "Show welcome page when no file is open": "إظهار صفحة الترحيب عند عدم فتح ملف", "Remember window size and position": "تذكّر حجم النافذة ومكانها",
 "Zoom when opening a file": "الزووم عند فتح ملف", "Remember last page and zoom for each file": "تذكّر آخر صفحة وزووم لكل ملف", "Show sidebar on open": "إظهار الشريط الجانبي عند الفتح",
 "Night mode for pages (default)": "الوضع الليلي للصفحات (افتراضي)", "Recent files to keep": "عدد الملفات الأخيرة المحفوظة",
 "Undo levels": "مستويات التراجع", "Ask before deleting pages": "اسأل قبل حذف الصفحات", "Reopen last session on start": "إعادة فتح آخر جلسة عند التشغيل",
 "Remember last": "آخر زووم مستخدم", "Theme": "السمة (الثيم)", "Light": "فاتح", "Dark": "داكن", "System": "حسب النظام",
 "Accent color": "لون التمييز", "Interface font": "خط الواجهة", "Interface font size": "حجم خط الواجهة",
 "Show status bar": "إظهار شريط الحالة", "Rounded corners": "زوايا مستديرة", "Icon color": "لون الأيقونات", "Accent": "لون التمييز",
 "Main toolbar style": "شكل الشريط الرئيسي", "Tools toolbar style": "شكل شريط الأدوات", "Tools toolbar position": "مكان شريط الأدوات",
 "Icon size": "حجم الأيقونات", "Show main toolbar": "إظهار الشريط الرئيسي", "Show tools toolbar": "إظهار شريط الأدوات",
 "Show color / width / font bar": "إظهار شريط اللون / السُمك / الخط", "Icon only": "أيقونة فقط", "Icon + text": "أيقونة ونص",
 "Icon above text": "الأيقونة فوق النص", "Text only": "نص فقط", "Left": "يسار", "Top": "أعلى", "Right": "يمين",
 "Background color": "لون الخلفية", "Gap between pages": "المسافة بين الصفحات", "Thumbnail size": "حجم الصور المصغرة",
 "Page layout": "تخطيط الصفحات", "Single page": "صفحة واحدة", "Two pages": "صفحتان متجاورتان", "Page border": "حدود الصفحة",
 "Zoom step": "خطوة الزووم", "Search highlight color": "لون تمييز نتائج البحث", "Default drawing color": "لون الرسم الافتراضي",
 "Highlight color": "لون التظليل", "Default line width": "سُمك الخط الافتراضي", "Default text size": "حجم النص الافتراضي",
 "Font for added text": "خط النص المضاف", "Signature image": "صورة التوقيع", "empty = ask every time": "فارغ = اسأل في كل مرة",
 "Default quality (DPI)": "الجودة الافتراضية (DPI)", "Default paper": "الورق الافتراضي", "Grayscale by default": "أبيض وأسود افتراضيًا",
 "Print comments by default": "طباعة التعليقات افتراضيًا", "OK": "موافق", "Apply": "تطبيق", "Restore Defaults": "استعادة الافتراضي",
 "Search settings…": "ابحث في الإعدادات…", "Startup": "بدء التشغيل", "Files": "الملفات", "Theme": "السمة (الثيم)",
 "Interface": "الواجهة", "Icons": "الأيقونات", "Style": "الشكل", "Visible tools": "الأدوات الظاهرة", "Quality & zoom": "الجودة والزووم",
 "Sidebar": "الشريط الجانبي", "Defaults": "الإعدادات الافتراضية", "Author": "المؤلف", "Signature": "التوقيع", "Annotations": "التعليقات",
 "Advanced": "متقدم", "Density": "الكثافة", "Compact": "مضغوط", "Normal": "عادي", "Comfortable": "مريح", "Show tooltips": "إظهار التلميحات",
 "Icon style": "نمط الأيقونات", "Duotone": "ثنائي اللون", "Outline": "خطوط فقط", "Show icons in menus": "إظهار أيقونات في القوائم",
 "Page shadow": "ظل الصفحة", "Rendering quality": "جودة العرض", "Standard": "عادية", "High": "عالية", "Ultra": "فائقة",
 "Highlight opacity": "شفافية التظليل", "Redaction color": "لون الحجب", "Author name for comments": "اسم كاتب التعليقات",
 "Optimize file when saving": "تحسين الملف عند الحفظ", "Auto-backup every": "نسخة احتياطية تلقائية كل", "Off ": "إيقاف",
 "Default sizing": "حجم الطباعة الافتراضي", "Default duplex": "الوجهين الافتراضي", "Default pages per sheet": "صفحات الورقة الافتراضية",
 "Remember last printer": "تذكّر آخر طابعة", "Export settings…": "تصدير الإعدادات…", "Import settings…": "استيراد الإعدادات…",
 "Clear recent files": "مسح قائمة الملفات الأخيرة", "Open settings folder": "فتح مجلد الإعدادات", "Reset all settings": "إعادة كل الإعدادات للافتراضي",
 "Reset all settings to defaults?": "إعادة كل الإعدادات إلى الوضع الافتراضي؟", "Settings exported": "تم تصدير الإعدادات", "Settings imported": "تم استيراد الإعدادات",
 "Auto-saved backup": "تم حفظ نسخة احتياطية تلقائية", "Presets": "ألوان جاهزة", "Custom…": "لون مخصص…", "Select all tools": "إظهار كل الأدوات",
 "Command palette…": "لوحة الأوامر…", "Type a command…": "اكتب أمرًا…", "Copy selected text": "نسخ النص المحدد",
 "Copy": "نسخ", "Add note": "إضافة ملاحظة", "Search": "بحث", "Tool": "أداة", "No matching command": "لا يوجد أمر مطابق",
 "Switch to dark theme": "التبديل للثيم الداكن", "Switch to light theme": "التبديل للثيم الفاتح", "Language: English": "اللغة: English",
 "Language: العربية": "اللغة: العربية", "Reading": "القراءة", "Windows 11": "ويندوز 11", "Fluent": "Fluent",
 "Show floating toolbar on text selection": "إظهار شريط عائم عند تحديد نص",
 "Copy, highlight, underline and note right next to the selected text": "نسخ وتظليل وتسطير وملاحظة بجوار النص المحدد مباشرة",
 "Windows 11 title bar color": "لون شريط عنوان ويندوز 11", "Title bar follows the app theme": "شريط العنوان يتبع ثيم البرنامج",
 "Mica backdrop (experimental, restart needed)": "خلفية Mica (تجريبي، يحتاج إعادة تشغيل)",
 "Translucent background like Windows 11 apps. Turn off if the window looks wrong": "خلفية شفافة مثل تطبيقات ويندوز 11. أوقفها لو شكل النافذة غير سليم",
 "Higher = sharper text, uses more memory": "أعلى = نص أوضح، ويستهلك ذاكرة أكثر",
 "New document": "مستند جديد", "Copy to new document": "نسخ إلى مستند جديد", "Move to new document": "نقل إلى مستند جديد",
 "Copy to": "نسخ إلى", "Drag pages here from another document": "اسحب الصفحات إلى هنا من مستند آخر",
 "Drag pages to another document's tab or the + button. Hold Shift to move, Ctrl to duplicate.": "اسحب الصفحات إلى تبويب مستند آخر أو إلى زر +. اضغط Shift للنقل أو Ctrl للتكرار.",
 "Nothing to save yet": "لا يوجد ما يُحفظ بعد", "New document (Ctrl+N)": "مستند جديد (Ctrl+N)", "Rotate right": "تدوير لليمين",
 "Delete pages": "حذف الصفحات",
 "Yes": "نعم", "No": "لا", "Close": "إغلاق", "Save as…": "حفظ باسم…",
}
PATTERNS = [(re.compile(p, re.S), t) for p, t in [
    (r"Delete (\d+) page\(s\)\?", "حذف {0} صفحة؟"), (r"Saved (.+) \((\d+) KB\)", "تم الحفظ: {0} ({1} كيلوبايت)"),
    (r"Saved (.+)", "تم الحفظ: {0}"), (r"(\d+) match\(es\)", "{0} نتيجة"), (r"Copied (\d+) word\(s\)", "تم نسخ {0} كلمة"),
    (r"Could not open file:\n(.+)", "تعذّر فتح الملف:\n{0}"), (r"Save failed:\n(.+)", "فشل الحفظ:\n{0}"),
    (r"Skipped (.+): (.+)", "تم تخطي {0}: {1}"), (r"Permanently remove (\d+) occurrence\(s\)\?", "إزالة {0} موضع نهائيًا؟"),
    (r"Split into (\d+) file\(s\)", "تم التقسيم إلى {0} ملف"), (r"Flatten failed: (.+)", "فشل التثبيت: {0}"),
    (r"OCR failed:\n(.+)", "فشل التعرف على النص:\n{0}"), (r"(\d+) page\(s\) → (\d+) sheet\(s\)", "{0} صفحة ← {1} ورقة"),
    (r"(.+) \(p\.(\d+)\)", "{0} (ص.{1})"),
    (r"Copied (\d+) page\(s\) to (.+)", "تم نسخ {0} صفحة إلى {1}"), (r"Moved (\d+) page\(s\) to (.+)", "تم نقل {0} صفحة إلى {1}"),
    (r"Inserted (\d+) page\(s\)", "تم إدراج {0} صفحة"),
    (r"Selected: (.+) — press Delete to remove it, double-click to edit", "محدد: {0} — اضغط Delete للحذف، واضغط مرتين للتعديل"),
]]


def _tr_ar(s):
    core = s.strip()
    if not core:
        return s
    lead, trail = s[:len(s) - len(s.lstrip())], s[len(s.rstrip()):]
    key = re.sub(r"(?<!&)&(?=[^&\s])", "", core)
    v = AR.get(key)
    if v is None:
        for rx, t in PATTERNS:
            m = rx.fullmatch(key)
            if m:
                v = t.format(*m.groups()); break
    return lead + v + trail if v else s


def tr(s):
    return _tr_ar(s) if (LANG == "ar" and isinstance(s, str)) else s


def app_name():
    return APP


def mcombo(vals):
    c = QComboBox(); c.setProperty("tr_items", True)
    for v in vals:
        c.addItem(tr(v), v)
    return c


def cdata(c):
    d = c.currentData()
    return d if d is not None else c.currentText()


def cset(c, v):
    i = c.findData(v)
    if i < 0:
        i = c.findText(str(v))
    if i >= 0:
        c.setCurrentIndex(i)


def _sync(o, name, get, put):
    try:
        cur = get()
    except Exception:
        return
    if not cur or not isinstance(cur, str):
        return
    en, last = o.property("_en_" + name), o.property("_tr_" + name)
    base = en if (en is not None and cur in (en, last)) else cur
    new = _tr_ar(base) if LANG == "ar" else base
    if new != cur:
        put(new)
    if new != base or en is not None:
        o.setProperty("_en_" + name, base); o.setProperty("_tr_" + name, new)


def retranslate(root):
    for o in [root] + root.findChildren(QObject):
        if isinstance(o, QAction):
            _sync(o, "t", o.text, o.setText); _sync(o, "tt", o.toolTip, o.setToolTip)
        elif isinstance(o, QMenu):
            _sync(o, "t", o.title, o.setTitle)
        elif isinstance(o, QToolButton):
            pass
        elif isinstance(o, QGroupBox):
            _sync(o, "t", o.title, o.setTitle)
        elif isinstance(o, QAbstractButton):
            _sync(o, "t", o.text, o.setText); _sync(o, "tt", o.toolTip, o.setToolTip)
        elif isinstance(o, QLabel):
            _sync(o, "t", o.text, o.setText)
        elif isinstance(o, QLineEdit):
            _sync(o, "p", o.placeholderText, o.setPlaceholderText)
        elif isinstance(o, QTabWidget):
            for i in range(o.count()):
                _sync(o, f"tab{i}", lambda i=i: o.tabText(i), lambda v, i=i: o.setTabText(i, v))
        elif isinstance(o, QComboBox) and o.property("tr_items"):
            for i in range(o.count()):
                d = o.itemData(i)
                if isinstance(d, str):
                    o.setItemText(i, tr(d))
        if isinstance(o, QWidget) and o.isWindow():
            _sync(o, "w", o.windowTitle, o.setWindowTitle)


def win11_build():
    try:
        return sys.getwindowsversion().build if sys.platform == "win32" else 0
    except Exception:
        return 0


def mica_on():
    return bool(cget("mica")) and win11_build() >= 22621


def win11_style(w):
    """Windows 11: title bar that follows the theme (and blends with the app), rounded corners, optional Mica."""
    b = win11_build()
    if b < 22000:
        return
    try:
        import ctypes
        from ctypes import wintypes
        dwm = ctypes.windll.dwmapi
        hwnd = wintypes.HWND(int(w.winId()))

        def put(attr, val):
            v = ctypes.c_int(val); dwm.DwmSetWindowAttribute(hwnd, attr, ctypes.byref(v), 4)

        def colorref(c):
            return c.red() | (c.green() << 8) | (c.blue() << 16)
        put(20, 1 if IS_DARK else 0)          # dark / light title bar
        put(33, 2)                             # rounded corners
        if cget("titlebar_blend"):
            pal = QApplication.palette()
            put(35, colorref(pal.color(QPalette.ColorRole.Window)))      # caption colour = app background
            put(36, colorref(pal.color(QPalette.ColorRole.WindowText)))  # caption text
        if mica_on() and isinstance(w, QMainWindow):
            class MARGINS(ctypes.Structure):
                _fields_ = [("l", ctypes.c_int), ("r", ctypes.c_int), ("t", ctypes.c_int), ("b", ctypes.c_int)]
            dwm.DwmExtendFrameIntoClientArea(hwnd, ctypes.byref(MARGINS(-1, -1, -1, -1)))
            put(38, 2)                         # system backdrop: Mica
    except Exception:
        pass


class TrFilter(QObject):
    """Translates dialogs when they appear, hides tooltips if disabled, styles new windows for Windows 11."""
    def eventFilter(self, o, e):
        t = e.type()
        if t == QEvent.Type.ToolTip and not cget("show_tooltips"):
            return True
        if t == QEvent.Type.Show and isinstance(o, QWidget) and o.isWindow():
            if LANG == "ar":
                retranslate(o)
            if isinstance(o, QDialog):
                win11_style(o)
        return False


def set_language(code):
    global LANG, _QT_TR
    LANG = code if code in ("en", "ar") else "en"
    app = QApplication.instance()
    app.setLayoutDirection(Qt.LayoutDirection.RightToLeft if LANG == "ar" else Qt.LayoutDirection.LeftToRight)
    if _QT_TR:
        app.removeTranslator(_QT_TR); _QT_TR = None
    if LANG == "ar":
        t = QTranslator()
        try:
            if t.load("qtbase_ar", QLibraryInfo.path(QLibraryInfo.LibraryPath.TranslationsPath)):
                app.installTranslator(t); _QT_TR = t
        except Exception:
            pass


def install_hooks():
    _show = QStatusBar.showMessage
    QStatusBar.showMessage = lambda self, t, ms=0: _show(self, tr(t), ms)
    _gi = QInputDialog.getItem

    def getItem(parent, title, label, items, current=0, editable=True, *a, **k):
        shown = [tr(i) for i in items]
        text, ok = _gi(parent, tr(title), tr(label), shown, current, editable, *a, **k)
        return dict(zip(shown, items)).get(text, text), ok
    QInputDialog.getItem = staticmethod(getItem)
    for cls, names in ((QFileDialog, ("getOpenFileName", "getOpenFileNames", "getSaveFileName", "getExistingDirectory")),):
        for n in names:
            def mk(orig):
                return staticmethod(lambda parent=None, caption="", *a, **k: orig(parent, tr(caption), *a, **k))
            setattr(cls, n, mk(getattr(cls, n)))



# ───────────────────────── icons (drawn in code, follow the theme) ─────────────────────────
class _K:
    pass


def _pp(pts, close=False):
    path = QPainterPath(QPointF(*pts[0]))
    for x, y in pts[1:]:
        path.lineTo(x, y)
    if close:
        path.closeSubpath()
    return path
def _L(p, *a): p.drawLine(QLineF(*a))
def _R(p, x, y, w, h, r=0): p.drawRoundedRect(QRectF(x, y, w, h), r, r)
def _E(p, x, y, w, h): p.drawEllipse(QRectF(x, y, w, h))
def _O(p, path):
    p.save(); p.setBrush(Qt.BrushStyle.NoBrush); p.drawPath(path); p.restore()
def _OP(p, pts): _O(p, _pp(pts))
def _fill(p, c, fn):
    p.save(); p.setPen(Qt.PenStyle.NoPen); p.setBrush(c); fn(); p.restore()
def _ac(p, k):
    p.setPen(QPen(k.a, 1.7, Qt.PenStyle.SolidLine, Qt.PenCapStyle.RoundCap, Qt.PenJoinStyle.RoundJoin))
def _mc(p, k):
    p.setPen(QPen(k.c, 1.7, Qt.PenStyle.SolidLine, Qt.PenCapStyle.RoundCap, Qt.PenJoinStyle.RoundJoin))
def _A(p): _OP(p, [(7, 17), (12, 4), (17, 17)]); _L(p, 9.2, 12.5, 14.8, 12.5)
def _page(p, x=5, y=3, w=14, h=18, f=5):
    p.drawPath(_pp([(x, y), (x + w - f, y), (x + w, y + f), (x + w, y + h), (x, y + h)], True))
    _OP(p, [(x + w - f, y), (x + w - f, y + f), (x + w, y + f)])
def _arrow(p, x1, y1, x2, y2, s=3.2):
    _L(p, x1, y1, x2, y2)
    a = math.atan2(y2 - y1, x2 - x1)
    for d in (2.6, -2.6):
        _L(p, x2, y2, x2 - s * math.cos(a + d * 0.3), y2 - s * math.sin(a + d * 0.3))

def _i_pointer(p, k): p.drawPath(_pp([(6, 3), (6, 18), (10, 14.5), (13, 20.5), (15.5, 19.3), (12.6, 13.4), (17.5, 13.2)], True))
def _i_hand(p, k):
    _R(p, 7, 11, 10, 9, 3)
    for x, y in [(8.7, 6), (11.2, 4.5), (13.7, 5), (16.2, 7.5)]: _L(p, x, 11, x, y)
    _OP(p, [(7, 15), (4.5, 12.5)])
def _i_select(p, k): _L(p, 12, 4, 12, 20); _L(p, 9, 4, 15, 4); _L(p, 9, 20, 15, 20)
def _i_highlight(p, k):
    _fill(p, QColor(255, 214, 0, 215), lambda: p.drawRoundedRect(QRectF(3, 13, 18, 7), 2, 2)); _A(p)
def _i_underline(p, k): _A(p); _ac(p, k); _L(p, 5, 20.5, 19, 20.5)
def _i_strike(p, k):
    _A(p); p.setPen(QPen(QColor("#e53935"), 1.8, Qt.PenStyle.SolidLine, Qt.PenCapStyle.RoundCap)); _L(p, 3, 12, 21, 12)
def _i_note(p, k):
    p.drawPath(_pp([(4, 4), (20, 4), (20, 15), (15, 20), (4, 20)], True)); _OP(p, [(15, 20), (15, 15), (20, 15)])
    _ac(p, k); _L(p, 7, 9, 17, 9); _L(p, 7, 13, 11, 13)
def _i_text(p, k): _L(p, 5, 5, 19, 5); _L(p, 12, 5, 12, 19); _ac(p, k); _L(p, 9, 19, 15, 19)
def _i_edit(p, k): p.drawPath(_pp([(4, 20), (5, 15), (16, 4), (20, 8), (9, 19)], True)); _ac(p, k); _L(p, 14, 6, 18, 10)
def _i_ink(p, k):
    path = QPainterPath(QPointF(4, 17)); path.cubicTo(8, 4, 12, 24, 20, 7); _O(p, path)
def _i_rect(p, k): _R(p, 4, 6, 16, 12, 2)
def _i_ellipse(p, k): _E(p, 4, 6, 16, 12)
def _i_line(p, k): _L(p, 5, 19, 19, 5)
def _i_arrow(p, k): _L(p, 5, 19, 19, 5); _ac(p, k); _L(p, 19, 5, 12.5, 5.5); _L(p, 19, 5, 18.5, 11.5)
def _i_image(p, k):
    _R(p, 3, 5, 18, 14, 2.5); _ac(p, k); _E(p, 7, 8, 3, 3); _OP(p, [(3, 17), (9, 12), (13, 16), (16, 13), (21, 18)])
def _i_stamp(p, k): _E(p, 8, 3, 8, 8); _L(p, 12, 11, 12, 15); _ac(p, k); _R(p, 5, 15, 14, 4, 1.5)
def _i_redact(p, k):
    _L(p, 4, 5, 20, 5); _L(p, 4, 19, 20, 19); _fill(p, k.a if k.duo else k.c, lambda: p.drawRoundedRect(QRectF(3, 9, 18, 6), 1.5, 1.5))
def _i_eraser(p, k): p.drawPath(_pp([(3, 15), (12, 5), (20, 12), (13, 20)], True)); _ac(p, k); _L(p, 7.5, 10, 15, 16.5); _L(p, 13, 20, 21, 20)
def _i_open(p, k): p.drawPath(_pp([(3, 6), (9, 6), (11, 8), (20, 8), (20, 19), (3, 19)], True))
def _i_save(p, k): _R(p, 4, 4, 16, 16, 2.5); _ac(p, k); _R(p, 8, 4, 8, 5); _R(p, 7, 13, 10, 7)
def _i_saveas(p, k): _i_save(p, k); _mc(p, k); _L(p, 18, 15, 22, 15); _L(p, 20, 13, 20, 17)
def _i_print(p, k): _R(p, 5, 9, 14, 8, 2); _ac(p, k); _R(p, 8, 4, 8, 5); _R(p, 8, 14, 8, 6)
def _i_undo(p, k):
    _OP(p, [(9, 6), (4, 10), (9, 14)]); path = QPainterPath(QPointF(4, 10)); path.lineTo(14, 10)
    path.cubicTo(20, 10, 20, 19, 14, 19); path.lineTo(9, 19); _O(p, path)
def _i_zoomout(p, k): _E(p, 4, 4, 11, 11); _L(p, 13, 13, 20, 20); _ac(p, k); _L(p, 7, 9.5, 12, 9.5)
def _i_zoomin(p, k): _i_zoomout(p, k); _L(p, 9.5, 7, 9.5, 12)
def _i_fitw(p, k):
    _L(p, 4, 12, 20, 12); _OP(p, [(8, 9), (4, 12), (8, 15)]); _OP(p, [(16, 9), (20, 12), (16, 15)])
    _ac(p, k); _L(p, 3, 5, 3, 19); _L(p, 21, 5, 21, 19)
def _i_fitp(p, k): _page(p, 6, 3, 12, 18, 4)
def _i_up(p, k): _OP(p, [(6, 15), (12, 9), (18, 15)])
def _i_down(p, k): _OP(p, [(6, 9), (12, 15), (18, 9)])
def _i_settings(p, k):
    _E(p, 9, 9, 6, 6); _E(p, 5.5, 5.5, 13, 13); _ac(p, k)
    for n in range(8):
        a = n * math.pi / 4; _L(p, 12 + 6.8 * math.cos(a), 12 + 6.8 * math.sin(a), 12 + 9.6 * math.cos(a), 12 + 9.6 * math.sin(a))
def _i_search(p, k): _E(p, 4, 4, 11, 11); _L(p, 13, 13, 20, 20)
def _i_rotr(p, k):
    path = QPainterPath(QPointF(12, 5)); path.arcTo(QRectF(5, 5, 14, 14), 90, -270); _O(p, path); _OP(p, [(9.5, 2), (12.5, 5), (9.5, 8)])
def _i_trash(p, k):
    _L(p, 5, 7, 19, 7); _OP(p, [(9, 7), (9, 4), (15, 4), (15, 7)]); p.drawPath(_pp([(7, 7), (8, 20), (16, 20), (17, 7)], True))
    _ac(p, k); _L(p, 10.5, 11, 10.5, 16); _L(p, 13.5, 11, 13.5, 16)
def _i_addpage(p, k): _page(p, 5, 3, 14, 18, 5); _ac(p, k); _L(p, 12, 11, 12, 17); _L(p, 9, 14, 15, 14)
def _i_copy(p, k): _R(p, 8, 8, 11, 12, 2.5); _OP(p, [(5, 16), (5, 5), (14, 5)])
def _i_extract(p, k): _page(p, 4, 3, 11, 18, 4); _ac(p, k); _arrow(p, 12, 14, 21, 14)
def _i_insert(p, k): _page(p, 9, 3, 11, 18, 4); _ac(p, k); _arrow(p, 12, 14, 3, 14)
def _i_crop(p, k): _OP(p, [(7, 2), (7, 17), (22, 17)]); _ac(p, k); _OP(p, [(2, 7), (17, 7), (17, 22)])
def _i_hash(p, k): _L(p, 9, 4, 7, 20); _L(p, 17, 4, 15, 20); _ac(p, k); _L(p, 4, 9, 20, 9); _L(p, 4, 15, 20, 15)
def _i_drop(p, k):
    path = QPainterPath(QPointF(12, 3)); path.cubicTo(19, 11, 19, 12, 19, 15); path.cubicTo(19, 19, 15.5, 21, 12, 21)
    path.cubicTo(8.5, 21, 5, 19, 5, 15); path.cubicTo(5, 12, 5, 11, 12, 3); p.drawPath(path)
def _i_bookmark(p, k): p.drawPath(_pp([(7, 3), (17, 3), (17, 21), (12, 16.5), (7, 21)], True))
def _i_form(p, k): _R(p, 4, 4, 16, 16, 3); _ac(p, k); _OP(p, [(8, 12), (11, 15), (16, 9)])
def _i_lock(p, k):
    _R(p, 5, 11, 14, 10, 2.5); path = QPainterPath(QPointF(8, 11)); path.lineTo(8, 8); path.arcTo(QRectF(8, 4, 8, 8), 180, -180); path.lineTo(16, 11); _O(p, path)
def _i_unlock(p, k):
    _R(p, 5, 11, 14, 10, 2.5); path = QPainterPath(QPointF(8, 11)); path.lineTo(8, 8); path.arcTo(QRectF(8, 4, 8, 8), 180, -180); _O(p, path)
def _i_compress(p, k):
    _L(p, 4, 12, 20, 12); _ac(p, k); _arrow(p, 12, 3, 12, 9); _arrow(p, 12, 21, 12, 15)
def _i_ocr(p, k):
    for pts in ([(4, 8), (4, 4), (8, 4)], [(16, 4), (20, 4), (20, 8)], [(20, 16), (20, 20), (16, 20)], [(8, 20), (4, 20), (4, 16)]): _OP(p, pts)
    _ac(p, k); _L(p, 9, 9, 15, 9); _L(p, 12, 9, 12, 16)
def _i_export(p, k): _OP(p, [(4, 14), (4, 20), (20, 20), (20, 14)]); _ac(p, k); _arrow(p, 12, 4, 12, 15)
def _i_import(p, k): _OP(p, [(4, 14), (4, 20), (20, 20), (20, 14)]); _ac(p, k); _arrow(p, 12, 15, 12, 4)
def _i_info(p, k): _E(p, 3, 3, 18, 18); _ac(p, k); _L(p, 12, 11, 12, 17); _fill(p, k.a if k.duo else k.c, lambda: p.drawEllipse(QRectF(11, 6.4, 2.2, 2.2)))
def _i_close(p, k): _L(p, 6, 6, 18, 18); _L(p, 18, 6, 6, 18)
def _i_merge(p, k): _OP(p, [(4, 5), (10, 5), (14, 12)]); _OP(p, [(4, 19), (10, 19), (14, 12)]); _ac(p, k); _arrow(p, 14, 12, 21, 12)
def _i_split(p, k): _L(p, 3, 12, 10, 12); _OP(p, [(10, 12), (14, 5), (19, 5)]); _OP(p, [(10, 12), (14, 19), (19, 19)]); _ac(p, k); _arrow(p, 17, 5, 21, 5, 2.4); _arrow(p, 17, 19, 21, 19, 2.4)
def _i_exit(p, k): _OP(p, [(10, 4), (5, 4), (5, 20), (10, 20)]); _ac(p, k); _arrow(p, 9, 12, 20, 12)
def _i_doc(p, k): _page(p, 5, 3, 14, 18, 5); _ac(p, k); _L(p, 8, 12, 16, 12); _L(p, 8, 16, 14, 16)
def _i_apply(p, k): _E(p, 3, 3, 18, 18); _ac(p, k); _OP(p, [(8, 12.5), (11, 15.5), (16, 9)])
def _i_flatten(p, k): p.drawPath(_pp([(12, 4), (21, 9), (12, 14), (3, 9)], True)); _ac(p, k); _OP(p, [(3, 13), (12, 18), (21, 13)])
def _i_meta(p, k): p.drawPath(_pp([(4, 5), (12, 5), (20, 13), (13, 20), (5, 12)], True)); _ac(p, k); _E(p, 7.2, 8.2, 2.6, 2.6)
def _i_fullscreen(p, k):
    for pts in ([(4, 9), (4, 4), (9, 4)], [(15, 4), (20, 4), (20, 9)], [(20, 15), (20, 20), (15, 20)], [(9, 20), (4, 20), (4, 15)]): _OP(p, pts)
def _i_sidebar(p, k): _R(p, 3, 4, 18, 16, 2.5); _ac(p, k); _L(p, 9, 4, 9, 20)
def _i_moon(p, k):
    a = QPainterPath(); a.addEllipse(QRectF(4, 4, 16, 16)); b = QPainterPath(); b.addEllipse(QRectF(9.5, 1.5, 13, 13)); p.drawPath(a.subtracted(b))
def _i_palette(p, k):
    _E(p, 3, 3, 18, 18)
    for x, y in [(8, 9), (12, 7), (16, 9), (8, 14.5)]: _fill(p, k.a if k.duo else k.c, lambda x=x, y=y: p.drawEllipse(QRectF(x - 1.3, y - 1.3, 2.6, 2.6)))
def _i_bars(p, k): _R(p, 3, 4, 18, 5, 2); _R(p, 3, 11, 18, 5, 2); _ac(p, k); _L(p, 6, 19.5, 18, 19.5)
def _i_eye(p, k):
    path = QPainterPath(QPointF(2, 12)); path.cubicTo(6, 5, 18, 5, 22, 12); path.cubicTo(18, 19, 6, 19, 2, 12); p.drawPath(path); _ac(p, k); _E(p, 9, 9, 6, 6)
def _i_sliders(p, k):
    _L(p, 4, 7, 20, 7); _L(p, 4, 12, 20, 12); _L(p, 4, 17, 20, 17); _ac(p, k); _E(p, 14, 5, 4, 4); _E(p, 6, 10, 4, 4); _E(p, 12, 15, 4, 4)
def _i_check(p, k): _OP(p, [(5, 12.5), (10, 17.5), (19, 7)])
def _i_measure(p, k):
    _R(p, 3, 8, 18, 8, 2); _ac(p, k)
    for x in (7, 11, 15): _L(p, x, 8, x, 12)
def _i_command(p, k): p.drawPath(_pp([(13, 3), (6, 13), (11, 13), (10, 21), (18, 10), (13, 10)], True))
def _i_globe(p, k): _E(p, 3, 3, 18, 18); _ac(p, k); _E(p, 8, 3, 8, 18); _L(p, 3, 12, 21, 12)
def _i_comment(p, k): p.drawPath(_pp([(4, 5), (20, 5), (20, 16), (11, 16), (7, 20), (7, 16), (4, 16)], True)); _ac(p, k); _L(p, 12, 8, 12, 13); _L(p, 9.5, 10.5, 14.5, 10.5)
def _i_keyboard(p, k):
    _R(p, 2, 6, 20, 12, 2.5); _ac(p, k)
    for x in (6, 10, 14, 18): _L(p, x, 10, x + 0.1, 10)
    _L(p, 7, 14, 17, 14)
def _i_pin(p, k): _E(p, 8, 3, 8, 8); _L(p, 12, 11, 12, 21)
def _i_sun(p, k):
    _E(p, 8, 8, 8, 8)
    for n in range(8):
        a = n * math.pi / 4; _L(p, 12 + 6 * math.cos(a), 12 + 6 * math.sin(a), 12 + 9 * math.cos(a), 12 + 9 * math.sin(a))
def _i_history(p, k): _E(p, 4, 4, 16, 16); _ac(p, k); _OP(p, [(12, 8), (12, 12), (15, 14)])
def _i_add(p, k): _L(p, 12, 5, 12, 19); _L(p, 5, 12, 19, 12)
def _i_more(p, k):
    for x in (6, 12, 18): _fill(p, k.c, lambda x=x: p.drawEllipse(QRectF(x - 1.5, 10.5, 3, 3)))
ICONS = {n[3:]: f for n, f in list(globals().items()) if n.startswith("_i_")}
ICONS["general"] = _i_settings
def _i_home(p, k):
    _OP(p, [(3, 11), (12, 3), (21, 11)]); p.drawPath(_pp([(5, 10), (5, 20), (19, 20), (19, 10)], False)); _ac(p, k); _R(p, 10, 14, 4, 6, 1)
ICONS["home"] = _i_home


def _fluent_icon(name, color, size):
    try:
        from fluent_icons import SVG
    except ImportError:
        return None
    svg = SVG.get(name)
    if not svg:
        return None
    r = QSvgRenderer(QByteArray(svg.replace("@C@", QColor(color).name()).encode("utf-8")))
    pm = QPixmap(size, size); pm.fill(Qt.GlobalColor.transparent)
    p = QPainter(pm); p.setRenderHint(QPainter.RenderHint.Antialiasing); p.setRenderHint(QPainter.RenderHint.SmoothPixmapTransform)
    r.render(p); p.end()
    return QIcon(pm)


_ICON_CACHE = {}
def make_icon(name, color, size=64, accent=None, style=None):
    st = style or cget("icon_style")
    ac = accent if accent is not None else cget("accent")
    ck = (name, QColor(color).name(), size, QColor(ac).name(), st)
    if ck in _ICON_CACHE:
        return _ICON_CACHE[ck]
    if (style or cget("icon_style")) == "Fluent":
        ic = _fluent_icon(name, color, size)
        if ic is not None:
            _ICON_CACHE[ck] = ic
            return ic
    pm = QPixmap(size, size); pm.fill(Qt.GlobalColor.transparent)
    p = QPainter(pm); p.setRenderHint(QPainter.RenderHint.Antialiasing); p.scale(size / 24, size / 24)
    k = _K(); k.c = QColor(color); k.a = QColor(accent) if accent is not None else ui_accent()
    k.duo = (style or cget("icon_style")) == "Duotone"
    if not k.duo:
        k.a = k.c
    tint = QColor(k.a); tint.setAlpha(62)
    _mc(p, k); p.setBrush(tint if k.duo else Qt.BrushStyle.NoBrush)
    mirror = name == "rotl"
    if name == "redo" or mirror:
        p.translate(24, 0); p.scale(-1, 1); name = "undo" if name == "redo" else "rotr"
    (ICONS.get(name) or ICONS["info"])(p, k); p.end()
    ic = QIcon(pm)
    _ICON_CACHE[ck] = ic
    return ic


# ───────────────────────── helpers ─────────────────────────
def qimg(pix):
    fmt = (QImage.Format.Format_Grayscale8 if pix.n == 1 else
           QImage.Format.Format_RGBA8888 if pix.alpha else QImage.Format.Format_RGB888)
    return QImage(pix.samples, pix.width, pix.height, pix.stride, fmt).copy()


def add_text(page, rect, text, size=12, color=(0, 0, 0), align="left", bold=False):
    """Real (searchable) text with Arabic shaping via MuPDF's HTML engine."""
    rtl = bool(re.search(r"[\u0590-\u08FF]", text))
    if rtl and align == "left":
        align = "right"
    r, g, b = [int(c * 255) for c in color]
    css, arch = "", None
    reg, bld = TEXT_FONT
    if os.path.isdir(FONT_DIR) and os.path.exists(os.path.join(FONT_DIR, reg)):
        css = (f"@font-face{{font-family:QF;src:url({reg});}}"
               f"@font-face{{font-family:QF;font-weight:bold;src:url({bld});}}*{{font-family:QF;}}")
        arch = fitz.Archive(FONT_DIR)
    body = html.escape(text).replace("\n", "<br>")
    h = (f'<div dir="{"rtl" if rtl else "ltr"}" style="font-size:{size}pt;color:rgb({r},{g},{b});'
         f'text-align:{align};font-weight:{"bold" if bold else "normal"}">{body}</div>')
    page.insert_htmlbox(rect, h, css=css, archive=arch)


def parse_range(s, n):
    out = []
    for part in re.split(r"[,\s;]+", s.strip()):
        if not part:
            continue
        try:
            if "-" in part:
                a, b = part.split("-", 1)
                a, b = int(a or 1), int(b or n)
                out += list(range(a, b + 1)) if a <= b else list(range(a, b - 1, -1))
            else:
                out.append(int(part))
        except ValueError:
            pass
    return [p - 1 for p in out if 1 <= p <= n]


def _rgba(c, a):
    return f"rgba({c.red()},{c.green()},{c.blue()},{a})"


def ui_accent(accent=None, dark=None):
    """Accent used for text/icons/borders. On dark backgrounds a deep accent (like burgundy) is lightened so it stays readable."""
    a = QColor(accent if accent is not None else cget("accent"))
    d = IS_DARK if dark is None else dark
    if d and a.lightness() < 130:
        a = a.lighter(175)
    return a


def view_bg_color():
    c = str(cget("view_bg"))
    return QColor("#191C23") if IS_DARK and c.lower() == "#e5e7eb" else QColor(c)


def _handle_pngs(color):
    """Small dotted 'grab' images for the native toolbar handle (drag it to move the bar)."""
    import tempfile
    out = []
    for horiz in (True, False):
        path = os.path.join(tempfile.gettempdir(), f"profolio_handle_{'h' if horiz else 'v'}_{color[1:]}.png")
        if not os.path.exists(path):
            pm = QPixmap(14, 30) if horiz else QPixmap(30, 14); pm.fill(Qt.GlobalColor.transparent)
            p = QPainter(pm); p.setRenderHint(QPainter.RenderHint.Antialiasing); p.setPen(Qt.PenStyle.NoPen); p.setBrush(QColor(color))
            for k in range(3):
                p.drawEllipse(QPointF(7, 7 + k * 8) if horiz else QPointF(7 + k * 8, 7), 1.7, 1.7)
            p.end(); pm.save(path)
        out.append(path.replace("\\", "/"))
    return out


def build_qss(dark, accent, rounded, density="Comfortable", mica=False):
    r = {"Sharp": 3, "Soft": 8, "Round": 12}.get(str(cget("corner_style")), 12)
    br = {"Square": 4, "Rounded": r, "Pill": 15}.get(str(cget("btn_shape")), r)
    pad = {"Compact": 2, "Normal": 4, "Comfortable": 6}.get(density, 4)
    if dark:
        bg, surf, surf2, bd, txt, mut = "#0E1015", "#161A22", "#1D222C", "#2A303C", "#E8EAF0", "#9AA3B2"
    else:
        bg, surf, surf2, bd, txt, mut = "#F4F5F8", "#FFFFFF", "#F0F2F6", "#E1E4EA", "#1B1F27", "#5F6877"
    op = max(50, min(100, cget("glass_opacity"))) / 100.0 if (cget("glass_ui") or cget("luxury_glass")) else 1.0
    panel = f"rgba(22, 26, 34, {op})" if dark else f"rgba(255, 255, 255, {op})"
    hov = "rgba(128,128,128,0.16)"
    a = accent.name()
    ac = ui_accent(accent, dark)
    al = ac.name()
    a14, a18, a28 = _rgba(ac, 0.14), _rgba(ac, 0.18), _rgba(ac, 0.28)
    gsurf = _rgba_hex(surf, op)
    hh, hv = _handle_pngs(mut)
    alpha_rules = "\n".join(f'QToolBar#{b}[balpha="{a_}"] {{ background:{_rgba_hex(surf, a_ / 100)}; }}'
                            for b in ("bar_main", "bar_opts", "bar_tools") for a_ in range(10, 101, 5))
    bar_bd = _rgba(ac, 0.60) if cget("bar_style") == "Glow" else bd
    return f"""
QMainWindow {{ background:{bg}; }}
QToolTip {{ background:{surf2}; color:{txt}; border:1px solid {bd}; padding:5px 8px; border-radius:{r}px; }}
QMenuBar {{ background:{bg}; border:0; padding:4px 10px; }}
QMenuBar::item {{ padding:{pad + 2}px 11px; border-radius:{r}px; background:transparent; color:{mut}; }}
QMenuBar::item:selected {{ background:{hov}; color:{txt}; }}
QMenu {{ background:{surf}; border:1px solid {bd}; padding:6px; border-radius:{r + 2}px; }}
QMenu::item {{ padding:{pad + 2}px 30px {pad + 2}px 12px; border-radius:{max(r - 2, 1)}px; }}
QMenu::item:selected {{ background:{a}; color:#ffffff; }}
QMenu::icon {{ padding-left:6px; }}
QMenu::separator {{ height:1px; background:{bd}; margin:5px 8px; }}

QToolBar {{ border:0; spacing:{pad - 1}px; padding:{pad}px; background:transparent; }}
QToolBar::separator {{ width:1px; background:{bd}; margin:7px 7px; }}
QToolBar#bar_main, QToolBar#bar_opts, QToolBar#bar_tools {{
    background:{gsurf}; border:1px solid {bar_bd}; border-radius:{r + 7}px; margin:4px 8px 2px 8px; padding:3px 8px; }}
QToolBar#bar_main[flat="true"], QToolBar#bar_opts[flat="true"], QToolBar#bar_tools[flat="true"] {{ background:{surf}; border:0; border-bottom:1px solid {bd}; border-radius:0px; margin:0px; }}
{alpha_rules}
QToolBar::handle:horizontal {{ image:url({hh}); width:16px; }}
QToolBar::handle:vertical {{ image:url({hv}); height:16px; }}
QFrame#bar_popup {{ background:{surf}; border:1px solid {bd}; border-radius:{r + 4}px; }}
QFrame#bar_popup QLabel {{ background:transparent; }}
QSlider::groove:horizontal {{ height:6px; background:{bd}; border-radius:3px; }}
QSlider::sub-page:horizontal {{ background:{al}; border-radius:3px; }}
QSlider::handle:horizontal {{ background:#ffffff; width:16px; height:16px; margin:-6px 0; border-radius:8px; }}
QToolButton {{ border:1px solid transparent; border-radius:{br}px; padding:{pad}px {pad + 3}px; color:{txt}; }}
QToolButton:hover {{ background:{hov}; }}
QToolButton:pressed {{ background:{a18}; }}
QToolButton:checked {{ background:{a18}; border:1px solid {al}; }}
QToolButton::menu-indicator {{ image:none; }}

QLineEdit, QComboBox {{ background:{surf2}; color:{txt}; border:1px solid {bd}; border-radius:{r}px; padding:{max(pad - 2, 1)}px 9px; min-height:22px; selection-background-color:{a}; }}
QLineEdit:focus, QComboBox:focus {{ border:1px solid {al}; }}
QComboBox QAbstractItemView {{ background:{surf}; border:1px solid {bd}; border-radius:{r}px; selection-background-color:{a}; selection-color:#ffffff; outline:0; padding:4px; }}
QPushButton {{ background:{surf2}; color:{txt}; border:1px solid {bd}; border-radius:{br}px; padding:{pad + 1}px 16px; }}
QPushButton:hover {{ border-color:{al}; }}
QPushButton:pressed {{ background:{a18}; }}
QPushButton:default {{ background:{a}; color:#ffffff; border-color:{a}; }}
QCheckBox, QRadioButton {{ spacing:8px; }}

QTabWidget::pane {{ border:0; border-top:1px solid {bd}; }}
QTabBar {{ background:transparent; }}
QTabBar::tab {{ background:transparent; color:{mut}; border:1px solid transparent; border-bottom:0; border-top-left-radius:{r + 1}px; border-top-right-radius:{r + 1}px; margin:6px 3px 0 3px; padding:{pad + 2}px 16px; }}
QTabBar::tab:hover {{ background:{hov}; color:{txt}; }}
QTabBar::tab:selected {{ background:{surf}; color:{txt}; font-weight:600; border:1px solid {bd}; border-bottom:0; border-top:2px solid {al}; }}

QListWidget, QTreeWidget {{ background:{panel}; border:1px solid {bd}; border-radius:{r + 1}px; outline:0; }}
QListWidget::item {{ border-radius:{r}px; padding:{max(pad - 1, 1)}px; }}
QListWidget::item:hover {{ background:{hov}; }}
QListWidget::item:selected, QTreeWidget::item:selected {{ background:{a28}; color:{txt}; }}
QListWidget#nav {{ background:transparent; border:0; }}
QListWidget#nav::item {{ padding:{pad + 4}px 10px; margin:1px 0; }}
QListWidget#nav::item:selected {{ background:{a}; color:#ffffff; }}
QLabel#hdr {{ font-weight:700; font-size:13px; padding:14px 2px 4px 2px; }}
QFrame#card {{ background:{panel}; border:1px solid {bd}; border-radius:{r + 3}px; }}
QFrame#row {{ background:transparent; border:0; border-top:1px solid {bd}; }}
QFrame#row[first="true"] {{ border-top:0; }}
QLabel#desc {{ color:{mut}; font-size:13px; }}
QFrame#fbar {{ background:{gsurf}; border:1px solid {bar_bd}; border-radius:{r + 2}px; }}
QFrame#fbar QToolButton {{ padding:5px 6px; }}
QDialog#palette {{ background:{surf}; border:1px solid {bd}; border-radius:14px; }}
QDialog#palette QListWidget {{ border:0; background:transparent; }}
QDialog#palette QLineEdit {{ font-size:15px; padding:9px 12px; }}
{"QMainWindow, QMenuBar, QToolBar, QStatusBar, QTabWidget::pane { background: transparent; }" if mica else ""}
QGroupBox {{ border:1px solid {bd}; border-radius:{r}px; margin-top:12px; padding-top:10px; }}
QGroupBox::title {{ subcontrol-origin:margin; left:10px; padding:0 4px; }}
QScrollBar:vertical {{ width:12px; background:transparent; margin:0; }}
QScrollBar::handle:vertical {{ background:rgba(128,128,128,0.40); border-radius:5px; min-height:30px; margin:2px; }}
QScrollBar::handle:vertical:hover {{ background:rgba(128,128,128,0.70); }}
QScrollBar:horizontal {{ height:12px; background:transparent; margin:0; }}
QScrollBar::handle:horizontal {{ background:rgba(128,128,128,0.40); border-radius:5px; min-width:30px; margin:2px; }}
QScrollBar::handle:horizontal:hover {{ background:rgba(128,128,128,0.70); }}
QScrollBar::add-line, QScrollBar::sub-line {{ width:0; height:0; }}
QScrollBar::add-page, QScrollBar::sub-page {{ background:transparent; }}
QStatusBar {{ border-top:1px solid {bd}; }}
QSplitter::handle {{ background:{bd}; }}
QWidget#custom_titlebar {{ background:{bg}; border-bottom:1px solid {bd}; }}
QToolButton#win_ctrl {{ border:0; border-radius:6px; padding:4px 10px; font-size:13px; }}
QToolButton#win_ctrl:hover {{ background:{hov}; }}
QToolButton#win_close:hover {{ background:#e81123; color:white; }}

QFrame#bottom_dock {{ background:{gsurf}; border:1px solid {bar_bd}; border-radius:22px; }}
QFrame#seg_ind {{ background:{a18}; border-radius:14px; border:0; }}
QFrame#bottom_dock QLabel#pg {{ font-weight:600; font-size:12px; padding:0 8px; background:transparent; }}
QToolButton#seg {{ border-radius:14px; padding:5px 13px; color:{mut}; font-size:12px; background:transparent; }}
QToolButton#seg:hover {{ color:{txt}; background:{hov}; }}
QToolButton#seg[active="true"] {{ color:{al}; font-weight:600; }}

QFrame#welcome_wrap {{ background:transparent; border:0; }}
QLabel#h_title {{ font-size:30px; font-weight:700; color:{txt}; background:transparent; }}
QLabel#ver {{ color:{al}; background:{a14}; border-radius:10px; padding:2px 9px; font-size:11px; font-weight:600; }}
QLabel#sec {{ font-weight:600; font-size:14px; color:{txt}; background:transparent; }}
QPushButton#action_card {{ background:{surf}; border:1px solid {bd}; border-radius:18px; text-align:left; padding:0; }}
QPushButton#action_card:hover {{ border-color:{al}; background:{surf2}; }}
QPushButton#action_card[primary="true"] {{ background:{a}; border-color:{a}; }}
QPushButton#action_card[primary="true"]:hover {{ background:{ac.darker(115).name() if dark else QColor(a).lighter(112).name()}; }}
QLabel#card_icon {{ background:{a14}; border-radius:13px; }}
QPushButton#action_card[primary="true"] QLabel#card_icon {{ background:rgba(255,255,255,0.20); }}
QLabel#card_title {{ font-weight:700; font-size:14px; color:{txt}; background:transparent; }}
QLabel#card_sub {{ font-size:12px; color:{mut}; background:transparent; }}
QPushButton#action_card[primary="true"] QLabel#card_title, QPushButton#action_card[primary="true"] QLabel#card_sub {{ color:#ffffff; }}
QPushButton#chip {{ background:{surf}; border:1px solid {bd}; border-radius:15px; padding:6px 16px; color:{txt}; }}
QPushButton#chip:hover {{ border-color:{al}; }}
QListWidget#recent {{ background:{surf}; border:1px solid {bd}; border-radius:20px; padding:8px; outline:0; }}
QListWidget#recent::item {{ border-radius:12px; padding:0; margin:1px 0; }}
QListWidget#recent::item:hover {{ background:{hov}; }}
QListWidget#recent::item:selected {{ background:{a18}; }}
QLabel#rname {{ font-weight:600; font-size:13px; background:transparent; color:{txt}; }}
QLabel#rpath {{ color:{mut}; font-size:12px; background:transparent; }}
QLabel#drop {{ border:1.5px dashed {bd}; border-radius:16px; color:{mut}; padding:20px; font-size:13px; }}
"""


def anim_ms():
    """Animation length in ms (0 = off). Honors the Animations setting and Reduce motion."""
    if cget("reduce_motion"):
        return 0
    return {"Off": 0, "Fast": 90, "Smooth": 170}.get(str(cget("anim_level")), 170)


def bar_px_map(key="bar_px"):
    try:
        d = json.loads(str(cget(key) or "{}"))
        return d if isinstance(d, dict) else {}
    except Exception:
        return {}


def _rgba_hex(h, a):
    return f"rgba({int(h[1:3], 16)},{int(h[3:5], 16)},{int(h[5:7], 16)},{a:.2f})"


def schedule_dark():
    h = time.localtime().tm_hour; a, b = cget("theme_dark_from"), cget("theme_dark_to")
    return (h >= a or h < b) if a > b else (a <= h < b)


def sc_overrides():
    try:
        d = json.loads(str(CFG.value("shortcuts", "{}") or "{}"))
        return d if isinstance(d, dict) else {}
    except Exception:
        return {}


def apply_theme(app, mode, accent, rounded=True, density="Comfortable", mica=False):
    global IS_DARK
    if app.style().objectName().lower() != "fusion":
        app.setStyle("Fusion")
    hints = app.styleHints()
    if mode == "System":
        try:
            hints.unsetColorScheme()
            dark = hints.colorScheme() == Qt.ColorScheme.Dark
        except Exception:
            dark = getattr(app, "_sys_dark", False)
    elif str(mode).startswith("Auto"):
        dark = schedule_dark()
        try:
            hints.setColorScheme(Qt.ColorScheme.Dark if dark else Qt.ColorScheme.Light)
        except Exception:
            pass
    else:
        dark = mode == "Dark"
        try:
            hints.setColorScheme(Qt.ColorScheme.Dark if dark else Qt.ColorScheme.Light)
        except Exception:
            pass
    IS_DARK = dark
    p = QPalette()
    cols = ({"Window": "#0E1015", "WindowText": "#E8EAF0", "Base": "#12151B", "AlternateBase": "#161A22", "Text": "#E8EAF0",
             "Button": "#1D222C", "ButtonText": "#E8EAF0", "ToolTipBase": "#1D222C", "ToolTipText": "#E8EAF0",
             "PlaceholderText": "#8A93A3", "Mid": "#2A303C", "Dark": "#0A0C10", "Light": "#2A303C"} if dark else
            {"Window": "#F4F5F8", "WindowText": "#1B1F27", "Base": "#FFFFFF", "AlternateBase": "#F0F2F6", "Text": "#1B1F27",
             "Button": "#F0F2F6", "ButtonText": "#1B1F27", "ToolTipBase": "#FFFFFF", "ToolTipText": "#1B1F27",
             "PlaceholderText": "#6B7381", "Mid": "#D5D9E0", "Dark": "#9AA0A8", "Light": "#FFFFFF"})
    for k, v in cols.items():
        p.setColor(getattr(QPalette.ColorRole, k), QColor(v))
    p.setColor(QPalette.ColorRole.Highlight, accent); p.setColor(QPalette.ColorRole.HighlightedText, QColor("#ffffff"))
    p.setColor(QPalette.ColorRole.Link, ui_accent(accent, dark))
    for role in (QPalette.ColorRole.WindowText, QPalette.ColorRole.Text, QPalette.ColorRole.ButtonText):
        p.setColor(QPalette.ColorGroup.Disabled, role, QColor("#6b7078" if dark else "#9aa0a8"))
    pk = (dark, QColor(accent).name())
    if getattr(app, "_pal_key", None) != pk:
        app.setPalette(p); app._pal_key = pk
    qss = build_qss(dark, accent, rounded, density, mica)
    if qss != getattr(app, "_qss", None):
        app.setStyleSheet(qss); app._qss = qss


# ───────────────────────── printing engine ─────────────────────────
def plan_sheets(pages, per, booklet):
    if booklet:
        pp = pages + [None] * ((-len(pages)) % 4)
        n, sheets = len(pp), []
        for i in range(n // 4):
            sheets.append([pp[n - 1 - 2 * i], pp[2 * i]])
            sheets.append([pp[2 * i + 1], pp[n - 2 - 2 * i]])
        return sheets, 2
    return [pages[i:i + per] for i in range(0, len(pages), per)], per


def sheet_orientation(o, doc, cells, per):
    if o["orient"] != "Auto":
        return o["orient"]
    if per in (2, 6):
        return "Landscape"
    if per == 1:
        pn = next((c for c in cells if c is not None), 0)
        r = doc[pn].rect
        return "Landscape" if r.width > r.height else "Portrait"
    return "Portrait"


def draw_sheet(p, W, H, res, cells, per, o, doc):
    cols, rows = GRID[per]
    gap = 0 if per == 1 else 0.03 * min(W, H)
    cw = (W - 2 * gap - gap * (cols - 1)) / cols
    ch = (H - 2 * gap - gap * (rows - 1)) / rows
    for idx, pn in enumerate(cells):
        if pn is None:
            continue
        c, r = idx % cols, idx // cols
        cell = QRectF(gap + c * (cw + gap), gap + r * (ch + gap), cw, ch)
        page = doc[pn]
        pw, ph = page.rect.width, page.rect.height
        fit = min(cw / pw, ch / ph)
        mode, center = o["sizing"], True
        if per > 1 or mode == "Fit":
            f = fit
        elif mode == "Actual size":
            f, center = res / 72, False
        elif mode == "Shrink oversized":
            f, center = min(res / 72, fit), False
        else:
            f, center = res / 72 * o["pct"] / 100, False
        tw, th = pw * f, ph * f
        tgt = QRectF(cell.x() + ((cw - tw) / 2 if center else 0),
                     cell.y() + ((ch - th) / 2 if center else 0), tw, th)
        rz = f * min(1.0, o["dpi"] / res)
        pix = page.get_pixmap(matrix=fitz.Matrix(rz, rz), annots=o["annots"],
                              colorspace=fitz.csGRAY if o["gray"] else fitz.csRGB, alpha=False)
        p.save()
        p.setClipRect(cell)
        p.drawImage(tgt, qimg(pix))
        if o["border"]:
            p.setPen(QPen(Qt.GlobalColor.black, max(1, res / 150)))
            p.drawRect(tgt)
        p.restore()


def run_print(doc, o, printer, progress=None):
    sheets, per = plan_sheets(o["pages"], o["per"], o["booklet"])
    if not sheets:
        return
    printer.setCopyCount(o["copies"])
    printer.setCollateCopies(o["collate"])
    printer.setColorMode(QPrinter.ColorMode.GrayScale if o["gray"] else QPrinter.ColorMode.Color)
    printer.setDuplex({"Off": QPrinter.DuplexMode.DuplexNone, "Long edge": QPrinter.DuplexMode.DuplexLongSide,
                       "Short edge": QPrinter.DuplexMode.DuplexShortSide}[o["duplex"]])
    if o["paper"] != "Printer default":
        printer.setPageSize(QPageSize(getattr(QPageSize.PageSizeId, o["paper"])))

    def orient(s):
        return (QPageLayout.Orientation.Landscape if sheet_orientation(o, doc, s, per) == "Landscape"
                else QPageLayout.Orientation.Portrait)
    printer.setPageOrientation(orient(sheets[0]))
    painter = QPainter(printer)
    res = printer.resolution()
    for i, s in enumerate(sheets):
        if progress and progress(i, len(sheets)):
            break
        if i:
            printer.setPageOrientation(orient(s))
            printer.newPage()
        r = printer.pageRect(QPrinter.Unit.DevicePixel)
        draw_sheet(painter, r.width(), r.height(), res, s, per, o, doc)
    painter.end()


class PrintDialog(QDialog):
    def __init__(self, tab, parent=None):
        super().__init__(parent)
        self.tab, self.doc = tab, tab.doc
        self.setWindowTitle("Print")
        self.resize(900, 640)
        n = len(self.doc)
        lay = QHBoxLayout(self)
        left = QVBoxLayout()
        lay.addLayout(left, 0)

        g = QGroupBox("Printer")
        f = QFormLayout(g)
        self.printer = QComboBox()
        self.printer.addItems([p.printerName() for p in QPrinterInfo.availablePrinters()])
        self.to_pdf = QCheckBox("Print to PDF file instead")
        if not self.printer.count():
            self.to_pdf.setChecked(True)
        self.copies = QSpinBox(); self.copies.setRange(1, 999)
        self.collate = QCheckBox("Collate"); self.collate.setChecked(True)
        self.gray = QCheckBox("Grayscale (black & white)")
        self.duplex = mcombo(["Off", "Long edge", "Short edge"])
        self.paper = mcombo(["Printer default", "A4", "A3", "A5", "Letter", "Legal"])
        self.orient = mcombo(["Auto", "Portrait", "Landscape"])
        for a, b in [("Printer", self.printer), ("", self.to_pdf), ("Copies", self.copies), ("", self.collate),
                     ("Duplex", self.duplex), ("Paper", self.paper), ("Orientation", self.orient), ("", self.gray)]:
            f.addRow(a, b)
        left.addWidget(g)

        g = QGroupBox("Pages to print")
        f = QFormLayout(g)
        self.range = mcombo(["All", "Current page", "Odd pages", "Even pages", "Custom"])
        self.custom = QLineEdit(); self.custom.setPlaceholderText("e.g. 1-5, 8, 11-13")
        self.reverse = QCheckBox("Reverse order")
        f.addRow("Range", self.range); f.addRow("Pages", self.custom); f.addRow("", self.reverse)
        left.addWidget(g)

        g = QGroupBox("Page handling")
        f = QFormLayout(g)
        self.per = QComboBox(); self.per.addItems(["1", "2", "4", "6", "9", "16"])
        self.booklet = QCheckBox("Booklet (print duplex, flip on short edge)")
        self.sizing = mcombo(["Fit", "Actual size", "Shrink oversized", "Custom scale"])
        self.pct = QSpinBox(); self.pct.setRange(10, 400); self.pct.setValue(100); self.pct.setSuffix(" %")
        self.border = QCheckBox("Page borders")
        self.annots = QCheckBox("Print comments && form fields"); self.annots.setChecked(True)
        self.dpi = QComboBox(); self.dpi.addItems(["150", "300", "600", "1200"]); self.dpi.setCurrentText("300")
        for a, b in [("Pages per sheet", self.per), ("", self.booklet), ("Sizing", self.sizing), ("Scale", self.pct),
                     ("", self.border), ("", self.annots), ("Quality (DPI)", self.dpi)]:
            f.addRow(a, b)
        left.addWidget(g)
        left.addStretch()
        bb = QHBoxLayout()
        ok = QPushButton("Print"); ok.setDefault(True); ok.clicked.connect(self.go)
        cancel = QPushButton("Cancel"); cancel.clicked.connect(self.reject)
        bb.addStretch(); bb.addWidget(ok); bb.addWidget(cancel)
        left.addLayout(bb)

        right = QVBoxLayout()
        lay.addLayout(right, 1)
        self.preview = QLabel(alignment=Qt.AlignmentFlag.AlignCenter)
        self.preview.setStyleSheet("background:#777;")
        self.preview.setMinimumSize(400, 500)
        self.sheet = QSpinBox(); self.sheet.setMinimum(1)
        self.info = QLabel()
        right.addWidget(self.preview, 1)
        h = QHBoxLayout(); h.addWidget(QLabel("Preview sheet")); h.addWidget(self.sheet); h.addWidget(self.info); h.addStretch()
        right.addLayout(h)
        self.timer = QTimer(self, singleShot=True, interval=250, timeout=self.update_preview)
        for w in (self.range, self.per, self.sizing, self.orient, self.paper, self.dpi):
            w.currentIndexChanged.connect(self.timer.start)
        for w in (self.booklet, self.border, self.annots, self.gray, self.reverse):
            w.toggled.connect(self.timer.start)
        self.pct.valueChanged.connect(self.timer.start)
        self.custom.textChanged.connect(self.timer.start)
        self.sheet.valueChanged.connect(self.timer.start)
        self.booklet.toggled.connect(self.on_booklet)
        self.dpi.setCurrentText(str(cget("print_dpi"))); cset(self.paper, cget("print_paper"))
        self.gray.setChecked(cget("print_gray")); self.annots.setChecked(cget("print_annots"))
        cset(self.sizing, cget("print_sizing")); cset(self.duplex, cget("print_duplex")); self.per.setCurrentText(cget("print_per"))
        if cget("print_remember") and CFG.value("last_printer", "") in [self.printer.itemText(i) for i in range(self.printer.count())]:
            self.printer.setCurrentText(CFG.value("last_printer"))
        self.update_preview()

    def on_booklet(self, on):
        if on:
            cset(self.duplex, "Short edge")
        self.per.setEnabled(not on)

    def options(self):
        n, cur = len(self.doc), self.tab.view.current_page()
        r = cdata(self.range)
        pages = {"All": list(range(n)), "Current page": [cur], "Odd pages": list(range(0, n, 2)),
                 "Even pages": list(range(1, n, 2)),
                 "Custom": parse_range(self.custom.text(), n)}[r]
        if self.reverse.isChecked():
            pages = pages[::-1]
        return dict(pages=pages, per=int(self.per.currentText()), booklet=self.booklet.isChecked(),
                    sizing=cdata(self.sizing), pct=self.pct.value(), border=self.border.isChecked(),
                    annots=self.annots.isChecked(), gray=self.gray.isChecked(), dpi=int(self.dpi.currentText()),
                    copies=self.copies.value(), collate=self.collate.isChecked(), duplex=cdata(self.duplex),
                    paper=cdata(self.paper), orient=cdata(self.orient))

    def update_preview(self):
        o = self.options()
        sheets, per = plan_sheets(o["pages"], o["per"], o["booklet"])
        self.sheet.setMaximum(max(1, len(sheets)))
        self.info.setText(tr(f"{len(o['pages'])} page(s) → {len(sheets)} sheet(s)"))
        if not sheets:
            self.preview.clear()
            return
        s = sheets[min(self.sheet.value(), len(sheets)) - 1]
        pid = getattr(QPageSize.PageSizeId, o["paper"] if o["paper"] != "Printer default" else "A4")
        mm = QPageSize(pid).size(QPageSize.Unit.Millimeter)
        w, h = mm.width(), mm.height()
        if sheet_orientation(o, self.doc, s, per) == "Landscape":
            w, h = max(w, h), min(w, h)
        else:
            w, h = min(w, h), max(w, h)
        k = 3.0
        img = QImage(int(w * k), int(h * k), QImage.Format.Format_RGB32)
        img.fill(Qt.GlobalColor.white)
        p = QPainter(img)
        draw_sheet(p, img.width(), img.height(), k * 25.4, s, per, dict(o, dpi=150), self.doc)
        p.end()
        self.preview.setPixmap(QPixmap.fromImage(img).scaled(self.preview.size(), Qt.AspectRatioMode.KeepAspectRatio,
                                                             Qt.TransformationMode.SmoothTransformation))

    def go(self):
        o = self.options()
        if not o["pages"]:
            QMessageBox.warning(self, APP, "No pages selected.")
            return
        if self.to_pdf.isChecked():
            path, _ = QFileDialog.getSaveFileName(self, "Print to PDF", "", "PDF (*.pdf)")
            if not path:
                return
            pr = QPrinter(QPrinter.PrinterMode.HighResolution)
            pr.setOutputFormat(QPrinter.OutputFormat.PdfFormat)
            pr.setOutputFileName(path)
        else:
            if cget("print_remember"):
                CFG.setValue("last_printer", self.printer.currentText())
            info = QPrinterInfo.printerInfo(self.printer.currentText())
            pr = QPrinter(info, QPrinter.PrinterMode.HighResolution)
        dlg = QProgressDialog("Printing…", "Cancel", 0, 100, self)
        dlg.setWindowModality(Qt.WindowModality.WindowModal)

        def prog(i, n):
            dlg.setMaximum(n); dlg.setValue(i)
            QApplication.processEvents()
            return dlg.wasCanceled()
        run_print(self.doc, o, pr, prog)
        dlg.close()
        self.accept()


# ───────────────────────── PDF view ─────────────────────────
class FloatingBar(QFrame):
    """Small toolbar that floats next to selected text (copy / highlight / underline / strike / note / search)."""
    ITEMS = [("copy", "Copy", "sel_copy"), ("highlight", "Highlight", "hl"), ("underline", "Underline", "ul"),
             ("strike", "Strikeout", "st"), ("note", "Add note", "sel_note"), ("search", "Search", "sel_search")]

    def __init__(self, win, view):
        super().__init__(view.viewport())
        self.setObjectName("fbar")
        lay = QHBoxLayout(self); lay.setContentsMargins(6, 5, 6, 5); lay.setSpacing(2)
        self.btns = []
        for key, tip, fn in self.ITEMS:
            b = QToolButton(); b.setAutoRaise(True)
            if fn == "hl": b.clicked.connect(lambda _=False: win.sel_markup("highlight"))
            elif fn == "ul": b.clicked.connect(lambda _=False: win.sel_markup("underline"))
            elif fn == "st": b.clicked.connect(lambda _=False: win.sel_markup("strike"))
            else: b.clicked.connect(lambda _=False, f=fn: getattr(win, f)())
            lay.addWidget(b); self.btns.append((b, key, tip))
        sh = QGraphicsDropShadowEffect(self); sh.setBlurRadius(22); sh.setOffset(0, 3); sh.setColor(QColor(0, 0, 0, 95))
        self.setGraphicsEffect(sh)
        self.hide()

    def update_look(self):
        col = QApplication.palette().color(QPalette.ColorRole.WindowText)
        for b, key, tip in self.btns:
            b.setIcon(make_icon(key, col, 48)); b.setIconSize(QSize(20, 20)); b.setToolTip(tr(tip))
        self.adjustSize()


class PdfView(QGraphicsView):
    pageChanged = Signal(int)
    area = Signal(int, object, list)
    dbl = Signal(int, object)
    delkey = Signal()

    def __init__(self, tab):
        super().__init__()
        self.tab, self.zoom, self.tool, self.night = tab, 1.0, "hand", False
        self.setScene(QGraphicsScene(self))
        self.setBackgroundBrush(view_bg_color())
        self.setRenderHint(QPainter.RenderHint.SmoothPixmapTransform)
        self.setDragMode(QGraphicsView.DragMode.ScrollHandDrag)
        self.setLayoutDirection(Qt.LayoutDirection.LeftToRight)
        self.selitem = None; self.tsel_items = []; self.bar = None; self._zooming = False; self._sizes = []; self.shadows = []; self.rend = []
        self._cache, self._cache_bytes, self.large = OrderedDict(), 0, False
        self._tops, self._maxh, self._live = [], 0.0, set()
        self._anims = set()
        self._fast, self._lv, self._lt = False, 0, 0.0
        self.settle = QTimer(self, singleShot=True, interval=180, timeout=self._settled)
        self.ztimer = QTimer(self, singleShot=True, interval=160, timeout=self._zoom_done)
        self.pg, self.hits, self.hidx, self.hl, self._drag, self._cur = [], [], -1, [], None, 0
        self.verticalScrollBar().valueChanged.connect(self._on_scroll)
        self.verticalScrollBar().valueChanged.connect(lambda *_: self.tsel_items and self.place_bar())
        self.timer = QTimer(self, singleShot=True, interval=30, timeout=self.refresh)

    @property
    def S(self):
        return self.zoom * 96 / 72

    def set_tool(self, t):
        self.tool = t
        self.setDragMode(QGraphicsView.DragMode.ScrollHandDrag if t == "hand" else QGraphicsView.DragMode.NoDrag)
        self.viewport().setCursor(Qt.CursorShape.OpenHandCursor if t == "hand" else
                                  Qt.CursorShape.ArrowCursor if t == "pointer" else Qt.CursorShape.CrossCursor)
        self.show_sel(None, None)

    def _calc_sizes(self):
        self._sizes = [(p.rect.width, p.rect.height) for p in self.tab.doc]

    def _positions(self):
        S, gap = self.S, cget("gap")
        cols = 2 if cget("layout") == "Two pages" else 1
        sizes = [(w * S, h * S) for w, h in self._sizes]
        rows = [list(range(i, min(i + cols, len(sizes)))) for i in range(0, len(sizes), cols)]
        rw = [sum(sizes[i][0] for i in r) + gap * (len(r) - 1) for r in rows]
        maxw, y, pos = max(rw or [100]), 10.0, {}
        for r, w_ in zip(rows, rw):
            x = 10 + (maxw - w_) / 2
            for i in r:
                pos[i] = (x, y); x += sizes[i][0] + gap
            y += max(sizes[i][1] for i in r) + gap
        return pos, maxw, y

    # ---- performance helpers: adaptive quality while scrolling fast, page cache
    def _fade(self, px):
        d = anim_ms()
        if not d or self._fast:
            px.setOpacity(1.0); return
        px.setOpacity(0.0)
        a = QVariantAnimation(self); a.setDuration(d); a.setStartValue(0.0); a.setEndValue(1.0)
        def step(v, p=px, an=a):
            try:
                p.setOpacity(float(v))
            except RuntimeError:
                an.stop()
        a.valueChanged.connect(step)
        a.finished.connect(lambda an=a: self._anims.discard(an))
        self._anims.add(a); a.start()

    def _calc_tops(self):
        self._tops = [it.pos().y() for it, _, _ in self.pg]
        self._maxh = max((sz[1] for sz in self._sizes), default=0) * self.S + 4

    def _on_scroll(self, v):
        now = time.monotonic(); dt = now - self._lt; dv = abs(v - self._lv)
        self._lv, self._lt = v, now
        if cget("perf_adaptive") and 0 < dt < 0.1 and dv > self.viewport().height() * 0.5:
            self._fast = True
        self.timer.start()
        if self._fast:
            self.settle.start()

    def _settled(self):
        if self._fast:
            self._fast = False; self.refresh()

    def _cache_get(self, k):
        v = self._cache.get(k)
        if v is not None:
            self._cache.move_to_end(k)
        return v

    def _cache_put(self, k, pm, reg, s):
        old = self._cache.pop(k, None)
        if old is not None:
            self._cache_bytes -= old[0].width() * old[0].height() * 4
        self._cache[k] = (pm, reg, s); self._cache_bytes += pm.width() * pm.height() * 4
        cap = max(16, cget("cache_mb")) * 1048576
        while self._cache_bytes > cap and len(self._cache) > 1:
            _, (p0, _, _) = self._cache.popitem(last=False); self._cache_bytes -= p0.width() * p0.height() * 4

    def invalidate(self, pages):
        """Re-render only the given pages (used after annotation edits that do not change page size)."""
        ps = set(pages)
        for k in [k for k in self._cache if k[0] in ps]:
            pm = self._cache.pop(k)[0]; self._cache_bytes -= pm.width() * pm.height() * 4
        for i in ps:
            if i < len(self.pg):
                self.pg[i][1].setPixmap(QPixmap()); self.rend[i] = None; self._live.discard(i)
        self.refresh()

    def relayout(self):
        """Full rebuild (document changed / layout settings changed). Keeps the scroll position."""
        old = self.verticalScrollBar().value() if self.pg else 0
        self._cache.clear(); self._cache_bytes = 0
        for a_ in list(self._anims):
            a_.stop()
        self._anims.clear()
        lim = cget("large_file_pages"); self.large = bool(lim) and len(self.tab.doc) > lim
        sc = self.scene(); sc.clear()
        self.pg, self.hl, self.selitem, self.shadows, self.rend = [], [], None, [], []
        self.tsel_items = []
        if self.bar is not None:
            self.bar.hide()
        self.tab.main.tsel = None
        self._calc_sizes()
        S = self.S; pos, maxw, y = self._positions()
        pen = QPen(QColor(0, 0, 0, 70), 1) if cget("page_border") else QPen(Qt.PenStyle.NoPen)
        for i, (pw, ph) in enumerate(self._sizes):
            w, h = pw * S, ph * S
            it = QGraphicsRectItem(0, 0, w, h)
            it.setBrush(QBrush(Qt.GlobalColor.white)); it.setPen(pen)
            it.setPos(*pos[i]); sc.addItem(it)
            sh = None
            if cget("page_shadow") and not self.large:
                sh = QGraphicsRectItem(4, 5, w, h, it); sh.setBrush(QColor(0, 0, 0, 80)); sh.setPen(QPen(Qt.PenStyle.NoPen))
                sh.setFlag(QGraphicsItem.GraphicsItemFlag.ItemStacksBehindParent)
            px = QGraphicsPixmapItem(it); px.setTransformationMode(Qt.TransformationMode.SmoothTransformation)
            self.pg.append([it, px, None]); self.shadows.append(sh); self.rend.append(None)
        sc.setSceneRect(0, 0, maxw + 20, y)
        self._live = set(); self._calc_tops()
        self.set_hits(self.hits, self.hidx, scroll=False)
        self.verticalScrollBar().setValue(old)
        self.refresh()

    def set_zoom(self, z):
        """Instant zoom: re-scale what is already drawn, then re-render sharply once the user stops."""
        z = max(0.1, min(8.0, z))
        if not self.pg:
            self.zoom = z; return
        if abs(z - self.zoom) < 1e-6:
            return
        sc = self.scene().sceneRect()
        c = self.mapToScene(self.viewport().rect().center())
        fx, fy = c.x() / max(sc.width(), 1), c.y() / max(sc.height(), 1)
        self.zoom = z; S = self.S
        pos, maxw, y = self._positions()
        for i, (it, px, _) in enumerate(self.pg):
            pw, ph = self._sizes[i]; w, h = pw * S, ph * S
            it.setRect(0, 0, w, h); it.setPos(*pos[i])
            if self.shadows[i] is not None:
                self.shadows[i].setRect(4, 5, w, h)
            r = self.rend[i]
            if r:
                px.setScale(S / r["s"]); px.setPos(r["reg"].x0 * S, r["reg"].y0 * S)
        self.scene().setSceneRect(0, 0, maxw + 20, y); self._calc_tops()
        self.set_hits(self.hits, self.hidx, scroll=False); self.show_sel(None, None); self.clear_textsel()
        n = self.scene().sceneRect()
        self.centerOn(fx * n.width(), fy * n.height())
        self._zooming = True; self.ztimer.start(160); self.timer.start()

    def _zoom_done(self):
        self._zooming = False
        self.refresh()

    def render_page(self, i, vis, key, q):
        page = self.tab.doc[i]; r = page.rect; s = self.S * q; first = self.rend[i] is None
        if r.width * r.height * s * s <= 5e6:
            clip = None
            hit = self._cache_get((i, key))
            if hit is not None:
                px = self.pg[i][1]; px.setPixmap(hit[0])
                px.setScale(self.S / hit[2]); px.setPos(hit[1].x0 * self.S, hit[1].y0 * self.S)
                self.rend[i] = {"key": key, "reg": hit[1], "s": hit[2]}; self._live.add(i)
                return
        else:   # very large on screen: render only the visible part (+ margin)
            mx, my = max(vis.width * 0.5, 20), max(vis.height * 0.5, 20)
            clip = fitz.Rect(vis.x0 - mx, vis.y0 - my, vis.x1 + mx, vis.y1 + my) & r
        pix = page.get_pixmap(matrix=fitz.Matrix(s, s), clip=clip, alpha=False)
        im = qimg(pix)
        if cget("sepia_mode"):
            im = im.convertToFormat(QImage.Format.Format_RGB32)
            p_sep = QPainter(im)
            p_sep.fillRect(im.rect(), QColor(244, 232, 200, 72))
            p_sep.end()
        elif self.night:
            im.invertPixels()
        px = self.pg[i][1]
        pm = QPixmap.fromImage(im); px.setPixmap(pm)
        if first:
            self._fade(px)
        reg = fitz.Rect(pix.x / s, pix.y / s, (pix.x + pix.width) / s, (pix.y + pix.height) / s)
        px.setScale(self.S / s); px.setPos(reg.x0 * self.S, reg.y0 * self.S)
        if clip is None:
            self._cache_put((i, key), pm, reg, s)
        self.rend[i] = {"key": key, "reg": reg, "s": s}; self._live.add(i)

    def refresh(self):
        if not self.pg:
            return
        vr = self.mapToScene(self.viewport().rect()).boundingRect()
        m = vr.height(); far = vr.adjusted(0, -3 * m, 0, 3 * m)
        q = {"Standard": 1.0, "High": 1.5, "Ultra": 2.0}.get(cget("render_quality"), 1.0)
        if self._fast and cget("perf_adaptive"):
            q *= 0.5
        S = self.S; key = (round(S, 4), self.night, q)
        lo = max(0, bisect.bisect_left(self._tops, vr.top() - self._maxh)); hi = bisect.bisect_right(self._tops, vr.bottom())
        for i in range(lo, min(hi, len(self.pg))):
            it, px, _ = self.pg[i]
            box = it.sceneBoundingRect(); rd = self.rend[i]
            inter = box.intersected(vr)
            if inter.width() > 0 and inter.height() > 0:
                vis = fitz.Rect((inter.left() - box.left()) / S, (inter.top() - box.top()) / S,
                                (inter.right() - box.left()) / S, (inter.bottom() - box.top()) / S)
                stale = rd is not None and rd["key"] != key and not self._fast
                covered = (rd is not None and not stale and
                           rd["reg"].contains(fitz.Rect(vis.x0 + 0.5, vis.y0 + 0.5, vis.x1 - 0.5, vis.y1 - 0.5)))
                if rd is None or (stale and not self._zooming) or (not stale and not covered):
                    self.render_page(i, vis, key, q)
        for i in list(self._live):
            if not self.pg[i][0].sceneBoundingRect().intersects(far):
                self.pg[i][1].setPixmap(QPixmap()); self.rend[i] = None; self._live.discard(i)
        self._cur = self.current_page()
        self.pageChanged.emit(self._cur)

    def current_page(self):
        if not self.pg:
            return 0
        cy = self.mapToScene(self.viewport().rect().center()).y()
        if len(self._tops) == len(self.pg):
            return max(0, bisect.bisect_right(self._tops, cy) - 1)
        best = 0
        for i, (it, _, _) in enumerate(self.pg):
            if it.pos().y() <= cy:
                best = i
        return best

    def goto(self, n):
        if n is not None and 0 <= n < len(self.pg):
            self._cur = n
            self.verticalScrollBar().setValue(int(self.pg[n][0].pos().y() * 1 - 6))
            self.timer.start()

    def fit(self, mode):
        d = self.tab.doc
        if not len(d):
            return
        r = d[self._cur].rect
        avail_w, avail_h = self.viewport().width() - 40, self.viewport().height() - 24
        z = avail_w / (r.width * 96 / 72) if mode == "width" else min(avail_w / (r.width * 96 / 72),
                                                                       avail_h / (r.height * 96 / 72))
        self.set_zoom(z)

    def wheelEvent(self, e):
        if e.modifiers() & Qt.KeyboardModifier.ControlModifier:
            k = 1 + cget("zoom_step") / 200
            self.set_zoom(self.zoom * (k if e.angleDelta().y() > 0 else 1 / k))
            self.tab.main.zoom_changed(self.zoom)
        elif cget("smooth_scroll") and not self.large:
            sb = self.verticalScrollBar(); a = getattr(self, "_wanim", None)
            if a is None:
                a = self._wanim = QPropertyAnimation(sb, b"value", self); a.setDuration(150)
                a.setEasingCurve(QEasingCurve.Type.OutCubic)
            base = int(a.endValue()) if a.state() == QPropertyAnimation.State.Running else sb.value()
            a.stop(); a.setStartValue(sb.value())
            a.setEndValue(max(sb.minimum(), min(sb.maximum(), base - e.angleDelta().y()))); a.start()
        else:
            super().wheelEvent(e)

    def resizeEvent(self, e):
        super().resizeEvent(e)
        self.timer.start()

    # search highlights
    def set_hits(self, hits, idx=-1, scroll=True):
        self.hits, self.hidx = hits, idx
        for h in self.hl:
            if h.scene():
                h.scene().removeItem(h)
        self.hl = []
        S = self.S
        for k, (pn, r) in enumerate(hits):
            if pn >= len(self.pg):
                continue
            ri = QGraphicsRectItem(r.x0 * S, r.y0 * S, r.width * S, r.height * S, self.pg[pn][0])
            sc_ = QColor(cget("search_color")); sc_.setAlpha(120)
            ri.setBrush(QColor(255, 140, 0, 160) if k == idx else sc_)
            ri.setPen(QPen(Qt.PenStyle.NoPen))
            self.hl.append(ri)
        if scroll and 0 <= idx < len(hits):
            pn, r = hits[idx]
            self.verticalScrollBar().setValue(int(self.pg[pn][0].pos().y() + r.y0 * S - self.viewport().height() / 3))

    # drawing tools
    def page_at(self, sp):
        for i, (it, _, _) in enumerate(self.pg):
            if it.sceneBoundingRect().contains(sp):
                return i
        return None

    def to_pt(self, pn, sp):
        it = self.pg[pn][0]
        return fitz.Point((sp.x() - it.pos().x()) / self.S, (sp.y() - it.pos().y()) / self.S)

    def clear_textsel(self):
        for it in self.tsel_items:
            if it.scene():
                self.scene().removeItem(it)
        self.tsel_items = []
        if self.bar is not None:
            self.bar.hide()
        self.tab.main.tsel = None

    def show_textsel(self, pn, rects):
        self.clear_textsel()
        S = self.S; page_item = self.pg[pn][0]
        c = QColor(cget("accent")); c.setAlpha(85)
        for r in rects:
            it = QGraphicsRectItem(r.x0 * S, r.y0 * S, r.width * S, r.height * S, page_item)
            it.setBrush(c); it.setPen(QPen(Qt.PenStyle.NoPen)); self.tsel_items.append(it)
        if cget("sel_toolbar"):
            self.place_bar()

    def place_bar(self):
        if not self.tsel_items:
            return
        if self.bar is None:
            self.bar = FloatingBar(self.tab.main, self)
        self.bar.update_look()
        u = QRectF()
        for it in self.tsel_items:
            u = u.united(it.sceneBoundingRect())
        a, b = self.mapFromScene(u.topLeft()), self.mapFromScene(u.bottomRight())
        w, h = self.bar.width(), self.bar.height(); vp = self.viewport().rect()
        x = (a.x() + b.x()) / 2 - w / 2; y = b.y() + 10
        if y + h > vp.bottom() - 6:
            y = a.y() - h - 10
        self.bar.move(int(max(6, min(x, vp.width() - w - 6))), int(max(6, min(y, vp.height() - h - 6))))
        if not self.bar.isVisible():
            eff = QGraphicsOpacityEffect(self.bar); self.bar.setGraphicsEffect(eff)
            anim = QPropertyAnimation(eff, b"opacity", self.bar); anim.setDuration(140)
            anim.setStartValue(0.0); anim.setEndValue(1.0); self.bar.show(); anim.start()
        self.bar.raise_()

    def mousePressEvent(self, e):
        if self.tool != "hand" and e.button() == Qt.MouseButton.LeftButton:
            self.clear_textsel()
        if self.tool == "hand" or e.button() != Qt.MouseButton.LeftButton:
            return super().mousePressEvent(e)
        sp = self.mapToScene(e.position().toPoint())
        pn = self.page_at(sp)
        if pn is not None:
            self._drag = dict(pn=pn, a=sp, pts=[self.to_pt(pn, sp)], item=None)

    def show_sel(self, pn, r):
        if self.selitem is not None and self.selitem.scene():
            self.scene().removeItem(self.selitem)
        self.selitem = None
        if pn is None or pn >= len(self.pg):
            return
        S = self.S
        it = QGraphicsRectItem(r.x0 * S - 2, r.y0 * S - 2, r.width * S + 4, r.height * S + 4, self.pg[pn][0])
        it.setPen(QPen(QColor(cget("accent")), 1.6, Qt.PenStyle.DashLine)); it.setBrush(Qt.BrushStyle.NoBrush)
        self.selitem = it

    def mouseDoubleClickEvent(self, e):
        sp = self.mapToScene(e.position().toPoint()); pn = self.page_at(sp)
        if self.tool == "pointer" and pn is not None:
            self.dbl.emit(pn, self.to_pt(pn, sp))
        else:
            super().mouseDoubleClickEvent(e)

    def keyPressEvent(self, e):
        if e.key() in (Qt.Key.Key_Delete, Qt.Key.Key_Backspace):
            self.delkey.emit()
        else:
            super().keyPressEvent(e)

    def mouseMoveEvent(self, e):
        d = self._drag
        if not d:
            return super().mouseMoveEvent(e)
        sp = self.mapToScene(e.position().toPoint())
        d["pts"].append(self.to_pt(d["pn"], sp))
        if self.tool == "pointer":
            return
        if d["item"]:
            self.scene().removeItem(d["item"])
        mw = self.tab.main
        pen = QPen(mw.color, max(1.5, mw.width.value() * self.S), Qt.PenStyle.SolidLine, Qt.PenCapStyle.RoundCap, Qt.PenJoinStyle.RoundJoin)
        if self.tool == "ink":
            path = QPainterPath(d["a"])
            for p in d["pts"][1:]:
                it = self.pg[d["pn"]][0].pos()
                path.lineTo(p.x * self.S + it.x(), p.y * self.S + it.y())
            d["item"] = self.scene().addPath(path, pen)
        elif self.tool in ("line", "arrow"):
            d["item"] = self.scene().addLine(d["a"].x(), d["a"].y(), sp.x(), sp.y(), pen)
        elif self.tool == "ellipse":
            d["item"] = self.scene().addEllipse(QRectF(d["a"], sp).normalized(), pen)
        else:
            d["item"] = self.scene().addRect(QRectF(d["a"], sp).normalized(), QPen(mw.color, max(1.5, mw.width.value() * self.S), Qt.PenStyle.DashLine))

    def mouseReleaseEvent(self, e):
        d = self._drag
        if not d:
            return super().mouseReleaseEvent(e)
        self._drag = None
        if d["item"]:
            self.scene().removeItem(d["item"])
        p0, p1 = d["pts"][0], d["pts"][-1]
        self.area.emit(d["pn"], fitz.Rect(min(p0.x, p1.x), min(p0.y, p1.y), max(p0.x, p1.x), max(p0.y, p1.y)),
                       d["pts"])


# ───────────────────────── document tab ─────────────────────────
PAGES_MIME = "application/x-profolio-pages"
PDF_MIME = "application/x-profolio-pdf"      # the dragged pages as a small PDF, so other ProFolio windows can receive them


class _PagesMime(QMimeData):
    """Drag data: page numbers (same window) + the pages themselves as PDF bytes (built only when someone asks for them)."""
    def __init__(self, tab, pages):
        super().__init__(); self._tab, self._pages = tab, pages
        self.setData(PAGES_MIME, json.dumps({"uid": tab.uid, "pages": pages}).encode("utf-8"))
        self.setText(f"{len(pages)} page(s)")

    def formats(self):
        return list(super().formats()) + [PDF_MIME]

    def hasFormat(self, f):
        return f == PDF_MIME or super().hasFormat(f)

    def retrieveData(self, f, t):
        if f == PDF_MIME:
            tmp = fitz.open()
            for p in self._pages:
                tmp.insert_pdf(self._tab.doc, from_page=p, to_page=p)
            return QByteArray(tmp.tobytes())
        return super().retrieveData(f, t)


def _drag_pixmap(items, count):
    icons = [it.icon().pixmap(it.listWidget().iconSize()) for it in items[:3]]
    if not icons:
        return QPixmap()
    w, h = icons[0].width(), icons[0].height(); off = 7 * (len(icons) - 1)
    pm = QPixmap(w + off + 14, h + off + 14); pm.fill(Qt.GlobalColor.transparent)
    p = QPainter(pm); p.setRenderHint(QPainter.RenderHint.Antialiasing); p.setOpacity(0.92)
    for k, ic in enumerate(reversed(icons)):
        x, y = off - 7 * (len(icons) - 1 - k) + 4, 14 - 4 + 7 * (len(icons) - 1 - k) - off + off
        x = 4 + 7 * k; y = 10 + 7 * k
        p.setPen(QPen(QColor(0, 0, 0, 90), 1)); p.setBrush(QColor("white")); p.drawRect(QRectF(x, y, w, h)); p.drawPixmap(x, y, ic)
    p.setOpacity(1)
    if count > 1:
        p.setPen(Qt.PenStyle.NoPen); p.setBrush(QColor(cget("accent"))); p.drawEllipse(QRectF(pm.width() - 26, 0, 24, 24))
        p.setPen(QColor("white")); f = p.font(); f.setBold(True); p.setFont(f)
        p.drawText(QRectF(pm.width() - 26, 0, 24, 24), Qt.AlignmentFlag.AlignCenter, str(count))
    p.end()
    return pm


class ThumbList(QListWidget):
    """Page thumbnails. Drag pages to reorder, to another document (tab / + button) or drop PDF files to insert them."""
    def __init__(self, tab):
        super().__init__()
        self.tab, self._drop_row = tab, None
        self.setDragEnabled(True); self.setAcceptDrops(True); self.setDropIndicatorShown(False)
        self.setDragDropMode(QAbstractItemView.DragDropMode.DragDrop)
        self.setSelectionMode(QAbstractItemView.SelectionMode.ExtendedSelection)
        self.setToolTip(tr("Drag pages into another document or another ProFolio window (a copy is made). Hold Shift to move."))

    def _real_items(self):
        return [self.item(i) for i in range(self.count()) if self.item(i).data(Qt.ItemDataRole.UserRole) is not None]

    def startDrag(self, actions):
        items = [i for i in self.selectedItems() if i.data(Qt.ItemDataRole.UserRole) is not None]
        if not items:
            return
        pages = sorted(i.data(Qt.ItemDataRole.UserRole) for i in items)
        md = _PagesMime(self.tab, pages); self._md = md          # keep a reference while dragging
        drag = QDrag(self); drag.setMimeData(md)
        pm = _drag_pixmap(items, len(pages)); drag.setPixmap(pm); drag.setHotSpot(QPoint(pm.width() // 2, pm.height() // 2))
        res = drag.exec(Qt.DropAction.CopyAction | Qt.DropAction.MoveAction, Qt.DropAction.CopyAction)
        if res == Qt.DropAction.MoveAction:        # moved into ANOTHER window (Shift held): remove them here
            t = self.tab
            if len(pages) < len(t.doc) and all(0 <= p < len(t.doc) for p in pages):
                keep = [p for p in range(len(t.doc)) if p not in pages]
                t.edit(lambda: t.doc.select(keep))
        self._md = None

    @staticmethod
    def _pdf_urls(md):
        return [u.toLocalFile() for u in md.urls() if u.isLocalFile() and u.toLocalFile().lower().endswith(".pdf")] if md.hasUrls() else []

    def _ok(self, md):
        return md.hasFormat(PAGES_MIME) or bool(self._pdf_urls(md))

    def _row_at(self, pos):
        real = self._real_items()
        for r, it in enumerate(real):
            if pos.y() < self.visualItemRect(it).center().y():
                return r
        return len(real)

    def dragEnterEvent(self, e):
        e.acceptProposedAction() if self._ok(e.mimeData()) else e.ignore()

    def dragMoveEvent(self, e):
        if not self._ok(e.mimeData()):
            e.ignore(); return
        self._drop_row = self._row_at(e.position().toPoint()); self.viewport().update()
        mods = QApplication.keyboardModifiers()
        e.setDropAction(Qt.DropAction.MoveAction if mods & Qt.KeyboardModifier.ShiftModifier else Qt.DropAction.CopyAction)
        e.accept()

    def dragLeaveEvent(self, e):
        self._drop_row = None; self.viewport().update()

    def paintEvent(self, e):
        super().paintEvent(e)
        if self._drop_row is None:
            return
        real = self._real_items(); p = QPainter(self.viewport())
        if not real:
            y = 12
        elif self._drop_row < len(real):
            y = self.visualItemRect(real[self._drop_row]).top() - 2
        else:
            y = self.visualItemRect(real[-1]).bottom() + 2
        p.setPen(QPen(QColor(cget("accent")), 3, Qt.PenStyle.SolidLine, Qt.PenCapStyle.RoundCap))
        p.drawLine(8, int(y), self.viewport().width() - 8, int(y))

    def dropEvent(self, e):
        at = self._row_at(e.position().toPoint()); self._drop_row = None; self.viewport().update()
        mods = QApplication.keyboardModifiers(); win = self.tab.main; md = e.mimeData()
        if md.hasFormat(PAGES_MIME):
            shift = bool(mods & Qt.KeyboardModifier.ShiftModifier)
            foreign = win.drop_pages(md, self.tab, at, move=shift, dup=bool(mods & Qt.KeyboardModifier.ControlModifier))
            e.setDropAction(Qt.DropAction.MoveAction if (foreign and shift) else Qt.DropAction.CopyAction); e.accept(); return
        else:
            for path in self._pdf_urls(md):
                win.insert_file_pages(self.tab, path, at)
        e.setDropAction(Qt.DropAction.CopyAction); e.accept()

    def contextMenuEvent(self, e):
        t = self.tab
        if not len(t.doc):
            return
        it = self.itemAt(e.pos())
        if it is not None and not it.isSelected():
            self.clearSelection(); it.setSelected(True)
        win, pages = t.main, t.selected_pages(); m = QMenu(self)
        m.addAction("Copy to new document", lambda: win.new_doc_from_pages(t.uid, pages, False))
        a = m.addAction("Move to new document", lambda: win.new_doc_from_pages(t.uid, pages, True)); a.setEnabled(len(pages) < len(t.doc))
        sub = m.addMenu("Copy to")
        others = [win.tabs.widget(i) for i in range(win.tabs.count()) if win.tabs.widget(i) is not t]
        for o in others:
            sub.addAction(os.path.basename(o.path) if o.path else "Untitled.pdf",
                          lambda o=o: win.transfer_pages(t.uid, pages, o, len(o.doc), False))
        sub.setEnabled(bool(others)); m.addSeparator()
        m.addAction("Rotate right", lambda: win.rotate(90)); m.addAction("Rotate left", lambda: win.rotate(-90))
        m.addAction("Delete pages", win.delete_pages)
        m.exec(e.globalPos())


class DropTabBar(QTabBar):
    """Tab bar that accepts dragged pages: hover a tab to switch to it, drop on a tab to append pages there."""
    def __init__(self, main):
        super().__init__()
        self.main, self._hover = main, -1
        self.setAcceptDrops(True)
        self._timer = QTimer(self, singleShot=True, interval=550, timeout=self._switch)

    def _switch(self):
        if 0 <= self._hover < self.count():
            self.setCurrentIndex(self._hover)

    def dragEnterEvent(self, e):
        e.acceptProposedAction() if e.mimeData().hasFormat(PAGES_MIME) else e.ignore()

    def dragMoveEvent(self, e):
        if not e.mimeData().hasFormat(PAGES_MIME):
            e.ignore(); return
        i = self.tabAt(e.position().toPoint())
        if i != self._hover:
            self._hover = i; self._timer.stop()
            if i >= 0 and i != self.currentIndex():
                self._timer.start()
        e.acceptProposedAction()

    def dragLeaveEvent(self, e):
        self._timer.stop(); self._hover = -1

    def dropEvent(self, e):
        self._timer.stop(); i = self.tabAt(e.position().toPoint())
        if i >= 0 and e.mimeData().hasFormat(PAGES_MIME):
            dst = self.main.tabs.widget(i)
            self.main.drop_pages(e.mimeData(), dst, len(dst.doc), move=bool(QApplication.keyboardModifiers() & Qt.KeyboardModifier.ShiftModifier))
            e.acceptProposedAction()


class DocTabs(QTabWidget):
    def __init__(self, main):
        super().__init__()
        self.setTabBar(DropTabBar(main))


class NewDocButton(QToolButton):
    """'+' button: click = empty document, drop pages on it = new document made of those pages."""
    def __init__(self, main):
        super().__init__()
        self.main = main; self.setAcceptDrops(True); self.setAutoRaise(True)
        self.setToolTip(tr("New document (Ctrl+N)")); self.clicked.connect(lambda: main.new_blank())

    def dragEnterEvent(self, e):
        e.acceptProposedAction() if e.mimeData().hasFormat(PAGES_MIME) else e.ignore()

    def dropEvent(self, e):
        d = json.loads(bytes(e.mimeData().data(PAGES_MIME)).decode("utf-8"))
        if self.main.find_tab(d["uid"]) is not None:
            self.main.new_doc_from_pages(d["uid"], d["pages"], bool(QApplication.keyboardModifiers() & Qt.KeyboardModifier.ShiftModifier))
        else:
            self.main.drop_pages(e.mimeData(), self.main.new_blank(), 0)
        e.acceptProposedAction()


class DocTab(QWidget):
    def __init__(self, main, doc, path, password=""):
        super().__init__()
        self.main, self.doc, self.path, self.password = main, doc, path, password
        self.uid = uuid.uuid4().hex
        self.undo, self.redo, self.modified = [], [], False
        self.view = PdfView(self)
        self.thumbs = ThumbList(self)
        self.thumbs.setViewMode(QListWidget.ViewMode.ListMode)
        self.apply_thumb_size(rebuild=False); self.thumbs.setSpacing(4)
        self.thumbs.itemClicked.connect(lambda it: self.view.goto(it.data(Qt.ItemDataRole.UserRole)))
        self._tt = QTimer(self, singleShot=True, interval=60, timeout=lambda: cget("lazy_thumbs") and self._fill_visible_thumbs())
        self.thumbs.verticalScrollBar().valueChanged.connect(lambda *_: self._tt.start())
        self.toc = QTreeWidget(); self.toc.setHeaderHidden(True)
        self.toc.itemClicked.connect(lambda it, _: self.view.goto(it.data(0, Qt.ItemDataRole.UserRole)))
        side = QTabWidget(); side.addTab(self.thumbs, "Pages"); side.addTab(self.toc, "Bookmarks")
        sp = QSplitter(); sp.addWidget(side); sp.addWidget(self.view); sp.setSizes([190, 900])
        sp.setStretchFactor(1, 1)
        self.side = side
        lay = QVBoxLayout(self); lay.setContentsMargins(0, 0, 0, 0); lay.addWidget(sp)
        self.thumb_job = 0
        self.rebuild_side()
        self.view.relayout()

    # ---- editing core ----
    def edit(self, fn, pages=None):
        snap = self.snap(); lim = cget("undo_levels") if len(snap) < 20000000 else 3
        self.undo.append(snap); del self.undo[:-lim]; self.redo.clear()
        n0 = len(self.doc)
        fn()
        self.set_modified(True)
        if pages is not None and len(self.doc) == n0:
            self.view.invalidate(pages); self.refresh_thumbs(pages)
        else:
            self.view.relayout(); self.rebuild_side()

    def refresh_thumbs(self, pages):
        for p in pages:
            it = self.thumbs.item(p)
            if it is not None and it.data(Qt.ItemDataRole.UserRole) is not None and not it.icon().isNull():
                pg = self.doc[p]; z = cget("thumb") / pg.rect.width
                it.setIcon(QIcon(QPixmap.fromImage(qimg(pg.get_pixmap(matrix=fitz.Matrix(z, z), alpha=False)))))

    def snap(self):
        return self.doc.tobytes() if len(self.doc) else b""

    def select_rows(self, rows):
        self.thumbs.clearSelection()
        for r in rows:
            if 0 <= r < self.thumbs.count():
                self.thumbs.item(r).setSelected(True)
        if rows and 0 <= rows[0] < self.thumbs.count():
            self.thumbs.scrollToItem(self.thumbs.item(rows[0])); self.view.goto(rows[0])

    def load_bytes(self, data):
        if not data:
            self.doc = fitz.open(); return
        d = fitz.open(stream=data, filetype="pdf")
        if d.needs_pass:
            d.authenticate(self.password)
        self.doc = d

    def do_undo(self):
        if self.undo:
            self.redo.append(self.snap()); self.load_bytes(self.undo.pop())
            self.set_modified(True); self.view.relayout(); self.rebuild_side()

    def do_redo(self):
        if self.redo:
            self.undo.append(self.snap()); self.load_bytes(self.redo.pop())
            self.set_modified(True); self.view.relayout(); self.rebuild_side()

    def set_modified(self, m):
        self.modified = m
        i = self.main.tabs.indexOf(self)
        if i >= 0:
            name = os.path.basename(self.path) if self.path else "Untitled.pdf"
            self.main.tabs.setTabText(i, name + (" *" if m else ""))

    def selected_pages(self):
        if not len(self.doc):
            return []
        s = sorted(i.data(Qt.ItemDataRole.UserRole) for i in self.thumbs.selectedItems())
        return s or [self.view.current_page()]

    def apply_thumb_size(self, rebuild=True):
        tw = cget("thumb"); self.thumbs.setIconSize(QSize(tw, int(tw * 1.4)))
        if rebuild:
            self.rebuild_side()

    # ---- sidebar ----
    def rebuild_side(self):
        self.thumbs.clear()
        for i in range(len(self.doc)):
            it = QListWidgetItem(str(i + 1))
            it.setData(Qt.ItemDataRole.UserRole, i)
            it.setTextAlignment(Qt.AlignmentFlag.AlignHCenter)
            self.thumbs.addItem(it)
        if not len(self.doc):
            ph = QListWidgetItem(tr("Drag pages here from another document")); ph.setFlags(Qt.ItemFlag.NoItemFlags)
            ph.setData(Qt.ItemDataRole.UserRole, None); self.thumbs.addItem(ph)
        self.thumb_job += 1
        self.fill_thumbs(self.thumb_job, 0)
        self.toc.clear()
        stack = [(0, self.toc.invisibleRootItem())]
        for lvl, title, pg in self.doc.get_toc():
            while stack and stack[-1][0] >= lvl:
                stack.pop()
            parent = stack[-1][1] if stack else self.toc.invisibleRootItem()
            ti = QTreeWidgetItem(parent, [title]); ti.setData(0, Qt.ItemDataRole.UserRole, max(0, pg - 1))
            stack.append((lvl, ti))
        self.toc.expandAll()

    def _fill_visible_thumbs(self, job=None):
        job = self.thumb_job if job is None else job
        if job != self.thumb_job:
            return
        vp = self.thumbs.viewport().rect().adjusted(0, -400, 0, 400); done = 0
        for k in range(self.thumbs.count()):
            it = self.thumbs.item(k)
            if it.data(Qt.ItemDataRole.UserRole) is None or not it.icon().isNull():
                continue
            if not self.thumbs.visualItemRect(it).intersects(vp):
                continue
            pg = self.doc[it.data(Qt.ItemDataRole.UserRole)]; z = cget("thumb") / pg.rect.width
            it.setIcon(QIcon(QPixmap.fromImage(qimg(pg.get_pixmap(matrix=fitz.Matrix(z, z), alpha=False)))))
            done += 1
            if done >= 6:
                QTimer.singleShot(1, lambda: self._fill_visible_thumbs(job)); return

    def fill_thumbs(self, job, i):
        if job != self.thumb_job or i >= self.thumbs.count():
            return
        if cget("lazy_thumbs") and self.thumbs.count() > 60:
            self._fill_visible_thumbs(job); return
        for k in range(i, min(i + 6, self.thumbs.count())):
            it = self.thumbs.item(k)
            if it.data(Qt.ItemDataRole.UserRole) is None:
                continue
            pg = self.doc[it.data(Qt.ItemDataRole.UserRole)]
            z = cget("thumb") / pg.rect.width
            it.setIcon(QIcon(QPixmap.fromImage(qimg(pg.get_pixmap(matrix=fitz.Matrix(z, z), alpha=False)))))
        QTimer.singleShot(0, lambda: self.fill_thumbs(job, i + 6))

    def thumbs_moved(self, *a):
        order = [self.thumbs.item(r).data(Qt.ItemDataRole.UserRole) for r in range(self.thumbs.count())]
        if order != sorted(order):
            QTimer.singleShot(0, lambda: self.edit(lambda: self.doc.select(order)))

    # ---- search ----
    def find(self, text, direction=0):
        v = self.view
        if direction == 0 or not v.hits or getattr(self, "_q", None) != text:
            self._q = text
            hits = [(p.number, r) for p in self.doc for r in p.search_for(text)] if text else []
            v.set_hits(hits, 0 if hits else -1)
            self.main.statusBar().showMessage(f"{len(hits)} match(es)")
        else:
            v.set_hits(v.hits, (v.hidx + direction) % len(v.hits))

# ───────────────────────── settings dialog ─────────────────────────
class ToggleSwitch(QCheckBox):
    """Windows 11 style on/off switch (still a QCheckBox, so isChecked/setChecked work)."""
    def __init__(self):
        super().__init__()
        self._pos = 0.0
        self.setCursor(Qt.CursorShape.PointingHandCursor); self.setFixedSize(44, 22)
        self._anim = QPropertyAnimation(self, b"knob", self); self._anim.setDuration(140)
        self._anim.setEasingCurve(QEasingCurve.Type.OutCubic)
        self.toggled.connect(self._go)

    def _get(self):
        return self._pos

    def _set(self, v):
        self._pos = v; self.update()
    knob = Property(float, _get, _set)

    def _go(self, on):
        self._anim.stop(); self._anim.setStartValue(self._pos); self._anim.setEndValue(1.0 if on else 0.0); self._anim.start()

    def setChecked(self, b):
        super().setChecked(b); self._pos = 1.0 if b else 0.0; self.update()

    def sizeHint(self):
        return QSize(44, 22)

    def hitButton(self, pos):
        return self.rect().contains(pos)

    def paintEvent(self, e):
        p = QPainter(self); p.setRenderHint(QPainter.RenderHint.Antialiasing)
        t = self._pos; acc = QColor(cget("accent")); fg = self.palette().color(QPalette.ColorRole.WindowText)
        track = QRectF(1, 1, self.size().width() - 2, self.size().height() - 2)
        if t > 0.02:
            c = QColor(acc); c.setAlphaF(min(1.0, 0.25 + t)); p.setPen(Qt.PenStyle.NoPen); p.setBrush(c)
        else:
            c = QColor(fg); c.setAlpha(150); p.setPen(QPen(c, 1.4)); p.setBrush(Qt.BrushStyle.NoBrush)
        p.drawRoundedRect(track, track.height() / 2, track.height() / 2)
        d = 12 + 2 * t; x = 6 + t * (self.size().width() - 12 - d); y = (self.size().height() - d) / 2
        k = QColor(255, 255, 255) if t > 0.5 else QColor(fg); k.setAlpha(255 if t > 0.5 else 190)
        p.setPen(Qt.PenStyle.NoPen); p.setBrush(k); p.drawEllipse(QRectF(x, y, d, d))
        if not self.isEnabled():
            p.fillRect(self.rect(), QColor(128, 128, 128, 60))



class ColorButton(QPushButton):
    def __init__(self, color="#000000"):
        super().__init__(); self.set(color); self.clicked.connect(self.pick)

    def set(self, c):
        self.color = QColor(c).name(); self.setText(self.color)
        self.setStyleSheet(f"background:{self.color};color:{'#000' if QColor(self.color).lightness() > 128 else '#fff'}")

    def pick(self):
        c = QColorDialog.getColor(QColor(self.color), self)
        if c.isValid():
            self.set(c)


class AccentPicker(QWidget):
    PRESETS = ["#B71C3F", "#2f6fed", "#0f9d8a", "#7b4de0", "#e67e22", "#d81b60", "#2e7d32", "#475569"]

    def __init__(self):
        super().__init__()
        self.color = self.PRESETS[0]; self.btns = []
        l = QHBoxLayout(self); l.setContentsMargins(0, 0, 0, 0); l.setSpacing(7)
        for c in self.PRESETS:
            b = QToolButton(); b.setFixedSize(28, 28); b.clicked.connect(lambda _=False, c=c: self.set(c)); l.addWidget(b); self.btns.append((c, b))
        cb = QPushButton("Custom…"); cb.clicked.connect(self.pick); l.addWidget(cb); l.addStretch()

    def pick(self):
        c = QColorDialog.getColor(QColor(self.color), self)
        if c.isValid():
            self.set(c.name())

    def set(self, c):
        self.color = QColor(c).name()
        for col, b in self.btns:
            sel = col.lower() == self.color.lower()
            b.setStyleSheet(f"background:{col};border-radius:14px;border:{'3px solid palette(text)' if sel else '2px solid transparent'};")


class ToolbarGrip(QWidget):
    """Drag along the toolbar to make it bigger/smaller. Icons scale with it. Double-click resets."""
    def __init__(self, bar, win):
        super().__init__(); self.bar, self.win = bar, win
        self.setToolTip(tr("Drag to resize this toolbar · double-click to reset"))
        self._p0 = None; self._hover = False
        bar.orientationChanged.connect(lambda *_: self._orient())
        self.setAttribute(Qt.WidgetAttribute.WA_Hover, True); self._orient()

    def _orient(self):
        horiz = self.bar.orientation() == Qt.Orientation.Horizontal
        self.setFixedSize(14, 30) if horiz else self.setFixedSize(30, 14)
        self.setCursor(Qt.CursorShape.SizeHorCursor if horiz else Qt.CursorShape.SizeVerCursor)
        self.update()

    def enterEvent(self, e):
        self._hover = True; self.update()

    def leaveEvent(self, e):
        self._hover = False; self.update()

    def paintEvent(self, e):
        p = QPainter(self); p.setRenderHint(QPainter.RenderHint.Antialiasing); p.setPen(Qt.PenStyle.NoPen)
        c = ui_accent() if (self._hover or self._p0 is not None) else QColor(128, 134, 146, 150)
        p.setBrush(c); horiz = self.bar.orientation() == Qt.Orientation.Horizontal
        for k in range(3):
            x, y = (7, 7 + k * 8) if horiz else (7 + k * 8, 7)
            p.drawEllipse(QPointF(x, y + (0 if horiz else 0)), 1.8, 1.8)

    def mousePressEvent(self, e):
        if e.button() == Qt.MouseButton.LeftButton:
            self._p0 = e.globalPosition().toPoint(); self._px0 = self.bar.iconSize().width()

    def mouseMoveEvent(self, e):
        if self._p0 is None:
            return
        d = e.globalPosition().toPoint() - self._p0
        delta = d.x() if self.bar.orientation() == Qt.Orientation.Horizontal else d.y()
        px = max(14, min(44, int(round(self._px0 + delta / 3.0))))
        old = self.bar.iconSize().width()
        if px != old:
            self.bar.setIconSize(QSize(px, px))
            w, horiz = self.win, self.bar.orientation() == Qt.Orientation.Horizontal
            def too_big():
                if horiz:
                    return self.bar.sizeHint().width() > QWidget.width(w) - 40
                return self.bar.sizeHint().height() > QWidget.height(w) - 200
            while px > old and too_big():          # no room: use the biggest size that still fits
                px -= 1; self.bar.setIconSize(QSize(px, px))
            w.fit_bar_rows()

    def mouseReleaseEvent(self, e):
        if self._p0 is not None:
            m = bar_px_map(); m[self.bar.objectName()] = self.bar.iconSize().width()
            CFG.setValue("bar_px", json.dumps(m)); self._p0 = None; self.update(); self.win.fit_bar_rows()

    def mouseDoubleClickEvent(self, e):
        m = bar_px_map(); m.pop(self.bar.objectName(), None); CFG.setValue("bar_px", json.dumps(m))
        self.win.apply_settings()


class BarPopup(QFrame):
    """Right-click a toolbar: change its height, width and transparency (changes apply live)."""
    def __init__(self, win, bar):
        super().__init__(win, Qt.WindowType.Popup); self.setObjectName("bar_popup"); self.win, self.bar = win, bar
        n = bar.objectName(); H, Wm, A = bar_px_map("bar_px"), bar_px_map("bar_w"), bar_px_map("bar_a")
        lay = QVBoxLayout(self); lay.setContentsMargins(16, 14, 16, 14); lay.setSpacing(8)
        title = QLabel(tr({"bar_main": "Main toolbar", "bar_tools": "Tools toolbar", "bar_opts": "Options toolbar"}.get(n, n))); title.setObjectName("sec")
        lay.addWidget(title)
        def slider_row(text, lo, hi, val, suffix, cb):
            row = QHBoxLayout(); lab = QLabel(tr(text)); lab.setMinimumWidth(78); sl = QSlider(Qt.Orientation.Horizontal)
            sl.setRange(lo, hi); sl.setValue(val); sl.setMinimumWidth(170); v = QLabel(f"{val}{suffix}"); v.setMinimumWidth(44)
            sl.valueChanged.connect(lambda x: (v.setText(f"{x}{suffix}"), cb(x)))
            row.addWidget(lab); row.addWidget(sl, 1); row.addWidget(v); lay.addLayout(row); return sl
        self.sh = slider_row("Height", 14, 44, int(H.get(n, bar.iconSize().width())), " px", lambda x: win.set_bar_val("bar_px", n, x))
        wrow = QHBoxLayout(); wl = QLabel(tr("Width")); wl.setMinimumWidth(78)
        self.cw = QComboBox(); self.cw.addItems([tr("Auto"), tr("Fill row"), tr("Custom")])
        self.sw = QSpinBox(); self.sw.setRange(200, 4000); self.sw.setSuffix(" px"); self.sw.setValue(max(200, bar.width()))
        cur = int(Wm.get(n, 0)); self.cw.setCurrentIndex(0 if cur == 0 else 1 if cur == -1 else 2)
        if cur > 0:
            self.sw.setValue(cur)
        self.sw.setEnabled(cur > 0)
        def wchanged(*_):
            i = self.cw.currentIndex(); self.sw.setEnabled(i == 2)
            win.set_bar_val("bar_w", n, 0 if i == 0 else -1 if i == 1 else self.sw.value())
        self.cw.currentIndexChanged.connect(wchanged); self.sw.valueChanged.connect(lambda *_: wchanged() if self.cw.currentIndex() == 2 else None)
        wrow.addWidget(wl); wrow.addWidget(self.cw, 1); wrow.addWidget(self.sw); lay.addLayout(wrow)
        self.sa = slider_row("Opacity", 10, 100, int(A.get(n, cget("glass_opacity"))), " %", lambda x: win.set_bar_val("bar_a", n, x))
        rb = QPushButton(tr("Reset this bar")); rb.clicked.connect(lambda: (win.reset_bar(n), self.close())); lay.addWidget(rb)
        hint = QLabel(tr("Drag the dotted handle on the left of a bar to move it.")); hint.setObjectName("desc"); hint.setWordWrap(True); lay.addWidget(hint)
        self.setFixedWidth(360)


class ThemePicker(QWidget):
    """One-click color themes: sets accent colour and light/dark in the settings dialog (press Apply to see it)."""
    THEMES = [("Burgundy", "#8E1B32", "Light"), ("Midnight", "#4F8CFF", "Dark"), ("Ocean", "#2563EB", "Light"),
              ("Emerald", "#0F9D6E", "Dark"), ("Sunset", "#D9730D", "Light"), ("Violet", "#7C4DE0", "Dark"),
              ("Graphite", "#6B7280", "Dark")]

    def __init__(self, on_pick):
        super().__init__()
        g = QGridLayout(self); g.setContentsMargins(0, 0, 0, 0); g.setSpacing(8)
        for i, (name, col, th) in enumerate(self.THEMES):
            b = QPushButton("  " + tr(name)); b.setObjectName("chip"); b.setCursor(Qt.CursorShape.PointingHandCursor)
            pm = QPixmap(16, 16); pm.fill(Qt.GlobalColor.transparent)
            p = QPainter(pm); p.setRenderHint(QPainter.RenderHint.Antialiasing); p.setPen(Qt.PenStyle.NoPen)
            p.setBrush(QColor(col)); p.drawEllipse(1, 1, 14, 14); p.end()
            b.setIcon(QIcon(pm)); b.setIconSize(QSize(16, 16))
            b.setToolTip(f"{tr(th)} · {col}")
            b.clicked.connect(lambda _=False, c=col, t=th: on_pick(c, t))
            g.addWidget(b, i // 4, i % 4)
        g.setColumnStretch(4, 1)


class ToolsPicker(QListWidget):
    def __init__(self):
        super().__init__(); self.setMaximumHeight(230)
        col = QApplication.palette().color(QPalette.ColorRole.WindowText)
        for k, label in TOOLS:
            it = QListWidgetItem(make_icon(k, col, 48), tr(label)); it.setData(Qt.ItemDataRole.UserRole, k)
            it.setFlags(it.flags() | Qt.ItemFlag.ItemIsUserCheckable); it.setCheckState(Qt.CheckState.Checked); self.addItem(it)

    def set(self, hidden):
        hs = set(filter(None, hidden.split(",")))
        for i in range(self.count()):
            it = self.item(i)
            it.setCheckState(Qt.CheckState.Unchecked if it.data(Qt.ItemDataRole.UserRole) in hs else Qt.CheckState.Checked)

    def get(self):
        return ",".join(self.item(i).data(Qt.ItemDataRole.UserRole) for i in range(self.count())
                        if self.item(i).checkState() == Qt.CheckState.Unchecked)


class PathEdit(QWidget):
    def __init__(self):
        super().__init__()
        self.edit = QLineEdit(); self.edit.setPlaceholderText("empty = ask every time")
        b = QPushButton("…"); b.setMaximumWidth(36); b.clicked.connect(self.browse)
        l = QHBoxLayout(self); l.setContentsMargins(0, 0, 0, 0); l.addWidget(self.edit); l.addWidget(b)

    def browse(self):
        p, _ = QFileDialog.getOpenFileName(self, "Signature image", "", "Images (*.png *.jpg *.jpeg *.bmp)")
        if p:
            self.edit.setText(p)


SECTIONS = [("General", "settings"), ("Appearance", "palette"), ("Toolbars", "bars"), ("Viewer", "eye"),
            ("Performance", "command"), ("Shortcuts", "keyboard"), ("Annotations", "edit"), ("Printing", "print"), ("Advanced", "sliders")]


class _Page:
    """One settings page: section titles + rounded cards with rows (label on the left, control on the right)."""
    def __init__(self, dlg, title, icon):
        self.dlg, self.cards, self.cur = dlg, [], None
        self.scroll = QScrollArea(); self.scroll.setWidgetResizable(True); self.scroll.setFrameShape(QFrame.Shape.NoFrame)
        inner = QWidget(); self.lay = QVBoxLayout(inner); self.lay.setContentsMargins(4, 0, 14, 18); self.lay.setSpacing(4)
        self.lay.setAlignment(Qt.AlignmentFlag.AlignTop); self.scroll.setWidget(inner)

    def head(self, text):
        h = QLabel(text); h.setObjectName("hdr"); self.lay.addWidget(h)
        fr = QFrame(); fr.setObjectName("card"); v = QVBoxLayout(fr); v.setContentsMargins(0, 0, 0, 0); v.setSpacing(0)
        self.lay.addWidget(fr)
        self.cur = dict(head=h, frame=fr, lay=v, rows=[]); self.cards.append(self.cur)

    def row(self, label, w, tip=""):
        c = self.cur
        row = QFrame(); row.setObjectName("row"); row.setProperty("first", not c["rows"])
        wide = isinstance(w, (ToolsPicker, AccentPicker, ThemePicker, PathEdit, QLineEdit)) and not isinstance(w, QSpinBox)
        box = QVBoxLayout(row) if wide else QHBoxLayout(row)
        box.setContentsMargins(16, 11, 16, 11); box.setSpacing(8)
        txt = QVBoxLayout(); txt.setSpacing(2)
        lab = QLabel(label); lab.setWordWrap(True); txt.addWidget(lab)
        if tip:
            d = QLabel(tip); d.setObjectName("desc"); d.setWordWrap(True); txt.addWidget(d)
        if wide:
            box.addLayout(txt); box.addWidget(w)
        else:
            box.addLayout(txt, 1); box.addWidget(w, 0, Qt.AlignmentFlag.AlignVCenter | Qt.AlignmentFlag.AlignRight)
        c["lay"].addWidget(row); c["rows"].append((row, lab))
        return row


class SettingsDialog(QDialog):
    def __init__(self, win, page=None):
        super().__init__(win)
        self.win = win; self.w = {}; self.pages = []
        self.setWindowTitle("Settings"); self.resize(900, 660)
        root = QVBoxLayout(self)
        self.search = QLineEdit(); self.search.setPlaceholderText("Search settings…"); self.search.setClearButtonEnabled(True)
        self.search.textChanged.connect(self.filter)
        self.rows, self.adv_rows, self.sc = {}, set(), {}
        top = QHBoxLayout(); top.setSpacing(10); top.addWidget(self.search, 1)
        top.addWidget(QLabel(tr("Show advanced"))); adv_sw = ToggleSwitch(); self.w["show_advanced"] = adv_sw; top.addWidget(adv_sw)
        adv_sw.toggled.connect(lambda *_: self.filter(self.search.text()))
        root.addLayout(top)
        body = QHBoxLayout(); body.setSpacing(12); root.addLayout(body, 1)
        self.nav = QListWidget(); self.nav.setObjectName("nav"); self.nav.setFixedWidth(200); self.nav.setIconSize(QSize(20, 20))
        self.stack = QStackedWidget(); body.addWidget(self.nav); body.addWidget(self.stack, 1)
        self.nav.currentRowChanged.connect(self.stack.setCurrentIndex)
        col = QApplication.palette().color(QPalette.ColorRole.WindowText)

        def page_(title, icon):
            pg = _Page(self, title, icon); self.stack.addWidget(pg.scroll); self.pages.append(pg)
            ic = make_icon(icon, col, 48)
            ic.addPixmap(make_icon(icon, QColor("white"), 48, accent=QColor("white")).pixmap(48, 48), QIcon.Mode.Selected)
            it = QListWidgetItem(ic, tr(title)); it.setData(Qt.ItemDataRole.UserRole, title); self.nav.addItem(it)
            return pg

        def add(pg, label, key, w, tip=""):
            self.w[key] = w; self.rows[key] = pg.row(label, w, tip)

        def combo(vals): return mcombo(vals)

        def spin(a, b, suf="", special=""):
            sp = QSpinBox(); sp.setRange(a, b); sp.setSuffix(suf); sp.setMinimumWidth(110)
            if special:
                sp.setSpecialValueText(special)
            return sp
        T = ToggleSwitch

        pg = page_("General", "settings")
        pg.head("Startup")
        lc = QComboBox(); lc.addItem("English", "en"); lc.addItem("العربية", "ar")
        add(pg, "Language", "language", lc)
        add(pg, "Default tool", "default_tool", combo(["Hand", "Pointer"]))
        add(pg, "Show splash screen on start", "show_splash", T())
        add(pg, "Show welcome page when no file is open", "show_welcome", T())
        add(pg, "Reopen last session on start", "restore_session", T())
        add(pg, "Remember window size and position", "remember_geom", T())
        pg.head("Files")
        add(pg, "Zoom when opening a file", "default_zoom", combo(["Fit width", "Fit page", "100%", "Remember last"]))
        add(pg, "Show sidebar on open", "sidebar", T())
        add(pg, "Remember last page and zoom for each file", "remember_pos", T())
        add(pg, "Recent files to keep", "recent_max", spin(0, 30))
        add(pg, "Undo levels", "undo_levels", spin(1, 50))
        add(pg, "Ask before deleting pages", "confirm_delete", T())
        add(pg, "Optimize file when saving", "save_optimize", T())
        add(pg, "Auto-backup every", "autosave_min", spin(0, 60, " min", "Off "))
        pg.head("Reading")
        add(pg, "Show floating toolbar on text selection", "sel_toolbar", T(), "Copy, highlight, underline and note right next to the selected text")

        pg = page_("Appearance", "palette")
        pg.head("Theme")
        pg.row(tr("One-click themes"), ThemePicker(self._pick_theme), tr("Sets the accent color and light/dark together. Press Apply to see it"))
        add(pg, "Theme", "theme", combo(["Light", "Dark", "System", "Auto (day/night)"]), "Auto switches to dark in the evening")
        add(pg, "Dark theme starts at", "theme_dark_from", spin(0, 23, " h"), "Used by Auto (day/night)")
        add(pg, "Dark theme ends at", "theme_dark_to", spin(0, 23, " h"))
        add(pg, "Accent color", "accent", AccentPicker())
        pg.head("Look & feel")
        add(pg, "Corner roundness", "corner_style", combo(["Sharp", "Soft", "Round"]), "Bars, cards, menus and dialogs")
        add(pg, "Toolbar edges", "bar_style", combo(["Floating", "Flat", "Glow"]), "Glow adds an accent-colored edge")
        add(pg, "Button shape", "btn_shape", combo(["Square", "Rounded", "Pill"]))
        add(pg, "Density", "density", combo(["Compact", "Normal", "Comfortable"]))
        add(pg, "Glass look (translucent bars)", "glass_ui", T(), "Bars and panels become slightly see-through")
        add(pg, "Glass transparency", "glass_opacity", spin(50, 100, " %"), "Lower = more see-through")
        add(pg, "Ambient glow", "ambient_glow", T(), "Soft accent light behind the bars (light on resources)")
        add(pg, "Luxury Frosted Glass (Windows 11 Acrylic)", "luxury_glass", T(), "Real blur from Windows. Heavier on slow PCs")
        pg.head("Motion")
        add(pg, "Animations", "anim_level", combo(["Off", "Fast", "Smooth"]), "Page fade-in and sliding highlights")
        add(pg, "Reduce motion", "reduce_motion", T(), "Turns off every animation")
        add(pg, "Smooth scrolling animation", "smooth_scroll", T())
        add(pg, "Sepia reading mode", "sepia_mode", T())
        pg.head("Windows 11")
        add(pg, "Windows 11 title bar color", "titlebar_blend", T(), "Title bar follows the app theme")
        add(pg, "Mica backdrop (experimental, restart needed)", "mica", T(), "Translucent background like Windows 11 apps. Turn off if the window looks wrong")
        pg.head("Interface")
        add(pg, "Interface font", "ui_font", QFontComboBox())
        add(pg, "Interface font size", "ui_size", spin(8, 22))
        add(pg, "Show status bar", "show_status", T())
        add(pg, "Show tooltips", "show_tooltips", T())
        pg.head("Icons")
        add(pg, "Icon style", "icon_style", combo(["Fluent", "Duotone", "Outline"]))
        add(pg, "Icon color", "icon_color", combo(["Auto", "Accent"]))
        add(pg, "Icon size", "icon_size", spin(14, 48, " px"))
        add(pg, "Show icons in menus", "menu_icons", T())

        pg = page_("Toolbars", "bars")
        pg.head("Style")
        add(pg, "Main toolbar style", "main_style", combo(list(STYLES)))
        add(pg, "Tools toolbar style", "tools_style", combo(list(STYLES)))
        add(pg, "Toolbar layout", "toolbar_mode", combo(["Docked Top", "Floating Pill"]))
        add(pg, "Tools toolbar position", "tools_pos", combo(["Left", "Top", "Right"]))
        rb_ = QPushButton(tr("Reset")); rb_.clicked.connect(self.win.reset_bar_layout)
        pg.row(tr("Toolbar layout"), rb_, tr("Right-click a toolbar for height, width and opacity. Drag its dotted handle to move it. This resets all bars"))
        pg.head("Measure Tool")
        add(pg, "Measurement unit", "measure_unit", combo(["mm", "cm", "m", "inch"]))
        add(pg, "Drawing scale", "measure_scale", spin(1, 500, " x"))
        add(pg, "Show main toolbar", "show_main", T())
        add(pg, "Show tools toolbar", "show_tools", T())
        add(pg, "Show color / width / font bar", "show_opts", T())
        pg.head("Visible tools")
        add(pg, "Visible tools", "hidden_tools", ToolsPicker())

        pg = page_("Viewer", "eye")
        pg.head("Pages")
        add(pg, "Page layout", "layout", combo(["Single page", "Two pages"]))
        add(pg, "Gap between pages", "gap", spin(0, 60, " px"))
        add(pg, "Page border", "page_border", T())
        add(pg, "Page shadow", "page_shadow", T())
        add(pg, "Background color", "view_bg", ColorButton())
        pg.head("Quality & zoom")
        add(pg, "Rendering quality", "render_quality", combo(["Standard", "High", "Ultra"]), "Higher = sharper text, uses more memory")
        add(pg, "Zoom step", "zoom_step", spin(5, 100, " %"))
        add(pg, "Night mode for pages (default)", "night", T())
        add(pg, "Search highlight color", "search_color", ColorButton())
        pg.head("Sidebar")
        add(pg, "Thumbnail size", "thumb", spin(60, 260, " px"))

        pg = page_("Performance", "command")
        pg.head("Scrolling & rendering")
        add(pg, "Lower quality while scrolling fast", "perf_adaptive", T(), "Pages sharpen as soon as you stop. Makes fast scrolling smoother")
        add(pg, "Page cache size", "cache_mb", spin(32, 2048, " MB"), "Keeps rendered pages in memory so scrolling back is instant")
        lb = QPushButton(tr("Apply")); lb.clicked.connect(self._lightweight)
        pg.row(tr("Lightweight mode"), lb, tr("Turns off blur, shadows and animations for the smoothest speed. Press OK/Apply after"))
        pg.head("Large documents")
        add(pg, "Large document mode above", "large_file_pages", spin(0, 5000, " pages"), "Turns off shadows and smooth-scroll animation for long files. 0 = never")
        add(pg, "Load thumbnails on demand", "lazy_thumbs", T(), "Only draws thumbnails you can see (long files open faster)")

        pg = page_("Shortcuts", "keyboard")
        pg.head("Keyboard shortcuts")
        for text, (act_, key_) in self.win.sc_reg.items():
            ed = QKeySequenceEdit(); ed.setMaximumSequenceLength(1); ed.setMinimumWidth(150)
            rb = QToolButton(); rb.setText(tr("Reset")); rb.setToolTip(tr("Back to the default shortcut"))
            dk = QKeySequence(key_)
            rb.clicked.connect(lambda _=False, e=ed, d=dk: e.setKeySequence(d))
            cl = QToolButton(); cl.setText("✕"); cl.setToolTip(tr("Remove shortcut")); cl.clicked.connect(lambda _=False, e=ed: e.clear())
            cont = QWidget(); hl = QHBoxLayout(cont); hl.setContentsMargins(0, 0, 0, 0); hl.setSpacing(6)
            hl.addWidget(ed); hl.addWidget(cl); hl.addWidget(rb)
            pg.row(tr(text.replace("&&", "&").replace("&", "")), cont)
            self.sc[text] = (ed, dk)

        pg = page_("Annotations", "edit")
        pg.head("Defaults")
        add(pg, "Default drawing color", "color", ColorButton())
        add(pg, "Default line width", "width", spin(1, 30))
        add(pg, "Default text size", "fsize", spin(5, 200))
        add(pg, "Highlight color", "hl_color", ColorButton())
        add(pg, "Highlight opacity", "hl_opacity", spin(10, 100, " %"))
        add(pg, "Redaction color", "redact_color", ColorButton())
        add(pg, "Font for added text", "text_font", combo(list(FONTS)))
        pg.head("Author")
        au = QLineEdit(); au.setPlaceholderText(os.environ.get("USERNAME", ""))
        add(pg, "Author name for comments", "author", au)
        pg.head("Signature")
        add(pg, "Signature image", "sig", PathEdit())

        pg = page_("Printing", "print")
        pg.head("Defaults")
        add(pg, "Default quality (DPI)", "print_dpi", combo(["150", "300", "600", "1200"]))
        add(pg, "Default paper", "print_paper", combo(["Printer default", "A4", "A3", "A5", "Letter", "Legal"]))
        add(pg, "Default sizing", "print_sizing", combo(["Fit", "Actual size", "Shrink oversized", "Custom scale"]))
        add(pg, "Default duplex", "print_duplex", combo(["Off", "Long edge", "Short edge"]))
        add(pg, "Default pages per sheet", "print_per", combo(["1", "2", "4", "6", "9", "16"]))
        add(pg, "Grayscale by default", "print_gray", T())
        add(pg, "Print comments by default", "print_annots", T())
        add(pg, "Remember last printer", "print_remember", T())

        pg = page_("Advanced", "sliders")
        pg.head("Advanced")
        for text, fn in [("Export settings…", self.export_cfg), ("Import settings…", self.import_cfg),
                         ("Clear recent files", self.clear_recent), ("Open settings folder", self.open_folder),
                         ("Reset all settings", self.reset_all)]:
            b = QPushButton(text); b.clicked.connect(lambda _=False, fn=fn: fn()); pg.row(text, b)

        bb = QDialogButtonBox(QDialogButtonBox.StandardButton.Ok | QDialogButtonBox.StandardButton.Apply |
                              QDialogButtonBox.StandardButton.RestoreDefaults | QDialogButtonBox.StandardButton.Cancel)
        bb.accepted.connect(lambda: (self.save(), self.accept())); bb.rejected.connect(self.reject)
        bb.button(QDialogButtonBox.StandardButton.Apply).clicked.connect(self.save)
        bb.button(QDialogButtonBox.StandardButton.RestoreDefaults).clicked.connect(lambda: self.load(defaults=True))
        root.addWidget(bb)
        ADV = ("luxury_glass", "glass_opacity", "mica", "titlebar_blend", "density", "show_tooltips", "menu_icons", "zoom_step", "gap",
               "page_border", "page_shadow", "search_color", "hl_opacity", "redact_color", "author", "save_optimize", "undo_levels",
               "cache_mb", "large_file_pages", "lazy_thumbs", "theme_dark_from", "theme_dark_to", "luxury_glass", "ambient_glow")
        self.adv_rows = {self.rows[k] for k in ADV if k in self.rows}
        self.load(); self.filter(""); self.nav.setCurrentRow(page or 0)

    # ---- search ----
    def filter(self, text):
        q = text.strip().lower(); first = None
        adv_on = self.w["show_advanced"].isChecked()
        for pi, pg in enumerate(self.pages):
            found = False
            for c in pg.cards:
                any_ = False
                for row, lab in c["rows"]:
                    vis = ((not q) or q in lab.text().lower()) and (bool(q) or adv_on or row not in self.adv_rows)
                    row.setVisible(vis); any_ = any_ or vis
                show = any_
                c["frame"].setVisible(show); c["head"].setVisible(show)
                found = found or (bool(q) and any_)
            self.nav.item(pi).setHidden(bool(q) and not found)
            if found and first is None:
                first = pi
        if q and first is not None:
            self.nav.setCurrentRow(first)

    def _lightweight(self):
        for k, v in (("luxury_glass", False), ("mica", False), ("page_shadow", False), ("smooth_scroll", False),
                     ("perf_adaptive", True), ("lazy_thumbs", True)):
            if k in self.w:
                cset(self.w[k], v)
        if "render_quality" in self.w:
            cset(self.w["render_quality"], "Standard")

    def _pick_theme(self, accent, theme):
        self.w["accent"].set(accent); cset(self.w["theme"], theme)

    # ---- values ----
    def load(self, defaults=False):
        ov = sc_overrides()
        for t, (ed, dk) in self.sc.items():
            ed.setKeySequence(dk if defaults else QKeySequence(ov.get(t, dk.toString(QKeySequence.SequenceFormat.PortableText))))
        for k, w in self.w.items():
            v = DEFAULTS[k] if defaults else cget(k)
            if isinstance(w, QFontComboBox): w.setCurrentFont(QFont(str(v)))
            elif isinstance(w, QComboBox): cset(w, str(v))
            elif isinstance(w, QCheckBox): w.setChecked(bool(v))
            elif isinstance(w, QSpinBox): w.setValue(int(v))
            elif isinstance(w, ColorButton): w.set(v)
            elif isinstance(w, AccentPicker): w.set(v)
            elif isinstance(w, ToolsPicker): w.set(str(v))
            elif isinstance(w, PathEdit): w.edit.setText(str(v))
            elif isinstance(w, QLineEdit): w.setText(str(v))

    def save(self):
        for k, w in self.w.items():
            if isinstance(w, QFontComboBox): v = w.currentFont().family()
            elif isinstance(w, QComboBox): v = cdata(w)
            elif isinstance(w, QCheckBox): v = w.isChecked()
            elif isinstance(w, QSpinBox): v = w.value()
            elif isinstance(w, ColorButton): v = w.color
            elif isinstance(w, AccentPicker): v = w.color
            elif isinstance(w, ToolsPicker): v = w.get()
            elif isinstance(w, PathEdit): v = w.edit.text()
            else: v = w.text()
            CFG.setValue(k, v)
        self.save_shortcuts()
        m = self.win
        m.color, m.color_set = QColor(cget("color")), False
        m.width.setValue(cget("width")); m.fsize.setValue(cget("fsize"))
        m.apply_settings()
        retranslate(self)
        for i in range(self.nav.count()):
            self.nav.item(i).setText(tr(self.nav.item(i).data(Qt.ItemDataRole.UserRole)))

    def save_shortcuts(self):
        PT = QKeySequence.SequenceFormat.PortableText
        vals = {t: ed.keySequence().toString(PT) for t, (ed, dk) in self.sc.items()}
        seen, dup = {}, []
        for t, v in vals.items():
            if v:
                if v in seen:
                    dup.append(f"{v}:  {seen[v]}  /  {t}")
                seen[v] = seen.get(v, t)
        if dup:
            QMessageBox.warning(self, APP, tr("Some shortcuts are used twice, so shortcut changes were not saved:") + "\n\n" + "\n".join(dup))
            return
        over = {t: v for t, v in vals.items() if v != self.sc[t][1].toString(PT)}
        CFG.setValue("shortcuts", json.dumps(over, ensure_ascii=False))
        for t, (a, key) in self.win.sc_reg.items():
            a.setShortcut(QKeySequence(vals.get(t, key)))

    def export_cfg(self):
        import json
        p, _ = QFileDialog.getSaveFileName(self, "Export settings…", "ProFolio-settings.json", "JSON (*.json)")
        if p:
            self.save()
            with open(p, "w", encoding="utf-8") as fh:
                json.dump({**{k: cget(k) for k in DEFAULTS}, "_shortcuts": sc_overrides()}, fh, ensure_ascii=False, indent=2)
            self.win.statusBar().showMessage("Settings exported", 4000)

    def import_cfg(self):
        import json
        p, _ = QFileDialog.getOpenFileName(self, "Import settings…", "", "JSON (*.json)")
        if p:
            try:
                with open(p, encoding="utf-8") as fh:
                    data = json.load(fh)
                for k, v in data.items():
                    if k in DEFAULTS:
                        CFG.setValue(k, v)
                if isinstance(data.get("_shortcuts"), dict):
                    CFG.setValue("shortcuts", json.dumps(data["_shortcuts"], ensure_ascii=False))
                self.load(); self.save(); self.win.statusBar().showMessage("Settings imported", 4000)
            except Exception as e:
                QMessageBox.warning(self, APP, str(e))

    def clear_recent(self):
        CFG.setValue("recent", []); self.win.refresh_recent(); self.win.update_stack()

    def open_folder(self):
        QDesktopServices.openUrl(QUrl.fromLocalFile(_log_dir()))

    def reset_all(self):
        if QMessageBox.question(self, APP, "Reset all settings to defaults?") == QMessageBox.StandardButton.Yes:
            self.load(defaults=True); self.save()


# ───────────────────────── welcome page & splash ─────────────────────────
def _logo_pixmap(size):
    pm = QPixmap(asset("profolio.png"))
    if not pm.isNull():
        return pm.scaled(size, size, Qt.AspectRatioMode.KeepAspectRatio, Qt.TransformationMode.SmoothTransformation)
    out = QPixmap(size, size); out.fill(Qt.GlobalColor.transparent)
    p = QPainter(out); p.setRenderHint(QPainter.RenderHint.Antialiasing)
    p.setPen(Qt.PenStyle.NoPen); p.setBrush(QColor(cget("accent"))); p.drawRoundedRect(QRectF(0, 0, size, size), size * .3, size * .3)
    f = QFont(cget("ui_font")); f.setPixelSize(int(size * .55)); f.setBold(True); p.setFont(f); p.setPen(QColor("#ffffff"))
    p.drawText(QRectF(0, 0, size, size), Qt.AlignmentFlag.AlignCenter, "P"); p.end()
    return out


class ActionCard(QPushButton):
    """Big clickable card: icon tile + title + one-line description."""
    def __init__(self, icon, title, sub, primary=False):
        super().__init__()
        self.setObjectName("action_card"); self.setProperty("primary", primary); self._ic_name, self._primary = icon, primary
        self.setCursor(Qt.CursorShape.PointingHandCursor); self.setMinimumHeight(122)
        lay = QVBoxLayout(self); lay.setContentsMargins(18, 16, 18, 16); lay.setSpacing(4)
        ic = QLabel(); ic.setObjectName("card_icon"); ic.setFixedSize(44, 44); ic.setAlignment(Qt.AlignmentFlag.AlignCenter)
        self.ic = ic; self.restyle()
        t = QLabel(title); t.setObjectName("card_title"); s = QLabel(sub); s.setObjectName("card_sub"); s.setWordWrap(True)
        lay.addWidget(ic); lay.addSpacing(6); lay.addWidget(t); lay.addWidget(s); lay.addStretch(1)
        for w in (ic, t, s):
            w.setAttribute(Qt.WidgetAttribute.WA_TransparentForMouseEvents)

    def restyle(self):
        self.ic.setPixmap(make_icon(self._ic_name, "#FFFFFF" if self._primary else ui_accent(), 44).pixmap(24, 24))


class WelcomePage(QWidget):
    def __init__(self, main):
        super().__init__()
        self.main = main
        outer = QVBoxLayout(self); outer.setContentsMargins(20, 10, 20, 60)
        wrap = QFrame(); wrap.setObjectName("welcome_wrap"); wrap.setMaximumWidth(1040)
        cols = QHBoxLayout(wrap); cols.setContentsMargins(0, 0, 0, 0); cols.setSpacing(44)

        # ---- left: greeting, quick actions, tools ----
        left = QVBoxLayout(); left.setSpacing(22)
        hdr = QHBoxLayout(); hdr.setSpacing(16)
        logo = QLabel(); logo.setPixmap(_logo_pixmap(64)); hdr.addWidget(logo)
        tb = QVBoxLayout(); tb.setSpacing(3)
        row = QHBoxLayout(); row.setSpacing(10)
        t1 = QLabel(app_name()); t1.setObjectName("h_title")
        ver = QLabel(VER); ver.setObjectName("ver")
        row.addWidget(t1); row.addWidget(ver, 0, Qt.AlignmentFlag.AlignVCenter); row.addStretch(1)
        greet = (("مساء الخير — " if time.localtime().tm_hour >= 12 else "صباح الخير — ") if LANG == "ar" else
                 ("Good evening — " if time.localtime().tm_hour >= 12 else "Good morning — "))
        t2 = QLabel(greet + tr("View, edit and print PDF files")); t2.setObjectName("desc")
        tb.addLayout(row); tb.addWidget(t2); hdr.addLayout(tb, 1)
        left.addLayout(hdr)

        self.cards, self.chips = [], []
        grid = QGridLayout(); grid.setSpacing(14)
        for i, (ic, ttl, sub, fn, prim) in enumerate([
                ("open", "Open a PDF", "Browse your files", main.open_dialog, True),
                ("merge", "Merge PDFs", "Combine into one file", main.merge, False),
                ("image", "Images to PDF", "Pictures to pages", main.images_to_pdf, False)]):
            c = ActionCard(ic, tr(ttl), tr(sub), prim); c.clicked.connect(fn); grid.addWidget(c, 0, i); self.cards.append(c)
        left.addLayout(grid)

        self.open_lbl = QLabel(tr("Open documents")); self.open_lbl.setObjectName("sec"); left.addWidget(self.open_lbl)
        self.open_row = QHBoxLayout(); self.open_row.setSpacing(8); left.addLayout(self.open_row)
        sec = QLabel(tr("Quick tools")); sec.setObjectName("sec"); left.addWidget(sec)
        chips = QHBoxLayout(); chips.setSpacing(10)
        for ic, lbl, fn in [("split", "Split", main.split), ("compress", "Compress", main.compress),
                            ("ocr", "OCR", main.ocr), ("lock", "Protect", main.protect)]:
            b = QPushButton("  " + tr(lbl)); b.setObjectName("chip"); b.setCursor(Qt.CursorShape.PointingHandCursor)
            b._ic_name = ic; self.chips.append(b); b.setIconSize(QSize(16, 16))
            b.clicked.connect(lambda _=False, f=fn: f() if main.tab else QMessageBox.information(main, app_name(), tr("Open a PDF first.")))
            chips.addWidget(b)
        chips.addStretch(1); left.addLayout(chips); left.addStretch(1)
        cols.addLayout(left, 11)

        # ---- right: recent files + drop hint ----
        right = QVBoxLayout(); right.setSpacing(12)
        rl = QLabel(tr("Recent files")); rl.setObjectName("sec"); right.addWidget(rl)
        self.rec_list = QListWidget(); self.rec_list.setObjectName("recent"); self.rec_list.setMinimumHeight(300)
        self.rec_list.setVerticalScrollMode(QAbstractItemView.ScrollMode.ScrollPerPixel)
        op = lambda it: it.data(Qt.ItemDataRole.UserRole) and main.open_path(it.data(Qt.ItemDataRole.UserRole))
        self.rec_list.itemClicked.connect(op)
        right.addWidget(self.rec_list, 1)
        hint = QLabel(tr("Drag a PDF here to open it")); hint.setObjectName("drop"); hint.setAlignment(Qt.AlignmentFlag.AlignCenter)
        right.addWidget(hint)
        cols.addLayout(right, 9)

        self._cols = cols
        sc = QScrollArea(); sc.setWidgetResizable(True); sc.setFrameShape(QFrame.Shape.NoFrame)
        sc.setStyleSheet("QScrollArea{background:transparent;border:0}"); sc.viewport().setAutoFillBackground(False)
        holder = QWidget(); holder.setAutoFillBackground(False)
        hl_ = QVBoxLayout(holder); hl_.setContentsMargins(0, 0, 0, 0)
        hl_.addWidget(wrap, 0, Qt.AlignmentFlag.AlignHCenter | Qt.AlignmentFlag.AlignVCenter)
        sc.setWidget(holder); outer.addWidget(sc)
        self.restyle()

    def resizeEvent(self, e):
        super().resizeEvent(e)
        self._cols.setDirection(QBoxLayout.Direction.TopToBottom if self.width() < 820 else QBoxLayout.Direction.LeftToRight)

    def restyle(self):
        for c in self.cards: c.restyle()
        for b in self.chips: b.setIcon(make_icon(b._ic_name, ui_accent(), 32))
        self.refresh()

    def _open_docs(self):
        while self.open_row.count():
            it = self.open_row.takeAt(0)
            if it.widget():
                it.widget().deleteLater()
        tabs = self.main.tabs; n = tabs.count()
        self.open_lbl.setVisible(n > 0)
        fm = QFontMetrics(self.font())
        for i in range(min(n, 4)):
            b = QPushButton(fm.elidedText(tabs.tabText(i), Qt.TextElideMode.ElideMiddle, 150)); b.setObjectName("chip")
            b.setCursor(Qt.CursorShape.PointingHandCursor)
            b.clicked.connect(lambda _=False, k=i: (self.main.tabs.setCurrentIndex(k), self.main.update_stack(), self.main.tab_changed()))
            self.open_row.addWidget(b)
        if n > 4:
            more = QLabel(f"+{n - 4}"); more.setObjectName("desc"); self.open_row.addWidget(more)
        self.open_row.addStretch(1)

    def refresh(self):
        self._open_docs()
        self.rec_list.clear()
        rec = [p for p in self.main.cfg.value("recent", [], list) if os.path.exists(p)][:8]
        if not rec:
            it = QListWidgetItem(tr("No recent files")); it.setFlags(Qt.ItemFlag.NoItemFlags); self.rec_list.addItem(it); return
        icon = make_icon("doc", ui_accent(), 48).pixmap(22, 22)
        fm = QFontMetrics(self.font())
        for p in rec:
            it = QListWidgetItem(); it.setData(Qt.ItemDataRole.UserRole, p); it.setSizeHint(QSize(0, 56)); self.rec_list.addItem(it)
            w = QWidget(); w.setAttribute(Qt.WidgetAttribute.WA_TransparentForMouseEvents)
            hl = QHBoxLayout(w); hl.setContentsMargins(12, 6, 12, 6); hl.setSpacing(12)
            ic = QLabel(); ic.setPixmap(icon); ic.setFixedWidth(24); hl.addWidget(ic)
            vl = QVBoxLayout(); vl.setSpacing(0)
            n = QLabel(fm.elidedText(os.path.basename(p), Qt.TextElideMode.ElideMiddle, 340)); n.setObjectName("rname")
            d = QLabel(fm.elidedText(os.path.dirname(p), Qt.TextElideMode.ElideMiddle, 340)); d.setObjectName("rpath")
            vl.addWidget(n); vl.addWidget(d); hl.addLayout(vl, 1)
            self.rec_list.setItemWidget(it, w)


def make_splash():
    W, H = 600, 340
    pm = QPixmap(W, H); pm.fill(Qt.GlobalColor.transparent)
    p = QPainter(pm); p.setRenderHint(QPainter.RenderHint.Antialiasing); p.setRenderHint(QPainter.RenderHint.SmoothPixmapTransform)
    clip = QPainterPath(); clip.addRoundedRect(QRectF(1, 1, W - 2, H - 2), 24, 24); p.setClipPath(clip)
    g = QLinearGradient(0, 0, W, H); g.setColorAt(0, QColor("#fbfbfd")); g.setColorAt(1, QColor("#dfe3ea"))
    p.fillRect(QRectF(0, 0, W, H), g)
    acc = QColor(cget("accent"))
    p.fillRect(QRectF(0, H - 7, W, 7), acc)
    p.setPen(Qt.PenStyle.NoPen); c = QColor(acc); c.setAlpha(18); p.setBrush(c)
    p.drawEllipse(QRectF(W - 250, -150, 360, 360))
    rtl = LANG == "ar"
    ico = QPixmap(asset("profolio.png"))
    ix = W - 40 - 190 if rtl else 40
    if not ico.isNull():
        p.drawPixmap(QRectF(ix, 70, 190, 190), ico, QRectF(ico.rect()))
    tx = 30 if rtl else 40 + 190 + 32
    tw = W - 40 - 190 - 32 - 30
    al = Qt.AlignmentFlag.AlignRight if rtl else Qt.AlignmentFlag.AlignLeft
    f = QFont(cget("ui_font")); f.setPixelSize(50); f.setBold(True); p.setFont(f); p.setPen(QColor("#1f2328"))
    p.drawText(QRectF(tx, 100, tw, 70), al | Qt.AlignmentFlag.AlignVCenter, APP)
    p.fillRect(QRectF(tx if not rtl else tx + tw - 56, 176, 56, 4), acc)
    f2 = QFont(cget("ui_font")); f2.setPixelSize(17); p.setFont(f2); p.setPen(QColor("#555d68"))
    p.drawText(QRectF(tx, 192, tw, 50), al | Qt.TextFlag.TextWordWrap, (("مساء الخير — " if time.localtime().tm_hour >= 12 else "صباح الخير — ") if LANG == "ar" else ("Good evening — " if time.localtime().tm_hour >= 12 else "Good morning — ")) + tr("View, edit and print PDF files"))
    f3 = QFont(cget("ui_font")); f3.setPixelSize(13); p.setFont(f3); p.setPen(QColor("#8b929c"))
    p.drawText(QRectF(24, H - 40, W - 48, 24), (Qt.AlignmentFlag.AlignRight if not rtl else Qt.AlignmentFlag.AlignLeft), f"v{VER}")
    p.end()
    return pm


class CommandPalette(QDialog):
    def __init__(self, win):
        super().__init__(win)
        self.setWindowFlags(Qt.WindowType.Dialog | Qt.WindowType.FramelessWindowHint)
        self.setAttribute(Qt.WidgetAttribute.WA_TranslucentBackground)
        self.setObjectName("palette"); self.win = win
        self.entries = win.collect_commands()
        lay = QVBoxLayout(self); lay.setContentsMargins(10, 10, 10, 10); lay.setSpacing(8)
        self.edit = QLineEdit(); self.edit.setPlaceholderText(tr("Type a command…")); lay.addWidget(self.edit)
        self.list = QListWidget(); self.list.setIconSize(QSize(18, 18)); lay.addWidget(self.list, 1)
        self.edit.textChanged.connect(self.refilter); self.edit.installEventFilter(self)
        self.list.itemActivated.connect(self.run)
        self.resize(600, 440)
        g = win.geometry(); self.move(g.x() + (g.width() - self.size().width()) // 2, g.y() + int(g.height() * 0.10))
        self.refilter(""); self.edit.setFocus()

    def refilter(self, text):
        toks = text.lower().split()
        res = []
        for e in self.entries:
            name = e[0].lower(); sc = 0
            for tk in toks:
                if tk not in name:
                    sc = None; break
                sc += name.find(tk)
            if sc is not None:
                res.append((sc + len(name) * 0.01, e))
        res.sort(key=lambda x: x[0])
        self.list.clear()
        for _, e in res[:25]:
            it = QListWidgetItem(); it.setData(Qt.ItemDataRole.UserRole, e[1]); self.list.addItem(it)
            w = QWidget(); h = QHBoxLayout(w); h.setContentsMargins(8, 5, 8, 5)
            ic = QLabel(); ic.setPixmap(e[2].pixmap(18, 18) if not e[2].isNull() else QPixmap()); ic.setFixedWidth(22)
            nm = QLabel(e[0]); sc_ = QLabel(e[3]); sc_.setStyleSheet("color:gray;")
            h.addWidget(ic); h.addWidget(nm, 1); h.addWidget(sc_)
            it.setSizeHint(QSize(0, 36)); self.list.setItemWidget(it, w)
        if self.list.count():
            self.list.setCurrentRow(0)
        else:
            it = QListWidgetItem(tr("No matching command")); it.setFlags(Qt.ItemFlag.NoItemFlags); self.list.addItem(it)

    def eventFilter(self, o, e):
        if o is self.edit and e.type() == QEvent.Type.KeyPress:
            k = e.key()
            if k in (Qt.Key.Key_Down, Qt.Key.Key_Up):
                r = self.list.currentRow() + (1 if k == Qt.Key.Key_Down else -1)
                self.list.setCurrentRow(max(0, min(self.list.count() - 1, r))); return True
            if k in (Qt.Key.Key_Return, Qt.Key.Key_Enter):
                if self.list.currentItem():
                    self.run(self.list.currentItem())
                return True
        return super().eventFilter(o, e)

    def run(self, item):
        fn = item.data(Qt.ItemDataRole.UserRole)
        if fn:
            self.accept(); QTimer.singleShot(0, fn)


# ───────────────────────── main window ─────────────────────────


class BottomGlassDock(QFrame):
    """Floating bottom pill for page info, quick rotate, zoom, and Light/Dark/Sepia reading modes."""
    def __init__(self, win):
        super().__init__(win)
        self.win = win
        self.setObjectName("bottom_dock")

        lay = QHBoxLayout(self)
        lay.setContentsMargins(10, 6, 10, 6)
        lay.setSpacing(4)

        self.lbl_page = QLabel("Page 0 / 0"); self.lbl_page.setObjectName("pg")
        lay.addWidget(self.lbl_page)
        self._icon_btns = []
        for ic, tip, fn in [
            ("rotl", "Rotate Left", lambda: win.rotate(-90)),
            ("rotr", "Rotate Right", lambda: win.rotate(90)),
            ("zoomout", "Zoom Out", lambda: win.zoom_by(0.85)),
            ("zoomin", "Zoom In", lambda: win.zoom_by(1.18)),
        ]:
            b = QToolButton(); b.setAutoRaise(True); b.setIconSize(QSize(18, 18))
            b.setToolTip(tr(tip)); b.clicked.connect(fn); lay.addWidget(b); self._icon_btns.append((b, ic))

        sep = QFrame(); sep.setFixedSize(1, 18); sep.setStyleSheet("background: rgba(128,128,128,0.35); border:0;")
        lay.addWidget(sep)

        self.segs = []
        self.ind = QFrame(self); self.ind.setObjectName("seg_ind"); self.ind.hide(); self._ind_anim = None
        for mode_lbl, theme_val, sepia_val in [("Light", "Light", False), ("Dark", "Dark", False), ("Sepia", "Light", True)]:
            b = QToolButton(); b.setObjectName("seg"); b.setText(tr(mode_lbl)); b.setCursor(Qt.CursorShape.PointingHandCursor)
            b.clicked.connect(lambda _=False, th=theme_val, sp=sepia_val: self.set_reading_mode(th, sp))
            lay.addWidget(b); self.segs.append((b, theme_val, sepia_val))
        self.refresh_look()
        self.adjustSize()

    def refresh_look(self):
        col = ui_accent()
        for b, ic in self._icon_btns:
            b.setIcon(make_icon(ic, QApplication.palette().color(QPalette.ColorRole.WindowText), 40, accent=col))
        sepia = str(CFG.value("sepia_mode", False)).lower() in ("true", "1"); eff = "Dark" if IS_DARK else "Light"
        for b, th, sp in self.segs:
            on = (th == eff and sp == sepia)
            b.setProperty("active", on); b.style().unpolish(b); b.style().polish(b)
            if on:
                self._active_btn = b
        QTimer.singleShot(0, self._place_ind)

    def set_compact(self, c):
        if c == getattr(self, "_compact", None):
            return
        self._compact = c
        for b, _ in self._icon_btns[:2]: b.setVisible(not c)
        for b, _, _ in self.segs: b.setVisible(not c)
        if c: self.ind.hide()
        else: self.refresh_look()
        self.adjustSize()

    def resizeEvent(self, e):
        super().resizeEvent(e)
        self._place_ind(False)

    def _place_ind(self, animate=True):
        b = getattr(self, "_active_btn", None)
        if b is None or not b.isVisible() and not self.isVisible():
            return
        r = b.geometry()
        self.ind.lower()
        if not self.ind.isVisible():
            self.ind.setGeometry(r); self.ind.show(); return
        if self._ind_anim is not None:
            self._ind_anim.stop()
        d = anim_ms()
        if animate and d and self.ind.geometry() != r:
            an = QPropertyAnimation(self.ind, b"geometry", self); an.setDuration(d); an.setEndValue(r)
            an.setEasingCurve(QEasingCurve.Type.OutCubic); self._ind_anim = an; an.start()
        else:
            self.ind.setGeometry(r)

    def set_reading_mode(self, theme_val, sepia_val):
        CFG.setValue("theme", theme_val)
        CFG.setValue("sepia_mode", sepia_val)
        for i in range(self.win.tabs.count()):
            self.win.tabs.widget(i).view.night = (theme_val == "Dark")
        self.win._did_relayout = False
        self.win.apply_settings()
        if not self.win._did_relayout:
            for i in range(self.win.tabs.count()):
                self.win.tabs.widget(i).view.relayout()
        self.refresh_look(); self.adjustSize()


def enable_luxury_glass(win, enabled=True, dark=False):
    try:
        import ctypes
        hwnd = int(win.winId())
        # Windows 11 DWMWA_SYSTEMBACKDROP_TYPE (38): 3 = Acrylic Glass, 2 = Mica, 1 = None
        backdrop = ctypes.c_int(3 if enabled else 1)
        ctypes.windll.dwmapi.DwmSetWindowAttribute(hwnd, 38, ctypes.byref(backdrop), ctypes.sizeof(backdrop))
        dark_val = ctypes.c_int(1 if dark else 0)
        ctypes.windll.dwmapi.DwmSetWindowAttribute(hwnd, 20, ctypes.byref(dark_val), ctypes.sizeof(dark_val))
    except Exception:
        pass

class MainWindow(QMainWindow):
    def paintEvent(self, e):
        super().paintEvent(e)
        if not cget("ambient_glow") or not (cget("glass_ui") or cget("luxury_glass")):
            return
        W, H = QWidget.width(self), QWidget.height(self)    # self.width / self.height are spin boxes in this class
        key = (W, H, IS_DARK, str(cget("accent")))
        if getattr(self, "_glow_key", None) != key:
            pm = QPixmap(max(W, 1), max(H, 1)); pm.fill(Qt.GlobalColor.transparent)
            p = QPainter(pm); p.setRenderHint(QPainter.RenderHint.Antialiasing)
            a = QColor(cget("accent")); k = 0.34 if IS_DARK else 0.16
            for (cx, cy, rad, col, al_) in ((0.06, 0.0, 0.42, a, k), (0.92, 0.04, 0.34, QColor("#4F8CFF"), k * 0.7)):
                g = QRadialGradient(W * cx, H * cy, W * rad)
                c1 = QColor(col); c1.setAlphaF(al_); c0 = QColor(col); c0.setAlphaF(0.0)
                g.setColorAt(0, c1); g.setColorAt(1, c0); p.fillRect(pm.rect(), g)
            p.end(); self._glow_pm, self._glow_key = pm, key
        QPainter(self).drawPixmap(0, 0, self._glow_pm)

    def __init__(self):
        super().__init__()
        self.cfg = QSettings("ProFolio", "ProFolio")
        self.setWindowTitle(f"{app_name()} {VER}"); self.resize(1280, 820); self.setMinimumSize(420, 320); self.setAcceptDrops(True)
        self.tabs = DocTabs(self); self.tabs.setTabsClosable(True); self.tabs.setMovable(True)
        self.tabs.tabCloseRequested.connect(self.close_tab)
        self.tabs.currentChanged.connect(self.tab_changed)
        if mica_on():
            pass # disabled translucent conflict
        self.newbtn = NewDocButton(self); self.tabs.setCornerWidget(self.newbtn, Qt.Corner.TopLeftCorner)
        self.welcome = WelcomePage(self)
        self.stack = QStackedWidget(); self.stack.addWidget(self.welcome); self.stack.addWidget(self.tabs)
        self.setCentralWidget(self.stack)
        self.sel = None; self.tsel = None; self.menu_icons = []
        self.auto = QTimer(self); self.auto.timeout.connect(self.autosave)
        self.tool, self.color, self.color_set = "hand", QColor(cget("color")), False
        self._pos = None
        self.sc_reg = {}
        self.build_ui()
        hb = QToolButton(); hb.setObjectName("home_btn"); hb.setText("  " + tr("Home")); hb.setAutoRaise(True)
        hb.setToolButtonStyle(Qt.ToolButtonStyle.ToolButtonTextBesideIcon); hb.setIconSize(QSize(18, 18))
        hb.setToolTip(tr("Home (Ctrl+Shift+H)")); hb.setCursor(Qt.CursorShape.PointingHandCursor); hb.clicked.connect(self.go_home)
        self.home_btn = hb; self.menuBar().setCornerWidget(hb, Qt.Corner.TopLeftCorner); self._refresh_home_btn()
        self.theme_timer = QTimer(self, interval=300000, timeout=self._theme_tick); self.theme_timer.start()
        self._fill_acts = {}
        for bar_ in (self.tb_main, self.tb_tools, self.tb_opts):
            sp = QWidget(); sp.setSizePolicy(QSizePolicy.Policy.Expanding, QSizePolicy.Policy.Preferred)
            act_ = bar_.addWidget(sp); act_.setVisible(False); self._fill_acts[bar_.objectName()] = act_
            bar_.setContextMenuPolicy(Qt.ContextMenuPolicy.CustomContextMenu)
            bar_.customContextMenuRequested.connect(lambda pos, b_=bar_: self._bar_menu(b_, pos))
        self.apply_settings()
        self._default_bars = self.saveState()
        st_ = str(CFG.value("bars_state", "") or "")
        if st_:
            self.restoreState(QByteArray.fromBase64(st_.encode("ascii")))
        self.apply_settings()
        self.status_page = QLabel(" ")
        self.statusBar().addPermanentWidget(self.status_page)
        self.night.setChecked(cget("night"))
        self.width.setValue(cget("width")); self.fsize.setValue(cget("fsize")); self.paint_color()
        unified_menu = QMenu(self)
        for act in self.menuBar().actions():
            if act.menu():
                unified_menu.addMenu(act.menu())


        # Create Floating Bottom Glass Dock
        self.bottom_dock = BottomGlassDock(self)
        self.bottom_dock.adjustSize()
        self.bottom_dock.move((self.size().width() - self.bottom_dock.width()) // 2, self.size().height() - self.bottom_dock.height() - 18)
        self.bottom_dock.show()
        self.bottom_dock.raise_()
        self.statusBar().hide()
        self.pick_default_tool()
        self.update_stack()

    def pick_default_tool(self):
        k = "pointer" if cget("default_tool") == "Pointer" else "hand"
        self.tool_actions[k].setChecked(True); self.set_tool(k)

    def refresh_title(self):
        t = self.tab
        name = (os.path.basename(t.path) if t.path else "Untitled") + " - " if t else ""
        self.setWindowTitle(f"{name}{app_name()} {VER}")

    def go_home(self):
        """Show the start page without closing any open document. Press again to go back to the document."""
        if self.stack.currentWidget() is self.welcome and self.tabs.count():
            self.stack.setCurrentWidget(self.tabs); self.tab_changed(); return
        self.welcome.refresh(); self.stack.setCurrentWidget(self.welcome); self.setWindowTitle(f"{app_name()} {VER}")

    def _refresh_home_btn(self):
        hb = getattr(self, "home_btn", None)
        if hb is not None:
            hb.setIcon(make_icon("home", QApplication.palette().color(QPalette.ColorRole.WindowText), 40, accent=ui_accent()))

    def update_stack(self):
        show = self.tabs.count() == 0 and cget("show_welcome")
        self.stack.setCurrentWidget(self.welcome if show else self.tabs)
        if show:
            self.welcome.refresh(); self.setWindowTitle(f"{app_name()} {VER}")

    @property
    def tab(self):
        return self.tabs.currentWidget()

    def act(self, menu, text, fn, key=None, checkable=False):
        a = QAction(text, self, checkable=checkable)
        if text in MENU_ICONS:
            self.menu_icons.append((a, MENU_ICONS[text]))
        self.sc_reg[text] = (a, key or "")
        ov = sc_overrides(); k = ov[text] if text in ov else key
        if k:
            a.setShortcut(QKeySequence(k))
        a.triggered.connect(lambda *_: fn())
        menu.addAction(a)
        return a

    def need(self):
        if not self.tab:
            QMessageBox.information(self, APP, "Open a PDF first.")
            return None
        return self.tab

    def build_ui(self):
        mb = self.menuBar()
        m = mb.addMenu("&File")
        self.act(m, "Home", self.go_home, "Ctrl+Shift+H")
        m.addSeparator()
        self.act(m, "New document", self.new_blank, "Ctrl+N")
        self.act(m, "Open…", self.open_dialog, "Ctrl+O")
        self.recent = m.addMenu("Open recent")
        self.act(m, "Save", self.save, "Ctrl+S")
        self.act(m, "Save as…", self.save_as, "Ctrl+Shift+S")
        m.addSeparator()
        self.act(m, "Print…", self.print_doc, "Ctrl+P")
        m.addSeparator()
        self.act(m, "Merge PDFs…", self.merge)
        self.act(m, "Split PDF…", self.split)
        self.act(m, "Images to PDF…", self.images_to_pdf)
        self.act(m, "Export pages as images…", self.export_images)
        self.act(m, "Extract text to .txt…", self.extract_text)
        self.act(m, "Export tables to Excel (CSV)…", self.export_tables_csv)
        self.act(m, "Document properties…", self.properties)
        m.addSeparator()
        self.act(m, "Close tab", lambda: self.close_tab(self.tabs.currentIndex()), "Ctrl+W")
        self.act(m, "Exit", self.close, "Alt+F4")

        m = mb.addMenu("&Edit")
        self.act(m, "Undo", lambda: self.tab and self.tab.do_undo(), "Ctrl+Z")
        self.act(m, "Redo", lambda: self.tab and self.tab.do_redo(), "Ctrl+Y")
        m.addSeparator()
        self.act(m, "Find…", lambda: self.search_box.setFocus(), "Ctrl+F")
        self.act(m, "Find next", lambda: self.tab and self.tab.find(self.search_box.text(), 1), "F3")
        self.act(m, "Find previous", lambda: self.tab and self.tab.find(self.search_box.text(), -1), "Shift+F3")
        m.addSeparator()
        self.act(m, "Copy selected text", self.sel_copy, "Ctrl+C")
        self.act(m, "Command palette…", self.open_palette, "Ctrl+K")

        m = mb.addMenu("&View")
        self.act(m, "Zoom in", lambda: self.zoom_by(1 + cget("zoom_step") / 100), "Ctrl+=")
        self.act(m, "Zoom out", lambda: self.zoom_by(1 / (1 + cget("zoom_step") / 100)), "Ctrl+-")
        self.act(m, "Fit width", lambda: self.tab and self.tab.view.fit("width"), "Ctrl+1")
        self.act(m, "Fit page", lambda: self.tab and self.tab.view.fit("page"), "Ctrl+0")
        self.act(m, "Actual size (100%)", lambda: self.set_zoom(1.0), "Ctrl+2")
        m.addSeparator()
        self.dark = self.act(m, "Dark interface", self.toggle_dark, checkable=True)
        self.night = self.act(m, "Night mode for pages", self.toggle_night, checkable=True)
        self.act(m, "Full screen", self.toggle_full, "F11")
        self.act(m, "Show/hide sidebar", lambda: self.tab and self.tab.side.setVisible(not self.tab.side.isVisible()), "F4")
        self.act(m, "Next page", lambda: self.scroll_page(1), "Shift+Down")
        self.act(m, "Previous page", lambda: self.scroll_page(-1), "Shift+Up")

        m = mb.addMenu("&Pages")
        self.act(m, "Rotate right", lambda: self.rotate(90), "Ctrl+Shift+Plus")
        self.act(m, "Rotate left", lambda: self.rotate(-90), "Ctrl+Shift+-")
        self.act(m, "Delete selected pages", self.delete_pages, "Ctrl+Shift+Del")
        self.act(m, "Insert blank page after", self.insert_blank)
        self.act(m, "Duplicate pages", self.duplicate_pages)
        self.act(m, "Extract pages to new PDF…", self.extract_pages)
        self.act(m, "Insert pages from another PDF…", self.insert_from)
        self.act(m, "Crop pages…", self.crop_pages)
        m.addSeparator()
        self.act(m, "Add page numbers / header / footer…", self.header_footer)
        self.act(m, "Add watermark…", self.watermark)
        self.act(m, "Add bookmark here…", self.add_bookmark)

        m = mb.addMenu("&Tools")
        self.act(m, "Fill form fields…", self.fill_form)
        self.act(m, "Redact text by search…", self.redact_search)
        self.act(m, "Apply redactions (permanent)", self.apply_redactions)
        self.act(m, "Flatten annotations && forms", self.flatten)
        self.act(m, "OCR (make scanned PDF searchable)…", self.ocr)
        m.addSeparator()
        self.act(m, "Compress / optimize (save copy)…", self.compress)
        self.act(m, "Protect with password (save copy)…", self.protect)
        self.act(m, "Remove password (save copy)…", self.unprotect)
        self.act(m, "Remove metadata", self.strip_meta)

        m = mb.addMenu("&Settings")
        self.act(m, "Preferences…", self.open_settings, "Ctrl+,")

        m = mb.addMenu("&Help")
        self.act(m, "About", lambda: QMessageBox.about(
            self, app_name(), f"<b>{app_name()}</b> {VER}<br>{tr('PDF viewer, editor and printer.')}<br>{tr('Built with PySide6 + PyMuPDF.')}"))

        # main toolbar
        self.icon_acts = []
        def ia(bar, name, text, fn):
            a = bar.addAction(text, fn); a.setToolTip(text); self.icon_acts.append((a, name)); return a
        tb = self.addToolBar("Main"); tb.setMovable(True); tb.setFloatable(False); tb.setObjectName("bar_main"); self.tb_main = tb
        ia(tb, "open", "Open", self.open_dialog); ia(tb, "save", "Save", self.save); ia(tb, "print", "Print", self.print_doc)
        tb.addSeparator()
        ia(tb, "undo", "Undo", lambda: self.tab and self.tab.do_undo()); ia(tb, "redo", "Redo", lambda: self.tab and self.tab.do_redo())
        tb.addSeparator()
        ia(tb, "zoomout", "Zoom out", lambda: self.zoom_by(1 / (1 + cget("zoom_step") / 100))); ia(tb, "zoomin", "Zoom in", lambda: self.zoom_by(1 + cget("zoom_step") / 100))
        self.zoombox = QComboBox(editable=True)
        self.zoombox.addItems(["50%", "75%", "100%", "125%", "150%", "200%", "300%"]); self.zoombox.setCurrentText("100%")
        self.zoombox.setFixedWidth(80)
        self.zoombox.lineEdit().returnPressed.connect(self.zoom_typed)
        self.zoombox.activated.connect(lambda *_: self.zoom_typed())
        tb.addWidget(self.zoombox)
        ia(tb, "fitw", "Fit width", lambda: self.tab and self.tab.view.fit("width"))
        ia(tb, "fitp", "Fit page", lambda: self.tab and self.tab.view.fit("page"))
        tb.addSeparator()
        self.pagebox = QSpinBox(); self.pagebox.setMinimum(1); self.pagebox.setKeyboardTracking(False)
        self.pagebox.valueChanged.connect(lambda v: self.tab and self.tab.view.current_page() != v - 1
                                          and self.tab.view.goto(v - 1))
        tb.addWidget(self.pagebox)
        self.pagecount = QLabel(" / 0 ")
        tb.addWidget(self.pagecount)
        tb.addSeparator()
        self.search_box = QLineEdit(placeholderText="Search…"); self.search_box.setMaximumWidth(200)
        self.search_box.returnPressed.connect(lambda: self.tab and self.tab.find(self.search_box.text(), 0))
        tb.addWidget(self.search_box)
        ia(tb, "up", "Previous match", lambda: self.tab and self.tab.find(self.search_box.text(), -1))
        ia(tb, "down", "Next match", lambda: self.tab and self.tab.find(self.search_box.text(), 1))
        tb.addSeparator()
        ia(tb, "settings", "Settings", self.open_settings)

        # options toolbar (color / width / font size)
        self.addToolBarBreak()
        to = self.addToolBar("Options"); to.setMovable(True); to.setFloatable(False); to.setObjectName("bar_opts"); self.tb_opts = to
        self.colorbtn = QPushButton("Color"); self.colorbtn.clicked.connect(self.pick_color); self.paint_color()
        to.addWidget(self.colorbtn)
        to.addWidget(QLabel("  Width "))
        self.width = QSpinBox(); self.width.setRange(1, 30); self.width.setValue(2); to.addWidget(self.width)
        to.addWidget(QLabel("  Font size "))
        self.fsize = QSpinBox(); self.fsize.setRange(5, 200); self.fsize.setValue(14); to.addWidget(self.fsize)

        # tools toolbar (left side by default)
        tt = QToolBar("Tools"); tt.setMovable(True); tt.setFloatable(False); tt.setObjectName("bar_tools"); self.tb_tools = tt
        grp = QActionGroup(self)
        self.tool_actions = {}
        for key, label in TOOLS:
            a = QAction(label, self, checkable=True); a.setActionGroup(grp); a.setToolTip(label)
            a.triggered.connect(lambda _=False, k=key: self.set_tool(k))
            tt.addAction(a); self.icon_acts.append((a, key)); self.tool_actions[key] = a
        self.refresh_recent()

    # ---- state helpers ----
    def tab_changed(self):
        self.tsel = None
        self.update_stack(); self.sel = None
        t = self.tab
        if t:
            t.view.set_tool(self.tool)
            t.view.dbl.connect(self.edit_annot_at, Qt.ConnectionType.UniqueConnection)
            t.view.delkey.connect(self.delete_selected, Qt.ConnectionType.UniqueConnection)
            t.view.pageChanged.connect(self.page_changed, Qt.ConnectionType.UniqueConnection)
            t.view.area.connect(self.on_area, Qt.ConnectionType.UniqueConnection)
            self.page_changed(t.view.current_page())
            self.setWindowTitle(f"{os.path.basename(t.path) if t.path else 'Untitled'} - {app_name()} {VER}")
            self.zoom_changed(t.view.zoom)

    def resizeEvent(self, e):
        super().resizeEvent(e)
        if hasattr(self, "bottom_dock"):
            self.bottom_dock.set_compact(self.size().width() < 760)
            self.bottom_dock.adjustSize()
            self.bottom_dock.move((self.size().width() - self.bottom_dock.width()) // 2, self.size().height() - self.bottom_dock.height() - 14)
            self.bottom_dock.raise_()

    def page_changed(self, n):
        t = self.tab
        if not t:
            return
        self.pagebox.blockSignals(True)
        self.pagebox.setMaximum(max(1, len(t.doc))); self.pagebox.setValue(n + 1)
        self.pagebox.blockSignals(False)
        self.pagecount.setText(f" / {len(t.doc)} ")
        self.status_page.setText(f"  {n + 1} / {len(t.doc)}   |   {int(t.view.zoom * 100)}%  ")
        if hasattr(self, "bottom_dock"):
            self.bottom_dock.lbl_page.setText(f"Page {n + 1} / {len(t.doc)}  ·  {int(t.view.zoom * 100)}%")
            self.bottom_dock.adjustSize()
            self.bottom_dock.move((self.size().width() - self.bottom_dock.width()) // 2, self.size().height() - self.bottom_dock.height() - 14)

    def zoom_changed(self, z):
        self.zoombox.setCurrentText(f"{int(z * 100)}%"); self._last_zoom = z

    def default_zoom(self, t):
        m = cget("default_zoom"); t.side.setVisible(cget("sidebar"))
        if m == "Fit width": t.view.fit("width")
        elif m == "Fit page": t.view.fit("page")
        elif m == "100%": t.view.set_zoom(1.0)
        else: t.view.set_zoom(float(CFG.value("last_zoom", 1.0)))
        self.zoom_changed(t.view.zoom)

    def scroll_page(self, d):
        """Jump a whole page down (d=1) or up (d=-1); in two-page layout it moves by a full row."""
        t = self.tab
        if not (t and len(t.doc)):
            return
        step = 2 if cget("layout") == "Two pages" else 1
        v = t.view; n = max(0, min(len(t.doc) - 1, v.current_page() + d * step))
        if n != v.current_page():
            v.goto(n)

    def zoom_by(self, k):
        if self.tab:
            self.set_zoom(self.tab.view.zoom * k)

    def set_zoom(self, z):
        if self.tab:
            self.tab.view.set_zoom(z); self.zoom_changed(self.tab.view.zoom)

    def zoom_typed(self):
        try:
            self.set_zoom(float(self.zoombox.currentText().strip("% ")) / 100)
        except ValueError:
            pass

    def set_tool(self, k):
        self.tool = k
        self.sel_clear()
        for i in range(self.tabs.count()):
            self.tabs.widget(i).view.set_tool(k)
        self.sel = None
        hints = {"pointer": "Click an annotation to select it · Delete removes it · double-click edits a note", "highlight": "Drag over text to highlight", "edit": "Click a line of text to edit it",
                 "stamp": "Click or drag to place a stamp", "redact": "Drag to mark an area, then Tools ▸ Apply redactions",
                 "eraser": "Click an annotation to delete it", "select": "Drag over text to select it, then use the floating toolbar"}
        self.statusBar().showMessage(hints.get(k, ""))

    def pick_color(self):
        c = QColorDialog.getColor(self.color, self)
        if c.isValid():
            self.color, self.color_set = c, True; self.paint_color()

    def paint_color(self):
        self.colorbtn.setStyleSheet(f"background:{self.color.name()};color:{'#000' if self.color.lightness() > 128 else '#fff'}")

    def set_bar_val(self, key, name, val):
        m = bar_px_map(key); m[name] = int(val); CFG.setValue(key, json.dumps(m)); self.apply_bar_look()

    def reset_bar(self, name):
        for key in ("bar_px", "bar_w", "bar_a"):
            m = bar_px_map(key); m.pop(name, None); CFG.setValue(key, json.dumps(m))
        self.apply_settings()

    def reset_bar_layout(self):
        """Back to the default positions, sizes and transparency of every bar."""
        for key in ("bar_px", "bar_w", "bar_a"):
            CFG.setValue(key, "{}")
        CFG.setValue("bars_state", "")
        if getattr(self, "_default_bars", None):
            self.restoreState(self._default_bars)
        self.apply_settings()

    def apply_bar_look(self):
        wm, am, hm = bar_px_map("bar_w"), bar_px_map("bar_a"), bar_px_map("bar_px")
        for bar in (self.tb_main, self.tb_tools, self.tb_opts):
            n = bar.objectName(); w = int(wm.get(n, 0)); a = int(am.get(n, 0))
            if n in hm:
                bar.setIconSize(QSize(int(hm[n]), int(hm[n])))
            bar.setMinimumWidth(w if w > 0 else 0); bar.setMaximumWidth(w if w > 0 else 16777215)
            sp = self._fill_acts.get(n)
            if sp is not None:
                sp.setVisible(w == -1)
            bar.setProperty("balpha", str(int(round(a / 5.0) * 5)) if a else "")
            bar.style().unpolish(bar); bar.style().polish(bar); bar.updateGeometry()

    def _bar_menu(self, bar, pos):
        pop = BarPopup(self, bar); pop.adjustSize(); pop.move(bar.mapToGlobal(pos)); pop.show()

    def fit_bar_rows(self):
        return          # bars are now positioned by the user (drag the handle); nothing to auto-arrange
        """If the (enlarged) tools bar no longer fits beside the color/width bar, put that bar on its own row."""
        if cget("tools_pos") != "Top" or not self.tb_opts.isVisible():
            if getattr(self, "_opts_own_row", False):
                self.removeToolBarBreak(self.tb_opts); self._opts_own_row = False
            return
        need = self.tb_tools.sizeHint().width() > QWidget.width(self) - self.tb_opts.sizeHint().width() - 8
        if need != getattr(self, "_opts_own_row", False):
            self.insertToolBarBreak(self.tb_opts) if need else self.removeToolBarBreak(self.tb_opts)
            self._opts_own_row = need

    def _theme_tick(self):
        if str(cget("theme")).startswith("Auto") and schedule_dark() != IS_DARK:
            self.apply_settings()

    def toggle_dark(self):
        CFG.setValue("theme", "Dark" if self.dark.isChecked() else "Light"); self.apply_settings()

    def toggle_night(self):
        for i in range(self.tabs.count()):
            v = self.tabs.widget(i).view; v.night = self.night.isChecked(); v.relayout()

    def toggle_full(self):
        self.showNormal() if self.isFullScreen() else self.showFullScreen()

    # ---- settings ----
    # ---- pages between documents (drag & drop) ----
    def find_tab(self, uid):
        for i in range(self.tabs.count()):
            t = self.tabs.widget(i)
            if getattr(t, "uid", None) == uid:
                return t
        return None

    def new_blank(self):
        t = DocTab(self, fitz.open(), "", "")
        self.tabs.addTab(t, "Untitled.pdf"); self.tabs.setCurrentWidget(t); self.default_zoom(t)
        self.statusBar().showMessage("Drag pages here from another document", 5000)
        return t

    def new_doc_from_pages(self, uid, pages, move=False):
        t = self.new_blank()
        self.transfer_pages(uid, pages, t, 0, move)

    def insert_file_pages(self, dst, path, at):
        try:
            src = fitz.open(path); n = len(src)
            dst.edit(lambda: dst.doc.insert_pdf(src, start_at=at))
            self.statusBar().showMessage(f"Inserted {n} page(s)", 4000)
        except Exception as e:
            QMessageBox.warning(self, APP, str(e))

    def insert_pdf_bytes(self, dst, data, at):
        try:
            src = fitz.open("pdf", data); n = len(src)
            at = max(0, min(at, len(dst.doc)))
            dst.edit(lambda: dst.doc.insert_pdf(src, start_at=at))
            self.statusBar().showMessage(f"Copied {n} page(s)", 4000)
            return True
        except Exception as e:
            QMessageBox.warning(self, APP, str(e)); return False

    def drop_pages(self, md, dst, at, move=False, dup=False):
        """Pages dropped from this window -> transfer_pages. From another ProFolio window -> insert a copy. Returns True if it came from another window."""
        d = json.loads(bytes(md.data(PAGES_MIME)).decode("utf-8"))
        if self.find_tab(d["uid"]) is not None:
            self.transfer_pages(d["uid"], d["pages"], dst, at, move, dup); return False
        data = bytes(md.data(PDF_MIME)) if md.hasFormat(PDF_MIME) else b""
        if data and dst is not None:
            self.insert_pdf_bytes(dst, data, at); return True
        return False

    def transfer_pages(self, uid, pages, dst, at, move=False, dup=False):
        src = self.find_tab(uid)
        if src is None or dst is None:
            return
        pages = sorted(set(p for p in pages if 0 <= p < len(src.doc)))
        if not pages:
            return
        n, at = len(pages), max(0, min(at, len(dst.doc)))
        name = os.path.basename(dst.path) if dst.path else "Untitled.pdf"
        if src is dst:
            if dup:
                def f():
                    tmp = fitz.open("pdf", dst.doc.tobytes())
                    for k, pn in enumerate(pages):
                        dst.doc.insert_pdf(tmp, from_page=pn, to_page=pn, start_at=at + k)
                dst.edit(f); sel = list(range(at, at + n))
            else:
                order = [p for p in range(len(dst.doc)) if p not in pages]
                ins = at - sum(1 for p in pages if p < at)
                order[ins:ins] = pages
                if order == list(range(len(order))):
                    return
                dst.edit(lambda: dst.doc.select(order)); sel = list(range(ins, ins + n))
        else:
            if move and n >= len(src.doc):
                move = False
            def f():
                for k, pn in enumerate(pages):
                    dst.doc.insert_pdf(src.doc, from_page=pn, to_page=pn, start_at=at + k)
            dst.edit(f)
            if move:
                src.edit(lambda: src.doc.delete_pages(pages))
            sel = list(range(at, at + n))
            self.statusBar().showMessage(f"{'Moved' if move else 'Copied'} {n} page(s) to {name}", 4000)
        self.tabs.setCurrentWidget(dst)
        QTimer.singleShot(0, lambda: dst.select_rows(sel))

    def open_settings(self, page=None):
        SettingsDialog(self, page if isinstance(page, int) else None).exec()

    # ---- selection (floating toolbar) ----
    def sel_clear(self):
        self.tsel = None
        if self.tab:
            self.tab.view.clear_textsel()

    def sel_copy(self):
        if self.tsel:
            QApplication.clipboard().setText(self.tsel["text"])
            self.statusBar().showMessage(f"Copied {len(self.tsel['words'])} word(s)", 3000)
            self.sel_clear()

    def sel_markup(self, kind, note=None):
        t = self.tab
        if not (t and self.tsel):
            return
        page = t.doc[self.tsel["pn"]]; rects = [fitz.Rect(w[:4]) for w in self.tsel["words"]]
        hc = QColor(cget("hl_color"))
        c = (hc.redF(), hc.greenF(), hc.blueF()) if kind == "highlight" else (self.color.redF(), self.color.greenF(), self.color.blueF())

        def f():
            a = {"highlight": page.add_highlight_annot, "underline": page.add_underline_annot,
                 "strike": page.add_strikeout_annot}[kind](quads=rects)
            a.set_colors(stroke=c)
            if kind == "highlight":
                a.set_opacity(cget("hl_opacity") / 100)
            self.meta(a)
            if note:
                a.set_info(content=note)
            a.update()
        self.sel_clear(); t.edit(f)

    def sel_note(self):
        if not self.tsel:
            return
        txt, ok = QInputDialog.getMultiLineText(self, "Note", "Note text:")
        if ok and txt:
            self.sel_markup("highlight", txt)

    def sel_search(self):
        if self.tsel and self.tab:
            text = self.tsel["text"][:120]; self.search_box.setText(text)
            self.sel_clear(); self.tab.find(text, 0)

    # ---- command palette (Ctrl+K) ----
    def collect_commands(self):
        import re as _re
        clean = lambda x: _re.sub(r"(?<!&)&(?=[^&\s])", "", x).replace("&&", "&")
        out = []

        def walk(menu, path):
            for a in menu.actions():
                if a.isSeparator() or not a.isEnabled():
                    continue
                sub = a.menu()
                if sub is not None:
                    walk(sub, path + clean(a.text()) + " › ")
                elif a.text().strip():
                    out.append((path + clean(a.text()), a.trigger, a.icon(), a.shortcut().toString()))
        for ma in self.menuBar().actions():
            if ma.menu() is not None:
                walk(ma.menu(), clean(ma.text()) + " › ")
        col = QApplication.palette().color(QPalette.ColorRole.WindowText)
        for k, label in TOOLS:
            out.append((f"{tr('Tool')} › {tr(label)}", lambda k=k: self.tool_actions[k].trigger(), make_icon(k, col, 48), ""))
        for i, (title, icon) in enumerate(SECTIONS):
            out.append((f"{tr('Settings')} › {tr(title)}", lambda i=i: self.open_settings(i), make_icon(icon, col, 48), ""))
        dark = IS_DARK
        out.append((tr("Switch to light theme" if dark else "Switch to dark theme"), self.dark.trigger, make_icon("moon", col, 48), ""))
        out.append((tr("Language: English" if LANG == "ar" else "Language: العربية"),
                    lambda: (CFG.setValue("language", "en" if LANG == "ar" else "ar"), self.apply_settings()), make_icon("globe", col, 48), ""))
        return out

    def open_palette(self):
        CommandPalette(self).exec()

    def refresh_icons(self):
        col = QColor(cget("accent")) if cget("icon_color") == "Accent" else QApplication.palette().color(QPalette.ColorRole.WindowText)
        for a, name in self.icon_acts:
            a.setIcon(make_icon(name, col))
        self.newbtn.setIcon(make_icon("add", col, 48)); self.newbtn.setIconSize(QSize(18, 18))
        for a, name in self.menu_icons:
            a.setIcon(make_icon(name, QApplication.palette().color(QPalette.ColorRole.WindowText), 48) if cget("menu_icons") else QIcon())

    def apply_settings(self):
        global TEXT_FONT
        app = QApplication.instance()
        _f = QFont(cget("ui_font"), cget("ui_size")); _c = app.font()
        if _c.family() != _f.family() or _c.pointSize() != _f.pointSize():
            app.setFont(_f)
        set_language(cget("language"))
        apply_theme(app, cget("theme"), QColor(cget("accent")), cget("rounded"), cget("density"), mica_on())
        self.dark.blockSignals(True); self.dark.setChecked(IS_DARK); self.dark.blockSignals(False)
        TEXT_FONT = FONTS.get(cget("text_font"), FONTS["Arial"])
        sz = cget("icon_size")
        for bar, key in ((self.tb_main, "main_style"), (self.tb_tools, "tools_style"), (self.tb_opts, "tools_style")):
            bar.setToolButtonStyle(STYLES[cget(key)]); bar.setIconSize(QSize(sz, sz))
        self.tb_main.setVisible(cget("show_main")); self.tb_opts.setVisible(cget("show_opts"))
        self.tb_tools.setVisible(cget("show_tools")); self.statusBar().setVisible(cget("show_status"))
        pos = cget("tools_pos")
        if pos != self._pos:
            if self._pos:
                self.removeToolBar(self.tb_tools)
            if pos == "Top":
                self.insertToolBarBreak(self.tb_opts); self.insertToolBar(self.tb_opts, self.tb_tools)
            else:
                self.addToolBar(Qt.ToolBarArea.LeftToolBarArea if pos == "Left" else Qt.ToolBarArea.RightToolBarArea, self.tb_tools)
            self._pos = pos
        self.tb_tools.setVisible(cget("show_tools"))
        hidden = set(filter(None, cget("hidden_tools").split(",")))
        for k, a in self.tool_actions.items():
            a.setVisible(k not in hidden)
        m = cget("autosave_min")
        self.auto.start(m * 60000) if m else self.auto.stop()
        self.refresh_icons(); self.paint_color()
        vsig = (str(cget("view_bg")), cget("gap"), str(cget("layout")), cget("page_border"), cget("page_shadow"),
                str(cget("render_quality")), cget("large_file_pages"), cget("sepia_mode"), cget("thumb"),
                str(cget("search_color")), IS_DARK, self.tabs.count())
        if vsig != getattr(self, "_vsig", None):
            self._vsig = vsig; self._did_relayout = True
            for i in range(self.tabs.count()):
                t = self.tabs.widget(i)
                t.view.setBackgroundBrush(view_bg_color()); t.view.relayout(); t.apply_thumb_size()
        self.refresh_recent()
        retranslate(self); self.update_stack()
        win11_style(self)
        lux = (bool(cget("luxury_glass")), IS_DARK)
        if lux != getattr(self, "_lux", None):
            enable_luxury_glass(self, lux[0], IS_DARK); self._lux = lux
        ic_px = {"Compact": 18, "Medium": 22, "Large": 28}.get(cget("toolbar_size"), 18)
        show_names = bool(cget("show_tool_names"))
        flat = cget("toolbar_mode") != "Floating Pill" or cget("bar_style") == "Flat"
        bpx = bar_px_map()
        QTimer.singleShot(0, self.apply_bar_look)
        bsig = (ic_px, show_names, flat, json.dumps(bpx, sort_keys=True), getattr(app, "_qss", ""))
        if bsig != getattr(self, "_bsig", None):
            self._bsig = bsig
            for tb_obj in self.findChildren(QToolBar):
                px_ = int(bpx.get(tb_obj.objectName(), ic_px)); tb_obj.setIconSize(QSize(px_, px_))
                tb_obj.setToolButtonStyle(Qt.ToolButtonStyle.ToolButtonTextBesideIcon if show_names else Qt.ToolButtonStyle.ToolButtonIconOnly)
                tb_obj.setStyleSheet(""); tb_obj.setProperty("flat", flat)
                tb_obj.style().unpolish(tb_obj); tb_obj.style().polish(tb_obj)
        QTimer.singleShot(0, self.fit_bar_rows); self._refresh_home_btn()
        if hasattr(self, "welcome") and self.stack.currentWidget() is self.welcome:
            self.welcome.restyle()
        if hasattr(self, "bottom_dock"):
            self.bottom_dock.refresh_look(); self.bottom_dock.adjustSize()
        self.refresh_title()

    def autosave(self):
        folder = os.path.join(_log_dir(), "backup")
        os.makedirs(folder, exist_ok=True); n = 0
        for i in range(self.tabs.count()):
            t = self.tabs.widget(i)
            if t.modified:
                name = (os.path.splitext(os.path.basename(t.path))[0] if t.path else f"Untitled{i + 1}") + ".bak.pdf"
                try:
                    with open(os.path.join(folder, name), "wb") as fh:
                        fh.write(t.doc.tobytes(garbage=1, deflate=True))
                    n += 1
                except Exception:
                    pass
        if n:
            self.statusBar().showMessage("Auto-saved backup", 3000)

    def meta(self, a):
        a.set_info(title=cget("author") or os.environ.get("USERNAME", ""))

    def redact_fill(self):
        c = QColor(cget("redact_color")); return (c.redF(), c.greenF(), c.blueF())

    # ---- open / save ----
    def refresh_recent(self):
        self.recent.clear()
        for p in self.cfg.value("recent", [], list)[:cget("recent_max")]:
            a = self.recent.addAction(p); a.triggered.connect(lambda _=False, q=p: self.open_path(q))

    def open_dialog(self):
        ps, _ = QFileDialog.getOpenFileNames(self, "Open", self.cfg.value("dir", ""),
                                             "Documents (*.pdf *.xps *.epub *.png *.jpg *.jpeg *.bmp *.tif *.tiff *.svg);;All (*.*)")
        for p in ps:
            self.open_path(p)

    def open_path(self, path):
        try:
            with open(path, "rb") as f:
                data = f.read()
            if path.lower().endswith(".pdf"):
                doc = fitz.open(stream=data, filetype="pdf")
            else:
                src = fitz.open(path)
                doc = fitz.open("pdf", src.convert_to_pdf()); path = os.path.splitext(path)[0] + ".pdf"
            pw = ""
            while doc.needs_pass:
                pw, ok = QInputDialog.getText(self, "Password required", "Enter password:", QLineEdit.EchoMode.Password)
                if not ok:
                    return
                doc.authenticate(pw)
            t = DocTab(self, doc, path, pw)
            self.tabs.addTab(t, os.path.basename(path)); self.tabs.setCurrentWidget(t)
            r = [p for p in self.cfg.value("recent", [], list) if p != path]
            self.cfg.setValue("recent", [path] + r[:14]); self.cfg.setValue("dir", os.path.dirname(path))
            self.refresh_recent(); t.view.night = self.night.isChecked(); self.default_zoom(t); self.restore_pos(t)
        except Exception as e:
            QMessageBox.critical(self, APP, f"Could not open file:\n{e}")

    def save(self):
        t = self.need()
        if t:
            self.save_as() if not t.path else self._write(t, t.path)

    def save_as(self):
        t = self.need()
        if not t:
            return
        if not len(t.doc):
            self.statusBar().showMessage("Nothing to save yet", 4000); return
        p, _ = QFileDialog.getSaveFileName(self, "Save as", t.path or "", "PDF (*.pdf)")
        if p:
            self._write(t, p)

    def _write(self, t, path):
        if not len(t.doc):
            self.statusBar().showMessage("Nothing to save yet", 4000); return
        try:
            data = t.doc.tobytes(garbage=3, deflate=True) if cget("save_optimize") else t.doc.tobytes()
            with open(path, "wb") as f:
                f.write(data)
            t.path = path; t.set_modified(False)
            self.statusBar().showMessage(f"Saved {path}", 4000)
        except Exception as e:
            QMessageBox.critical(self, APP, f"Save failed:\n{e}")

    def save_copy(self, t, title, **kw):
        p, _ = QFileDialog.getSaveFileName(self, title, "", "PDF (*.pdf)")
        if p:
            try:
                t.doc.save(p, **kw)
                self.statusBar().showMessage(f"Saved {p} ({os.path.getsize(p) // 1024} KB)", 6000)
            except Exception as e:
                QMessageBox.critical(self, APP, str(e))

    def _pos_map(self):
        try:
            d = json.loads(str(CFG.value("file_pos", "{}") or "{}"))
            return d if isinstance(d, dict) else {}
        except Exception:
            return {}

    def save_pos(self, t):
        try:
            if not (cget("remember_pos") and t.path and len(t.doc)):
                return
            d = self._pos_map(); d.pop(t.path, None)
            d[t.path] = [t.view.current_page(), round(t.view.zoom, 3)]
            while len(d) > 200:
                d.pop(next(iter(d)))
            CFG.setValue("file_pos", json.dumps(d))
        except Exception:
            pass

    def restore_pos(self, t):
        try:
            v = self._pos_map().get(t.path) if cget("remember_pos") and t.path else None
            if not v or int(v[0]) <= 0 and abs(float(v[1]) - t.view.zoom) < 0.01:
                return
            pg, z = int(v[0]), float(v[1])
            t.view.set_zoom(z); self.zoom_changed(t.view.zoom)
            def go_():
                if self.tabs.indexOf(t) >= 0 and 0 <= pg < len(t.doc):
                    t.view.goto(pg)
            QTimer.singleShot(80, go_)
        except Exception:
            pass

    def close_tab(self, i):
        t = self.tabs.widget(i)
        if t.modified:
            r = QMessageBox.question(self, APP, "Save changes?", QMessageBox.StandardButton.Save |
                                     QMessageBox.StandardButton.Discard | QMessageBox.StandardButton.Cancel)
            if r == QMessageBox.StandardButton.Cancel:
                return
            if r == QMessageBox.StandardButton.Save:
                self.tabs.setCurrentIndex(i); self.save()
                if t.modified:
                    return
        self.save_pos(t)
        self.tabs.removeTab(i)

    def showEvent(self, e):
        super().showEvent(e)
        win11_style(self)

    def closeEvent(self, e):
        try:
            CFG.setValue("bars_state", bytes(self.saveState().toBase64()).decode("ascii"))     # remember where the bars were dragged to
        except Exception:
            pass
        if cget("remember_geom"):
            self.cfg.setValue("geom", self.saveGeometry())
        if getattr(self, "_last_zoom", None):
            CFG.setValue("last_zoom", self._last_zoom)
        self.cfg.setValue("session", [self.tabs.widget(i).path for i in range(self.tabs.count()) if self.tabs.widget(i).path])
        while self.tabs.count():
            n = self.tabs.count(); self.close_tab(n - 1)
            if self.tabs.count() == n:
                e.ignore(); return
        shutil.rmtree(os.path.join(_log_dir(), "backup"), ignore_errors=True)

    def dragEnterEvent(self, e):
        if e.mimeData().hasUrls():
            e.acceptProposedAction()

    def dropEvent(self, e):
        for u in e.mimeData().urls():
            if u.isLocalFile():
                self.open_path(u.toLocalFile())

    # ---- print ----
    def print_doc(self):
        t = self.need()
        if t:
            PrintDialog(t, self).exec()

    # ---- annotation tools ----
    def on_area(self, pn, r, pts):
        t = self.tab
        if not t:
            return
        tool, doc, page = self.tool, t.doc, t.doc[pn]
        dm = page.derotation_matrix
        dr = fitz.Rect(r * dm).normalize()
        p0 = pts[0] * dm
        col = (self.color.redF(), self.color.greenF(), self.color.blueF())
        w, fs = self.width.value(), self.fsize.value()
        tiny = r.width < 6 and r.height < 6

        if tool == "pointer":
            if tiny:
                for l in page.get_links():
                    if fitz.Rect(l["from"]).contains(p0):
                        if l["kind"] == fitz.LINK_GOTO:
                            t.view.goto(l["page"]); return
                        if l["kind"] == fitz.LINK_URI:
                            QDesktopServices.openUrl(QUrl(l["uri"])); return
                a = next((a for a in page.annots() if a.rect.contains(p0)), None)
                if a:
                    self.sel = (pn, a.xref)
                    t.view.show_sel(pn, fitz.Rect(a.rect * page.rotation_matrix).normalize())
                    self.statusBar().showMessage(f"Selected: {a.type[1]} — press Delete to remove it, double-click to edit")
                else:
                    self.sel = None; t.view.show_sel(None, None)
            return
        if tool == "select":
            words = page.get_text("words", clip=r)
            if not words:
                t.view.clear_textsel()
            else:
                words.sort(key=lambda x: (round(x[3] / 4), x[0]))
                lines, line_words = {}, {}
                for x in words:
                    k = (x[5], x[6])
                    rr = lines.get(k); wr = fitz.Rect(x[:4])
                    lines[k] = wr if rr is None else rr | wr
                    line_words.setdefault(k, []).append(x)
                t.view.show_textsel(pn, list(lines.values()))
                sorted_txt = []
                for k in sorted(line_words.keys()):
                    lw = line_words[k]
                    is_rtl = bool(re.search(r"[\u0590-\u08FF]", " ".join(w[4] for w in lw)))
                    lw.sort(key=lambda w: -w[0] if is_rtl else w[0])
                    sorted_txt.append(" ".join(w[4] for w in lw))
                self.tsel = dict(pn=pn, words=words, text="\n".join(sorted_txt))
                if not cget("sel_toolbar"):
                    self.sel_copy()
        elif tool in ("highlight", "underline", "strike"):
            words = page.get_text("words", clip=r)
            if not words:
                self.statusBar().showMessage("No selectable text there (try OCR for scanned files)", 4000); return
            rects = [fitz.Rect(x[:4]) for x in words]
            hc = QColor(cget("hl_color")); c = col if (self.color_set or tool != "highlight") else (hc.redF(), hc.greenF(), hc.blueF())

            def f():
                a = {"highlight": page.add_highlight_annot, "underline": page.add_underline_annot,
                     "strike": page.add_strikeout_annot}[tool](quads=rects)
                a.set_colors(stroke=c)
                if tool == "highlight":
                    a.set_opacity(cget("hl_opacity") / 100)
                self.meta(a); a.update()
            t.edit(f, pages=[pn])
        elif tool == "note":
            txt, ok = QInputDialog.getMultiLineText(self, "Note", "Note text:")
            if ok and txt:
                def f():
                    a = page.add_text_annot(p0, txt); a.set_colors(stroke=(1, .85, 0)); self.meta(a); a.update()
                t.edit(f, pages=[pn])
        elif tool == "text":
            txt, ok = QInputDialog.getMultiLineText(self, "Add text", "Text (Arabic supported):")
            if ok and txt:
                box = dr if not tiny and dr.width > 20 else fitz.Rect(p0.x, p0.y, p0.x + 220, p0.y + fs * 3)
                t.edit(lambda: add_text(page, box, txt, fs, col), pages=[pn])
        elif tool == "ink":
            def f():
                a = page.add_ink_annot([[tuple(p * dm) for p in pts]])
                a.set_colors(stroke=col); a.set_border(width=w); self.meta(a); a.update()
            t.edit(f, pages=[pn])
        elif tool in ("rect", "ellipse"):
            if tiny:
                return
            def f():
                a = page.add_rect_annot(dr) if tool == "rect" else page.add_circle_annot(dr)
                a.set_colors(stroke=col); a.set_border(width=w); self.meta(a); a.update()
            t.edit(f, pages=[pn])
        elif tool in ("line", "arrow"):
            q0, q1 = pts[0] * dm, pts[-1] * dm
            def f():
                a = page.add_line_annot(q0, q1)
                a.set_colors(stroke=col); a.set_border(width=w)
                if tool == "arrow":
                    a.set_line_ends(fitz.PDF_ANNOT_LE_NONE, fitz.PDF_ANNOT_LE_OPEN_ARROW)
                self.meta(a); a.update()
            t.edit(f, pages=[pn])
        elif tool == "image":
            sg = cget("sig")
            if sg and os.path.exists(sg):
                fn = sg
            else:
                fn, _ = QFileDialog.getOpenFileName(self, "Image / signature", self.cfg.value("last_img", ""),
                                                    "Images (*.png *.jpg *.jpeg *.bmp)")
            if not fn:
                return
            self.cfg.setValue("last_img", fn)
            im = QImage(fn)
            box = dr if not tiny and dr.width > 10 else fitz.Rect(p0.x, p0.y, p0.x + 150, p0.y + 150 * im.height() / max(1, im.width()))
            t.edit(lambda: page.insert_image(box, filename=fn, keep_proportion=True), pages=[pn])
        elif tool == "stamp":
            name, ok = QInputDialog.getItem(self, "Stamp", "Stamp:", list(STAMPS), 0, False)
            if ok:
                box = dr if not tiny and dr.width > 40 else fitz.Rect(p0.x, p0.y, p0.x + 170, p0.y + 46)
                c = STAMPS[name]
                def f():
                    page.draw_rect(box, color=c, width=2.5, radius=0.15)
                    add_text(page, fitz.Rect(box.x0, box.y0 + box.height * .12, box.x1, box.y1), name,
                             min(30, box.height * .55), c, "center", True)
                t.edit(f, pages=[pn])
        elif tool == "edit":
            self.edit_text(t, page, pts[0])
        elif tool == "redact":
            if not tiny:
                t.edit(lambda: page.add_redact_annot(dr, fill=self.redact_fill()), pages=[pn])
        elif tool == "eraser":
            hit = next((a for a in page.annots() if a.rect.contains(p0)), None)
            if hit:
                xref = hit.xref
                t.edit(lambda: page.delete_annot(next(a for a in page.annots() if a.xref == xref)), pages=[pn])

    def delete_selected(self):
        t = self.tab
        if not (t and self.sel):
            return
        pn, xref = self.sel; self.sel = None
        t.edit(lambda: t.doc[pn].delete_annot(next(a for a in t.doc[pn].annots() if a.xref == xref)), pages=[pn])

    def edit_annot_at(self, pn, pt):
        t = self.tab
        page = t.doc[pn]; p0 = pt * page.derotation_matrix
        a = next((a for a in page.annots() if a.rect.contains(p0)), None)
        if not a:
            return
        xref = a.xref
        txt, ok = QInputDialog.getMultiLineText(self, "Edit note", "Note text:", a.info.get("content", ""))
        if ok:
            def f():
                an = next(x for x in page.annots() if x.xref == xref); an.set_info(content=txt); an.update()
            t.edit(f)

    def edit_text(self, t, page, pt):
        for b in page.get_text("dict")["blocks"]:
            for ln in b.get("lines", []):
                if fitz.Rect(ln["bbox"]).contains(pt):
                    old = "".join(s["text"] for s in ln["spans"])
                    sp = ln["spans"][0]
                    new, ok = QInputDialog.getText(self, "Edit text", "Text:", text=old)
                    if not ok or new == old:
                        return
                    bb = fitz.Rect(ln["bbox"])
                    c = sp["color"]
                    colr = (((c >> 16) & 255) / 255, ((c >> 8) & 255) / 255, (c & 255) / 255)
                    px = page.get_pixmap(clip=fitz.Rect(bb.x0 - 2, bb.y0 - 2, bb.x0, bb.y0), alpha=False)
                    bg = tuple(v / 255 for v in px.pixel(0, 0)[:3]) if px.width and px.height else (1, 1, 1)
                    box = fitz.Rect(bb.x0, bb.y0 - 1, bb.x1 if len(new) <= len(old) else page.rect.x1 - 20, bb.y1 + 2)
                    bold = bool(sp["flags"] & 16)

                    def f():
                        page.add_redact_annot(bb, fill=bg)
                        page.apply_redactions(images=fitz.PDF_REDACT_IMAGE_NONE)
                        add_text(page, box, new, sp["size"], colr, "left", bold)
                    t.edit(f)
                    return
        self.statusBar().showMessage("No text under the cursor", 3000)

    # ---- page operations ----
    def rotate(self, deg):
        t = self.need()
        if t:
            pgs = t.selected_pages()
            def f():
                for n in pgs:
                    p = t.doc[n]; p.set_rotation((p.rotation + deg) % 360)
            t.edit(f)

    def delete_pages(self):
        t = self.need()
        if t:
            pgs = t.selected_pages()
            if len(pgs) >= len(t.doc):
                QMessageBox.warning(self, APP, "Can't delete all pages."); return
            if not cget("confirm_delete") or QMessageBox.question(self, APP, f"Delete {len(pgs)} page(s)?") == QMessageBox.StandardButton.Yes:
                t.edit(lambda: t.doc.delete_pages(pgs))

    def insert_blank(self):
        t = self.need()
        if t:
            if not len(t.doc):
                t.edit(lambda: t.doc.new_page(-1, width=595, height=842)); return
            n = t.selected_pages()[-1]; r = t.doc[n].rect
            t.edit(lambda: t.doc.new_page(n + 1, width=r.width, height=r.height))

    def duplicate_pages(self):
        t = self.need()
        if t and len(t.doc):
            pgs = [p for p in t.selected_pages() if 0 <= p < len(t.doc)]
            if not pgs:
                return
            def f():
                for k, n in enumerate(pgs):
                    to = pgs[-1] + 1 + k
                    t.doc.fullcopy_page(n + k, -1 if to >= len(t.doc) else to)
            t.edit(f)

    def extract_pages(self):
        t = self.need()
        if t:
            pgs = t.selected_pages()
            p, _ = QFileDialog.getSaveFileName(self, "Save extracted pages", "", "PDF (*.pdf)")
            if p:
                nd = fitz.open()
                for n in pgs:
                    nd.insert_pdf(t.doc, from_page=n, to_page=n)
                nd.save(p); self.open_path(p)

    def insert_from(self):
        t = self.need()
        if not t:
            return
        p, _ = QFileDialog.getOpenFileName(self, "Insert pages from", "", "PDF (*.pdf)")
        if p:
            src = fitz.open(p); at = (t.selected_pages()[-1] + 1) if len(t.doc) else 0
            t.edit(lambda: t.doc.insert_pdf(src, start_at=at))

    def crop_pages(self):
        t = self.need()
        if not t:
            return
        m, ok = QInputDialog.getDouble(self, "Crop", "Trim margin from every side (points, 72 = 1 inch):", 20, 0, 400, 1)
        if ok:
            pgs = t.selected_pages()
            def f():
                for n in pgs:
                    p = t.doc[n]; r = p.rect
                    p.set_cropbox(fitz.Rect(r.x0 + m, r.y0 + m, r.x1 - m, r.y1 - m) * p.derotation_matrix)
            t.edit(f)

    def header_footer(self):
        t = self.need()
        if not t:
            return
        d = QDialog(self); d.setWindowTitle("Header / footer / page numbers")
        f = QFormLayout(d)
        txt = QLineEdit("Page {n} of {total}"); pos = mcombo(["Footer center", "Footer right", "Footer left", "Header center", "Header right", "Header left"])
        size = QSpinBox(); size.setRange(6, 36); size.setValue(10)
        rng = QLineEdit(); rng.setPlaceholderText("all pages (or e.g. 2-10)")
        for a, b in [("Text ({n} = number, {total})", txt), ("Position", pos), ("Font size", size), ("Pages", rng)]:
            f.addRow(a, b)
        bb = QDialogButtonBox(QDialogButtonBox.StandardButton.Ok | QDialogButtonBox.StandardButton.Cancel)
        bb.accepted.connect(d.accept); bb.rejected.connect(d.reject); f.addRow(bb)
        if not d.exec():
            return
        n = len(t.doc); pgs = parse_range(rng.text(), n) if rng.text().strip() else list(range(n))
        where = cdata(pos)
        def f2():
            for i in pgs:
                p = t.doc[i]; r = p.rect
                s = txt.text().replace("{n}", str(i + 1)).replace("{total}", str(n))
                y = r.y1 - 36 if "Footer" in where else r.y0 + 14
                box = fitz.Rect(r.x0 + 36, y, r.x1 - 36, y + 24) * p.derotation_matrix
                add_text(p, box.normalize(), s, size.value(), (0, 0, 0),
                         "center" if "center" in where else "right" if "right" in where else "left")
        t.edit(f2)

    def watermark(self):
        t = self.need()
        if not t:
            return
        d = QDialog(self); d.setWindowTitle("Watermark")
        f = QFormLayout(d)
        txt = QLineEdit("CONFIDENTIAL"); sz = QSpinBox(); sz.setRange(10, 400); sz.setValue(90)
        ang = QSpinBox(); ang.setRange(-180, 180); ang.setValue(45)
        op = QSpinBox(); op.setRange(5, 100); op.setValue(25); op.setSuffix(" %")
        for a, b in [("Text", txt), ("Size", sz), ("Angle", ang), ("Opacity", op)]:
            f.addRow(a, b)
        bb = QDialogButtonBox(QDialogButtonBox.StandardButton.Ok | QDialogButtonBox.StandardButton.Cancel)
        bb.accepted.connect(d.accept); bb.rejected.connect(d.reject); f.addRow(bb)
        if not d.exec() or not txt.text():
            return
        # rendered with Qt so Arabic shaping works, then placed as a transparent image
        font = QApplication.font(); font.setPointSize(sz.value()); font.setBold(True)
        from PySide6.QtGui import QFontMetrics, QTransform
        fm = QFontMetrics(font); w, h = fm.horizontalAdvance(txt.text()) + 20, fm.height() + 10
        img = QImage(w, h, QImage.Format.Format_ARGB32); img.fill(0)
        qp = QPainter(img); qp.setFont(font); qp.setOpacity(op.value() / 100); qp.setPen(QColor(120, 120, 120))
        qp.drawText(img.rect(), Qt.AlignmentFlag.AlignCenter, txt.text()); qp.end()
        img = img.transformed(QTransform().rotate(-ang.value()), Qt.TransformationMode.SmoothTransformation)
        from PySide6.QtCore import QBuffer, QByteArray, QIODevice
        ba = QByteArray(); buf = QBuffer(ba); buf.open(QIODevice.OpenModeFlag.WriteOnly); img.save(buf, "PNG")
        png = bytes(ba)
        def f2():
            for p in t.doc:
                r = p.rect; k = min(r.width * .9 / img.width(), r.height * .9 / img.height(), 1.0)
                bw, bh = img.width() * k, img.height() * k
                c = r.tl + (r.width / 2, r.height / 2)
                box = fitz.Rect(c.x - bw / 2, c.y - bh / 2, c.x + bw / 2, c.y + bh / 2) * p.derotation_matrix
                p.insert_image(box.normalize(), stream=png, overlay=True)
        t.edit(f2)

    def add_bookmark(self):
        t = self.need()
        if t:
            title, ok = QInputDialog.getText(self, "Bookmark", "Title:")
            if ok and title:
                pg = t.view.current_page() + 1
                t.edit(lambda: t.doc.set_toc(t.doc.get_toc() + [[1, title, pg]]))

    # ---- tools ----
    def fill_form(self):
        t = self.need()
        if not t:
            return
        ws = [(p.number, w) for p in t.doc for w in (p.widgets() or [])]
        if not ws:
            QMessageBox.information(self, APP, "This PDF has no fillable form fields."); return
        d = QDialog(self); d.setWindowTitle("Fill form"); d.resize(480, 600)
        sa = QScrollArea(); inner = QWidget(); fl = QFormLayout(inner); sa.setWidget(inner); sa.setWidgetResizable(True)
        ctl = []
        for pn, w in ws:
            ft = w.field_type_string
            if ft in ("CheckBox", "RadioButton"):
                c = QCheckBox(); c.setChecked(bool(w.field_value) and w.field_value not in ("Off", False))
            elif ft in ("ComboBox", "ListBox"):
                c = QComboBox(editable=ft == "ComboBox"); c.addItems([str(x[1] if isinstance(x, (list, tuple)) else x) for x in (w.choice_values or [])])
                c.setCurrentText(str(w.field_value or ""))
            elif ft in ("Text",):
                c = QLineEdit(str(w.field_value or ""))
            else:
                continue
            fl.addRow(f"{w.field_name} (p.{pn + 1})", c); ctl.append((pn, w.field_name, ft, c))
        bb = QDialogButtonBox(QDialogButtonBox.StandardButton.Ok | QDialogButtonBox.StandardButton.Cancel)
        bb.accepted.connect(d.accept); bb.rejected.connect(d.reject)
        lay = QVBoxLayout(d); lay.addWidget(sa); lay.addWidget(bb)
        if not d.exec():
            return
        def f():
            for pn, name, ft, c in ctl:
                for w in t.doc[pn].widgets():
                    if w.field_name == name:
                        if isinstance(c, QCheckBox):
                            w.field_value = w.on_state() if c.isChecked() else "Off"
                        elif isinstance(c, QComboBox):
                            w.field_value = c.currentText()
                        else:
                            w.field_value = c.text()
                        w.update()
        t.edit(f)

    def redact_search(self):
        t = self.need()
        if not t:
            return
        s, ok = QInputDialog.getText(self, "Redact", "Text to find and black out (everywhere):")
        if ok and s:
            n = sum(len(p.search_for(s)) for p in t.doc)
            if not n:
                QMessageBox.information(self, APP, "Nothing found."); return
            def f():
                for p in t.doc:
                    for r in p.search_for(s):
                        p.add_redact_annot(r, fill=self.redact_fill())
                    p.apply_redactions()
            if QMessageBox.question(self, APP, f"Permanently remove {n} occurrence(s)?") == QMessageBox.StandardButton.Yes:
                t.edit(f)

    def apply_redactions(self):
        t = self.need()
        if t and QMessageBox.question(self, APP, "Permanently remove the content under all redaction boxes?") == QMessageBox.StandardButton.Yes:
            t.edit(lambda: [p.apply_redactions() for p in t.doc])

    def flatten(self):
        t = self.need()
        if t:
            def f():
                try:
                    t.doc.bake(annots=True, widgets=True)
                except Exception as e:
                    raise RuntimeError(e)
            try:
                t.edit(f)
            except RuntimeError as e:
                QMessageBox.warning(self, APP, f"Flatten failed: {e}")

    def ocr(self):
        t = self.need()
        if not t:
            return
        if not shutil.which("tesseract") and not os.path.isdir(r"C:\Program Files\Tesseract-OCR"):
            QMessageBox.information(self, APP, tr("OCR needs Tesseract. Install it from the link below (tick Arabic during setup), then try again.")
                                    + "\nhttps://github.com/UB-Mannheim/tesseract/wiki")
            return
        tess = r"C:\Program Files\Tesseract-OCR"
        if os.path.isdir(tess):
            os.environ["PATH"] += os.pathsep + tess; os.environ.setdefault("TESSDATA_PREFIX", os.path.join(tess, "tessdata"))
        lang, ok = QInputDialog.getItem(self, "OCR language", "Language:", ["ara+eng", "eng", "ara"], 0, False)
        if not ok:
            return
        dlg = QProgressDialog("Running OCR…", "Cancel", 0, len(t.doc), self); dlg.setWindowModality(Qt.WindowModality.WindowModal)
        out = fitz.open()
        try:
            for i in range(len(t.doc)):
                dlg.setValue(i); QApplication.processEvents()
                if dlg.wasCanceled():
                    return
                pix = t.doc[i].get_pixmap(dpi=300)
                out.insert_pdf(fitz.open("pdf", pix.pdfocr_tobytes(language=lang)))
        except Exception as e:
            QMessageBox.critical(self, APP, f"OCR failed:\n{e}"); return
        dlg.close()
        data = out.tobytes()
        t.edit(lambda: t.load_bytes(data))

    def compress(self):
        t = self.need()
        if not t:
            return
        q, ok = QInputDialog.getItem(self, "Compress", "Image quality:", ["Light (keep quality)", "Medium (150 dpi)", "Strong (96 dpi)"], 1, False)
        if not ok:
            return
        if not q.startswith("Light"):
            try:
                t.doc.rewrite_images(dpi_threshold=160 if "150" in q else 110, dpi_target=150 if "150" in q else 96, quality=70 if "150" in q else 55)
            except Exception:
                pass
        self.save_copy(t, "Save compressed copy", garbage=4, deflate=True, clean=True)

    def protect(self):
        t = self.need()
        if not t:
            return
        d = QDialog(self); d.setWindowTitle("Protect")
        f = QFormLayout(d)
        up = QLineEdit(echoMode=QLineEdit.EchoMode.Password); op = QLineEdit(echoMode=QLineEdit.EchoMode.Password)
        cp = QCheckBox("Allow printing"); cp.setChecked(True)
        cc = QCheckBox("Allow copying text"); cm = QCheckBox("Allow editing")
        for a, b in [("Open password", up), ("Owner password", op), ("", cp), ("", cc), ("", cm)]:
            f.addRow(a, b)
        bb = QDialogButtonBox(QDialogButtonBox.StandardButton.Ok | QDialogButtonBox.StandardButton.Cancel)
        bb.accepted.connect(d.accept); bb.rejected.connect(d.reject); f.addRow(bb)
        if not d.exec() or not (up.text() or op.text()):
            return
        perm = fitz.PDF_PERM_ACCESSIBILITY
        if cp.isChecked(): perm |= fitz.PDF_PERM_PRINT | fitz.PDF_PERM_PRINT_HQ
        if cc.isChecked(): perm |= fitz.PDF_PERM_COPY
        if cm.isChecked(): perm |= fitz.PDF_PERM_MODIFY | fitz.PDF_PERM_ANNOTATE | fitz.PDF_PERM_FORM
        self.save_copy(t, "Save protected copy", encryption=fitz.PDF_ENCRYPT_AES_256,
                       user_pw=up.text(), owner_pw=op.text() or up.text(), permissions=perm)

    def unprotect(self):
        t = self.need()
        if t:
            self.save_copy(t, "Save copy without password", encryption=fitz.PDF_ENCRYPT_NONE)

    def strip_meta(self):
        t = self.need()
        if t:
            def f():
                t.doc.set_metadata({}); t.doc.del_xml_metadata()
            t.edit(f)

    def properties(self):
        t = self.need()
        if not t:
            return
        md = t.doc.metadata or {}
        d = QDialog(self); d.setWindowTitle("Document properties"); f = QFormLayout(d)
        ed = {k: QLineEdit(md.get(k) or "") for k in ("title", "author", "subject", "keywords")}
        for k, w in ed.items():
            f.addRow(k.capitalize(), w)
        f.addRow("Pages", QLabel(str(len(t.doc))))
        f.addRow("Size", QLabel("{:.0f} × {:.0f} pt".format(*t.doc[0].rect.irect[2:])) if len(t.doc) else QLabel("-"))
        f.addRow("Producer", QLabel(md.get("producer") or ""))
        bb = QDialogButtonBox(QDialogButtonBox.StandardButton.Ok | QDialogButtonBox.StandardButton.Cancel)
        bb.accepted.connect(d.accept); bb.rejected.connect(d.reject); f.addRow(bb)
        if d.exec():
            t.edit(lambda: t.doc.set_metadata({k: w.text() for k, w in ed.items()}))

    # ---- file tools ----
    def merge(self):
        ps, _ = QFileDialog.getOpenFileNames(self, "Choose PDFs to merge (in order)", "", "PDF (*.pdf)")
        if len(ps) < 2:
            return
        d = QDialog(self); d.setWindowTitle("Merge - drag to reorder"); lay = QVBoxLayout(d); d.resize(500, 400)
        lw = QListWidget(); lw.setDragDropMode(QAbstractItemView.DragDropMode.InternalMove); lw.addItems(ps)
        bb = QDialogButtonBox(QDialogButtonBox.StandardButton.Ok | QDialogButtonBox.StandardButton.Cancel)
        bb.accepted.connect(d.accept); bb.rejected.connect(d.reject); lay.addWidget(lw); lay.addWidget(bb)
        if not d.exec():
            return
        out = fitz.open()
        for i in range(lw.count()):
            try:
                out.insert_pdf(fitz.open(lw.item(i).text()))
            except Exception as e:
                QMessageBox.warning(self, APP, f"Skipped {lw.item(i).text()}: {e}")
        t = DocTab(self, out, "", ""); self.tabs.addTab(t, "Merged.pdf *"); self.tabs.setCurrentWidget(t); t.modified = True
        self.default_zoom(t)

    def split(self):
        t = self.need()
        if not t:
            return
        n, ok = QInputDialog.getInt(self, "Split", "Pages per file:", 1, 1, max(1, len(t.doc)))
        if not ok:
            return
        folder = QFileDialog.getExistingDirectory(self, "Output folder")
        if not folder:
            return
        base = os.path.splitext(os.path.basename(t.path or "document"))[0]
        for k, s in enumerate(range(0, len(t.doc), n), 1):
            nd = fitz.open(); nd.insert_pdf(t.doc, from_page=s, to_page=min(s + n - 1, len(t.doc) - 1))
            nd.save(os.path.join(folder, f"{base}_{k:03d}.pdf"))
        self.statusBar().showMessage(f"Split into {k} file(s)", 5000)

    def images_to_pdf(self):
        ps, _ = QFileDialog.getOpenFileNames(self, "Choose images", "", "Images (*.png *.jpg *.jpeg *.bmp *.tif *.tiff)")
        if not ps:
            return
        out = fitz.open()
        for p in ps:
            out.insert_pdf(fitz.open("pdf", fitz.open(p).convert_to_pdf()))
        t = DocTab(self, out, "", ""); self.tabs.addTab(t, "Images.pdf *"); self.tabs.setCurrentWidget(t); t.modified = True
        self.default_zoom(t)

    def export_images(self):
        t = self.need()
        if not t:
            return
        folder = QFileDialog.getExistingDirectory(self, "Output folder")
        if not folder:
            return
        dpi, ok = QInputDialog.getInt(self, "Export", "DPI:", 150, 36, 1200)
        if not ok:
            return
        base = os.path.splitext(os.path.basename(t.path or "page"))[0]
        pgs = t.selected_pages() if len(t.thumbs.selectedItems()) else range(len(t.doc))
        for n in pgs:
            t.doc[n].get_pixmap(dpi=dpi).save(os.path.join(folder, f"{base}_{n + 1:03d}.png"))
        self.statusBar().showMessage("Exported", 4000)

    def export_tables_csv(self):
        t = self.need()
        if not t: return
        import csv
        rows = []
        for p in t.doc:
            for tab in p.find_tables():
                rows.append([f"--- Page {p.number + 1} ---"])
                rows.extend(tab.extract())
                rows.append([])
        if not rows:
            QMessageBox.information(self, APP, tr("No tables found in this document."))
            return
        path, _ = QFileDialog.getSaveFileName(self, "Export tables to Excel (CSV)", "tables.csv", "CSV (*.csv)")
        if path:
            with open(path, "w", newline="", encoding="utf-8-sig") as f:
                csv.writer(f).writerows(rows)
            self.statusBar().showMessage(f"Saved tables to {path}", 4000)

    def extract_text(self):
        t = self.need()
        if t:
            p, _ = QFileDialog.getSaveFileName(self, "Save text", "", "Text (*.txt)")
            if p:
                with open(p, "w", encoding="utf-8") as f:
                    for pg in t.doc:
                        f.write(f"--- Page {pg.number + 1} ---\n{pg.get_text()}\n")


def _log_dir():
    d = os.path.join(os.environ.get("LOCALAPPDATA", os.path.expanduser("~")), "ProFolio")
    os.makedirs(d, exist_ok=True)
    return d


def _hook(et, ev, tb):
    import traceback
    msg = "".join(traceback.format_exception(et, ev, tb))
    try:
        with open(os.path.join(_log_dir(), "error.log"), "a", encoding="utf-8") as f:
            f.write(msg + "\n")
        QMessageBox.critical(None, APP, "Unexpected error (saved to error.log):\n\n" + msg[-1500:])
    except Exception:
        pass



def _apply_clean_visual_polish(win):
    """Only sets the app icon / taskbar id. (Old version forced fixed light styles and heavy shadow effects on toolbars and the bottom bar.)"""
    from PySide6.QtGui import QIcon
    from PySide6.QtWidgets import QApplication
    try:
        import ctypes
        ctypes.windll.shell32.SetCurrentProcessExplicitAppUserModelID("ProFolio.PDF.Studio.Official")
    except Exception:
        pass
    for ip in ("profolio.ico", "profolio.png", "assets/profolio.ico", "assets/profolio.png"):
        if os.path.exists(ip):
            ic = QIcon(ip); win.setWindowIcon(ic)
            if QApplication.instance():
                QApplication.instance().setWindowIcon(ic)
            break


def main():
    sys.excepthook = _hook
    if sys.platform == "win32":
        try:
            import ctypes
            ctypes.windll.shell32.SetCurrentProcessExplicitAppUserModelID("ProFolio.App.1")
        except Exception:
            pass
    app = QApplication(sys.argv)
    app.setApplicationName(APP)
    app._sys_dark = app.palette().color(QPalette.ColorRole.Window).lightness() < 128
    app.setWindowIcon(QIcon(asset("profolio.ico")))
    app._trf = TrFilter(); app.installEventFilter(app._trf)
    install_hooks()
    if not CFG.value("perf_mig2", False):      # one-time: Acrylic blur makes the window heavy; can be re-enabled in Settings
        CFG.setValue("luxury_glass", False); CFG.setValue("perf_mig2", True)
    if not CFG.value("look_mig3", False):      # keep the user's old "Rounded corners" choice
        if CFG.contains("rounded") and not cget("rounded"):
            CFG.setValue("corner_style", "Sharp")
        CFG.setValue("look_mig3", True)
    if int(CFG.value("ui_version", 0)) < 3:
        CFG.setValue("icon_style", "Fluent"); CFG.setValue("ui_version", 3)
    set_language(cget("language"))
    app.setFont(QFont(cget("ui_font"), cget("ui_size")))
    apply_theme(app, cget("theme"), QColor(cget("accent")), cget("rounded"), cget("density"), mica_on())
    splash = None
    if cget("show_splash"):
        splash = QSplashScreen(make_splash(), Qt.WindowType.WindowStaysOnTopHint)
        splash.show()
        splash.showMessage(tr("Loading…"), Qt.AlignmentFlag.AlignBottom | Qt.AlignmentFlag.AlignLeft, QColor("#555d68"))
        app.processEvents()
    t0 = time.time()
    w = MainWindow()
    if cget("remember_geom"):
        g = CFG.value("geom")
        if g:
            w.restoreGeometry(g)
    files = [a for a in sys.argv[1:] if os.path.isfile(a)]
    if not files and cget("restore_session"):
        files = [p for p in CFG.value("session", [], list) if os.path.isfile(p)]

    bak_dir = os.path.join(_log_dir(), "backup")
    if os.path.isdir(bak_dir):
        baks = [os.path.join(bak_dir, f) for f in os.listdir(bak_dir) if f.endswith(".bak.pdf")]
        if baks and QMessageBox.question(w, APP, tr("Unsaved backup files were found from a previous session. Recover them?")) == QMessageBox.StandardButton.Yes:
            files.extend(baks)

    def go():
        w.show()
        from PySide6.QtCore import QTimer
        QTimer.singleShot(250, lambda: _apply_clean_visual_polish(w))
        w.raise_()
        w.activateWindow()
        if splash:
            splash.finish(w)
        for a in files:
            w.open_path(a)
    QTimer.singleShot(0, go)
    sys.exit(app.exec())


if __name__ == "__main__":
    try:
        main()
    except Exception:
        import traceback
        with open(os.path.join(_log_dir(), "error.log"), "a", encoding="utf-8") as f:
            f.write(traceback.format_exc())
        raise
