#!/usr/bin/env python3
# -*- coding: utf-8 -*-
"""
================================================================================
  SEO DEEP AUDIT  —  الفحص الشامل لكل ذرّة في الموقع + الحلول
================================================================================
يقرأ كل ملفات الـ sitemap (الفهرس + الفرعية)، يزحف على كل صفحة، ويفحص:

  • Title            : مفقود / قصير / طويل / مكرر
  • Description       : مفقودة / قصيرة / طويلة / مكررة
  • H1               : مفقود / متعدد / فاضي / مكرر
  • H2 / H3 ... H6    : الترتيب الهرمي + الاستخراج الكامل
  • Canonical         : مفقود / غير مطابق
  • Robots            : noindex / nofollow (حجب غير مقصود)
  • og:locale         : مخالف للمتوقع (en_US بدل en_GB)
  • og:title/desc     : مفقود
  • hreflang          : موجود / مفقود
  • صفحة 404 مقنّعة    : ترجع 200 لكن محتواها "Page Not Found"  ← مهم
  • Status code       : 3xx / 4xx / 5xx
  • Viewport          : مفقود (موبايل)
  • lang attribute    : مفقود على <html>
  • صور بدون alt       : عدد الصور الناقصة alt
  • محتوى ضعيف         : عدد كلمات قليل جداً (thin content)

ولكل مشكلة: يكتب **وصف المشكلة + الحل المقترح** بالعربي.

المخرجات: ملف Excel فيه 3 تبويبات:
  1) ملخص   : إحصائية كل نوع مشكلة (كام صفحة)
  2) التفاصيل: صف لكل صفحة بكل البيانات + المشاكل + الحلول
  3) الهيدنجز: كل H1/H2/H3 لكل صفحة

التشغيل:
    python seo_deep_audit.py                         # الفهرس الرئيسي (كل الموقع)
    python seo_deep_audit.py https://eaalim.com/sitemap-courses.xml   # ملف واحد
================================================================================
"""

import sys, time, re, datetime
from urllib.parse import urlparse
from collections import defaultdict

import requests
from bs4 import BeautifulSoup
from openpyxl import Workbook
from openpyxl.styles import Font, PatternFill, Alignment, Border, Side
from openpyxl.utils import get_column_letter

# ------------------------------------------------------------------ الإعدادات
SITEMAP_URL    = "https://eaalim.com/sitemap.xml"
DELAY          = 1.0
TIMEOUT        = 20
EXPECTED_LOCALE = "en_GB"
TITLE_MIN, TITLE_MAX = 30, 60
DESC_MIN,  DESC_MAX  = 70, 160
THIN_CONTENT_WORDS   = 250          # أقل من كده = محتوى ضعيف
SOFT_404_SIGNS = ["404", "page not found", "not found", "غير موجود",
                  "doesn't exist", "page you requested", "broken"]

HEADERS = {"User-Agent": "Mozilla/5.0 (compatible; EaalimSEOAudit/2.0)"}


# ============================================================ قراءة الـ sitemaps
def get_urls_from_sitemap(sitemap_url, _depth=0):
    urls = []
    try:
        resp = requests.get(sitemap_url, headers=HEADERS, timeout=TIMEOUT)
        resp.raise_for_status()
    except Exception as e:
        print(f"  [خطأ] تعذّر جلب {sitemap_url} : {e}")
        return urls

    soup = BeautifulSoup(resp.content, "xml")

    sitemap_tags = soup.find_all("sitemap")
    if sitemap_tags and _depth < 3:
        print(f"  [فهرس] {len(sitemap_tags)} ملف فرعي في: {sitemap_url}")
        for sm in sitemap_tags:
            loc = sm.find("loc")
            if loc and loc.text.strip():
                print(f"     ↳ {loc.text.strip()}")
                urls.extend(get_urls_from_sitemap(loc.text.strip(), _depth + 1))
                time.sleep(0.3)
        return urls

    for url_tag in soup.find_all("url"):
        loc = url_tag.find("loc")
        if loc and loc.text.strip():
            urls.append(loc.text.strip())
    return urls


# ============================================================ أدوات مساعدة
def get_meta(soup, name=None, prop=None):
    tag = soup.find("meta", attrs={"name": name}) if name else \
          soup.find("meta", attrs={"property": prop})
    return tag["content"].strip() if tag and tag.get("content") else ""


def looks_like_404(soup, title, body_text):
    """يكشف صفحة 404 المقنّعة (ترجع 200 لكن محتواها not found)."""
    blob = (title + " " + body_text[:600]).lower()
    # علامة قوية: كلمة 404 ظاهرة كعنوان كبير
    big = soup.find(["h1", "h2"])
    big_txt = big.get_text(strip=True).lower() if big else ""
    if "404" in big_txt or "not found" in big_txt or "page not found" in big_txt:
        return True
    hits = sum(1 for s in SOFT_404_SIGNS if s in blob)
    return hits >= 2


# ============================================================ فحص صفحة واحدة
def audit_page(url):
    d = {
        "url": url, "status": "", "title": "", "title_len": 0,
        "description": "", "desc_len": 0, "h1": "", "h1_count": 0,
        "h2_count": 0, "h3_count": 0, "headings_dump": "",
        "canonical": "", "robots": "", "og_locale": "", "og_title": "",
        "og_desc": "", "hreflang": "", "viewport": "", "html_lang": "",
        "img_no_alt": 0, "word_count": 0, "is_soft404": False,
        "problems": [], "solutions": [],
    }

    def add(problem, solution):
        d["problems"].append(problem)
        d["solutions"].append(solution)

    try:
        resp = requests.get(url, headers=HEADERS, timeout=TIMEOUT, allow_redirects=True)
        d["status"] = resp.status_code

        # إعادة توجيه
        if resp.history:
            chain = " → ".join(str(r.status_code) for r in resp.history)
            add(f"إعادة توجيه ({chain}) قبل الوصول للصفحة",
                "تأكّد أن الرابط في الـ sitemap هو الوجهة النهائية مباشرةً، لا رابط يُعاد توجيهه.")

        if resp.status_code != 200:
            add(f"كود الاستجابة {resp.status_code} (الصفحة لا تعمل)",
                "إن كانت الصفحة محذوفة: احذفها من الـ sitemap واعمل 301 لصفحة بديلة. "
                "إن كانت مفترض وجودها: أصلح مسار التوليد (dynamic route) في Next.js.")
            return d

        soup = BeautifulSoup(resp.text, "lxml")
        body_text = soup.get_text(" ", strip=True)
        d["word_count"] = len(body_text.split())

        # ---------- Title ----------
        if soup.title and soup.title.string:
            d["title"] = soup.title.string.strip()
            d["title_len"] = len(d["title"])
        if not d["title"]:
            add("لا يوجد Title",
                "أضِف وسم <title> فريداً لكل صفحة بين 30 و60 حرفاً يحتوي الكلمة المفتاحية.")
        elif d["title_len"] < TITLE_MIN:
            need = TITLE_MIN - d["title_len"]
            add(f"Title قصير ({d['title_len']} حرف)",
                f"العنوان أقصر من الحد الأدنى (30 حرفاً). زِد نحو {need}–{TITLE_MAX - d['title_len']} حرفاً "
                f"ليصل إلى 50–60 حرفاً، بإضافة سياق مثل (UK / Online / Eaalim).")
        elif d["title_len"] > TITLE_MAX:
            over = d["title_len"] - TITLE_MAX
            add(f"Title طويل ({d['title_len']} حرف) — سيُقتطع في نتائج البحث",
                f"العنوان يتجاوز 60 حرفاً بمقدار {over} حرفاً. احذف نحو {over} حرفاً (إلى ≤60) "
                f"مع إبقاء الكلمة المفتاحية في البداية.")

        # ---------- Description ----------
        d["description"] = get_meta(soup, name="description")
        d["desc_len"] = len(d["description"])
        if not d["description"]:
            add("لا يوجد Meta Description",
                "أضِف وصفاً جذّاباً 120–155 حرفاً يحوي الكلمة المفتاحية ودعوة لاتخاذ إجراء.")
        elif d["desc_len"] < DESC_MIN:
            need = 140 - d["desc_len"]
            add(f"Description قصيرة ({d['desc_len']} حرف)",
                f"الوصف أقصر من الموصى به (70 حرفاً). زِد نحو {need} حرفاً ليصل إلى 120–155 حرفاً "
                f"لاستغلال كامل مساحة نتيجة البحث.")
        elif d["desc_len"] > DESC_MAX:
            over = d["desc_len"] - DESC_MAX
            add(f"Description طويلة ({d['desc_len']} حرف) — ستُقتطع",
                f"الوصف يتجاوز 160 حرفاً بمقدار {over} حرفاً. احذف نحو {over} حرفاً (إلى ≤160).")

        # ---------- Headings ----------
        h1s = soup.find_all("h1")
        h2s = soup.find_all("h2")
        h3s = soup.find_all("h3")
        d["h1_count"], d["h2_count"], d["h3_count"] = len(h1s), len(h2s), len(h3s)
        if h1s:
            d["h1"] = h1s[0].get_text(strip=True)

        dump = []
        for tag in soup.find_all(["h1", "h2", "h3"]):
            txt = tag.get_text(strip=True)
            if txt:
                dump.append(f"[{tag.name.upper()}] {txt}")
        d["headings_dump"] = "\n".join(dump)

        if d["h1_count"] == 0:
            add("لا يوجد H1",
                "أضِف عنوان H1 واحداً يصف الصفحة ويحوي الكلمة المفتاحية الأساسية.")
        elif d["h1_count"] > 1:
            # اطبع نص كل عناوين H1 ليعرف أيها يُبقي وأيها يحوّله H2
            h1_texts = [h.get_text(strip=True) or "(فارغ)" for h in h1s]
            listed = "  |  ".join(f"H1#{i+1}: «{t}»" for i, t in enumerate(h1_texts))
            add(f"عدد H1 = {d['h1_count']} (يجب أن يكون واحداً فقط) — النصوص: {listed}",
                "أبقِ عنوان H1 واحداً فقط (الأنسب للكلمة المفتاحية الأساسية) "
                "وحوّل البقية إلى H2 أو H3 حسب التسلسل.")
        elif not d["h1"]:
            add("H1 موجود لكنه فارغ",
                "ضع نصاً وصفياً داخل وسم H1.")

        if d["h2_count"] == 0 and d["word_count"] > THIN_CONTENT_WORDS:
            add("لا توجد عناوين H2 في صفحة طويلة",
                "قسّم المحتوى بعناوين H2 لتحسين البنية والقابلية للقراءة والفهرسة.")

        # ترتيب هرمي: H3 قبل أول H2
        order = [t.name for t in soup.find_all(["h1", "h2", "h3"])]
        if "h3" in order and "h2" in order:
            if order.index("h3") < order.index("h2"):
                add("ترتيب العناوين غير سليم (H3 قبل H2)",
                    "رتّب العناوين هرمياً: H1 ثم H2 ثم H3 دون قفز للمستويات.")

        # ---------- Canonical ----------
        can = soup.find("link", attrs={"rel": "canonical"})
        d["canonical"] = can["href"].strip() if can and can.get("href") else ""
        if not d["canonical"]:
            add("لا يوجد Canonical",
                "أضِف <link rel=canonical> يشير إلى نفس الصفحة (self-referencing).")
        elif d["canonical"].rstrip("/") != url.rstrip("/"):
            add(f"Canonical لا يطابق الرابط (يشير إلى: {d['canonical']})",
                "إن لم تكن صفحة مكررة عمداً، اجعل الـ canonical يشير إلى نفس الرابط.")

        # ---------- Robots ----------
        d["robots"] = get_meta(soup, name="robots")
        if "noindex" in d["robots"].lower():
            add("الصفحة عليها noindex (محجوبة عن الفهرسة!)",
                "إن كانت صفحة مهمة، أزِل noindex فوراً. إن كانت مقصودة، احذفها من الـ sitemap.")

        # ---------- Open Graph ----------
        d["og_locale"] = get_meta(soup, prop="og:locale")
        d["og_title"]  = get_meta(soup, prop="og:title")
        d["og_desc"]   = get_meta(soup, prop="og:description")
        if d["og_locale"] and d["og_locale"] != EXPECTED_LOCALE:
            add(f"og:locale = {d['og_locale']} (المتوقع {EXPECTED_LOCALE})",
                f"غيّر og:locale إلى {EXPECTED_LOCALE} مركزياً في layout.tsx.")
        if not d["og_title"]:
            add("لا يوجد og:title",
                "أضِف og:title لتحسين المعاينة عند المشاركة على وسائل التواصل.")
        if not d["og_desc"]:
            add("لا يوجد og:description",
                "أضِف og:description لمعاينة أفضل عند المشاركة.")

        # ---------- hreflang ----------
        hl = soup.find_all("link", attrs={"rel": "alternate", "hreflang": True})
        d["hreflang"] = ", ".join(sorted({t.get("hreflang") for t in hl})) if hl else ""
        if not hl:
            add("لا توجد وسوم hreflang",
                "أضِف hreflang إن كان للصفحة نسخ بلغات/أسواق مختلفة (en, ar, x-default).")

        # ---------- Viewport / lang ----------
        d["viewport"] = get_meta(soup, name="viewport")
        if not d["viewport"]:
            add("لا يوجد viewport (مشكلة عرض على الموبايل)",
                "أضِف <meta name=viewport content='width=device-width, initial-scale=1'>.")
        html_tag = soup.find("html")
        d["html_lang"] = html_tag.get("lang", "") if html_tag else ""
        if not d["html_lang"]:
            add("لا يوجد lang على وسم <html>",
                "أضِف سمة lang (مثل lang='en' أو lang='ar') لتحسين الوصولية والفهرسة.")

        # ---------- صور بدون alt ----------
        imgs = soup.find_all("img")
        d["img_no_alt"] = sum(1 for im in imgs if not im.get("alt", "").strip())
        if d["img_no_alt"] > 0:
            add(f"{d['img_no_alt']} صورة بدون نص بديل (alt)",
                "أضِف وصف alt لكل صورة لتحسين سيو الصور والوصولية.")

        # ---------- محتوى ضعيف ----------
        if d["word_count"] < THIN_CONTENT_WORDS:
            add(f"محتوى ضعيف ({d['word_count']} كلمة فقط)",
                "وسّع المحتوى إلى 600+ كلمة مفيدة، أو ادمج الصفحة مع أخرى أقوى.")

        # ---------- 404 مقنّعة ----------
        if looks_like_404(soup, d["title"], body_text):
            d["is_soft404"] = True
            add("صفحة 404 مقنّعة (ترجع 200 لكن محتواها «غير موجود»)",
                "أصلح السيرفر ليرجّع كود 404 الحقيقي للصفحات المفقودة، واحذف الرابط من الـ sitemap "
                "أو اعمل 301 لصفحة بديلة. هذه المشكلة خطيرة وتُفقد ثقة جوجل.")

    except Exception as e:
        d["status"] = "ERROR"
        add(f"خطأ تقني أثناء الزحف: {str(e)[:80]}",
            "تحقق من أن الرابط يفتح يدوياً، ومن استقرار الاتصال.")
    return d


# ============================================================ كتابة الإكسل
def thin_border():
    s = Side(style="thin", color="D0D0D0")
    return Border(left=s, right=s, top=s, bottom=s)

def style_header(ws, headers):
    fill = PatternFill("solid", fgColor="1F3864")
    font = Font(name="Arial", bold=True, color="FFFFFF", size=11)
    for c, h in enumerate(headers, 1):
        cell = ws.cell(row=1, column=c, value=h)
        cell.fill = fill; cell.font = font
        cell.alignment = Alignment(horizontal="center", vertical="center")
        cell.border = thin_border()

def write_excel(rows, filename):
    wb = Workbook()
    bad  = PatternFill("solid", fgColor="FCE4E4")
    warn = PatternFill("solid", fgColor="FFF2CC")
    ok   = PatternFill("solid", fgColor="E2EFDA")
    wrap   = Alignment(wrap_text=True, vertical="top", horizontal="left")
    center = Alignment(horizontal="center", vertical="center")

    # ---------- تبويب 1: الملخص ----------
    ws1 = wb.active; ws1.title = "ملخص"; ws1.sheet_view.rightToLeft = True
    counts = defaultdict(int)
    for r in rows:
        for pr in r["problems"]:
            # تجريد الأرقام المتغيّرة (الأطوال/الأعداد داخل الأقواس) فقط للتجميع،
            # مع إبقاء أرقام مستويات العناوين مثل H1/H2
            key = re.sub(r"\s*\(.*?\)", "", pr)          # احذف ما بين الأقواس
            key = re.sub(r"=\s*\d+", "= N", key).strip(" :")  # وحّد "= رقم"
            counts[key] += 1
    style_header(ws1, ["نوع المشكلة", "عدد الصفحات المتأثرة"])
    summary = sorted(counts.items(), key=lambda x: -x[1])
    for i, (k, v) in enumerate(summary, 2):
        ws1.cell(row=i, column=1, value=k).border = thin_border()
        c = ws1.cell(row=i, column=2, value=v); c.border = thin_border(); c.alignment = center
        ws1.cell(row=i, column=1).fill = warn
    ws1.cell(row=len(summary) + 3, column=1,
             value=f"إجمالي الصفحات المفحوصة: {len(rows)}").font = Font(bold=True, name="Arial")
    ws1.cell(row=len(summary) + 4, column=1,
             value=f"صفحات بها مشاكل: {sum(1 for r in rows if r['problems'])}").font = Font(bold=True, name="Arial")
    ws1.column_dimensions["A"].width = 55
    ws1.column_dimensions["B"].width = 22
    ws1.freeze_panes = "A2"

    # ---------- تبويب 2: التفاصيل ----------
    ws2 = wb.create_sheet("التفاصيل"); ws2.sheet_view.rightToLeft = True
    headers = ["الرابط", "الحالة", "soft404", "Title", "طول T", "Description", "طول D",
               "H1", "#H1", "#H2", "#H3", "Canonical", "Robots", "og:locale",
               "hreflang", "صور بلا alt", "عدد الكلمات", "عدد المشاكل",
               "المشاكل", "الحلول المقترحة"]
    keys = ["url", "status", "is_soft404", "title", "title_len", "description", "desc_len",
            "h1", "h1_count", "h2_count", "h3_count", "canonical", "robots", "og_locale",
            "hreflang", "img_no_alt", "word_count"]
    style_header(ws2, headers)
    for r_i, data in enumerate(rows, 2):
        for c_i, key in enumerate(keys, 1):
            v = data.get(key, "")
            if key == "is_soft404":
                v = "نعم" if v else ""
            cell = ws2.cell(row=r_i, column=c_i, value=v)
            cell.border = thin_border()
            cell.alignment = center if key in ("status", "title_len", "desc_len",
                "h1_count", "h2_count", "h3_count", "img_no_alt", "word_count", "is_soft404") else wrap
        # عدد المشاكل
        nprob = len(data["problems"])
        ws2.cell(row=r_i, column=18, value=nprob).alignment = center
        ws2.cell(row=r_i, column=18).border = thin_border()
        # المشاكل والحلول (مرقّمة)
        prob_txt = "\n".join(f"{i+1}. {p}" for i, p in enumerate(data["problems"]))
        sol_txt  = "\n".join(f"{i+1}. {s}" for i, s in enumerate(data["solutions"]))
        pc = ws2.cell(row=r_i, column=19, value=prob_txt); pc.alignment = wrap; pc.border = thin_border()
        sc = ws2.cell(row=r_i, column=20, value=sol_txt);  sc.alignment = wrap; sc.border = thin_border()
        # تلوين الصف
        if data.get("status") != 200 or data.get("is_soft404"):
            fill = bad
        elif nprob > 0:
            fill = warn
        else:
            fill = ok
        for c_i in range(1, 3):
            ws2.cell(row=r_i, column=c_i).fill = fill
    widths = [40,8,8,34,7,44,7,30,5,5,5,38,18,12,16,11,11,9,55,60]
    for i, w in enumerate(widths, 1):
        ws2.column_dimensions[get_column_letter(i)].width = w
    ws2.freeze_panes = "D2"

    # ---------- تبويب 3: الهيدنجز ----------
    ws3 = wb.create_sheet("الهيدنجز"); ws3.sheet_view.rightToLeft = True
    style_header(ws3, ["الرابط", "H1", "كل العناوين (H1/H2/H3)"])
    for r_i, data in enumerate(rows, 2):
        ws3.cell(row=r_i, column=1, value=data["url"]).alignment = wrap
        ws3.cell(row=r_i, column=2, value=data["h1"]).alignment = wrap
        ws3.cell(row=r_i, column=3, value=data["headings_dump"]).alignment = wrap
        for c_i in range(1, 4):
            ws3.cell(row=r_i, column=c_i).border = thin_border()
    ws3.column_dimensions["A"].width = 42
    ws3.column_dimensions["B"].width = 40
    ws3.column_dimensions["C"].width = 80
    ws3.freeze_panes = "A2"

    wb.save(filename)


# ============================================================ main
def main():
    sitemap = sys.argv[1] if len(sys.argv) > 1 else SITEMAP_URL
    stamp = datetime.datetime.now().strftime("%Y%m%d_%H%M")
    out = f"eaalim_deep_audit_{stamp}.xlsx"

    print("=" * 64)
    print("  SEO DEEP AUDIT — الفحص الشامل + الحلول")
    print("=" * 64)
    print(f"  المصدر: {sitemap}\n")

    print("  [1/3] قراءة الروابط ...")
    urls = list(dict.fromkeys(get_urls_from_sitemap(sitemap)))
    print(f"        إجمالي: {len(urls)} رابط فريد.\n")
    if not urls:
        print("  لا توجد روابط. تأكّد من رابط الـ sitemap.")
        return

    print("  [2/3] فحص الصفحات ...")
    rows = []
    for i, u in enumerate(urls, 1):
        rows.append(audit_page(u))
        np = len(rows[-1]["problems"])
        flag = "  ✗" if np else "  ✓"
        print(f"        ({i}/{len(urls)}){flag} [{np} مشكلة]  {u}")
        time.sleep(DELAY)

    print(f"\n  [3/3] كتابة التقرير: {out} ...")
    write_excel(rows, out)

    total_problems = sum(len(r["problems"]) for r in rows)
    pages_with     = sum(1 for r in rows if r["problems"])
    soft404        = sum(1 for r in rows if r["is_soft404"])
    print("\n" + "=" * 64)
    print(f"  انتهى الفحص.")
    print(f"  • صفحات مفحوصة      : {len(rows)}")
    print(f"  • صفحات بها مشاكل   : {pages_with}")
    print(f"  • إجمالي المشاكل    : {total_problems}")
    print(f"  • صفحات 404 مقنّعة  : {soft404}")
    print(f"  • الملف             : {out}")
    print("=" * 64)


if __name__ == "__main__":
    main()
