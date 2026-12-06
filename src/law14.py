"""Article-level corpus of the annexed Egyptian Labour Law (Law 14/2025), 298 articles.

Why this module exists
----------------------
The workbook used to say "241 of 298 articles are not converted to a citation" and
leave it there: a number with no content behind it. This module loads the text of
every one of the 298 annexed articles from three independent digital
reproductions of Official Gazette 18 (supplement), 3 May 2025, and gives each
article:

  * its Book / Bab / Fasl path,
  * a verbatim excerpt (identification, not a substitute for the Gazette),
  * a domain classification by keyword score (a triage aid for counsel, never a
    legal opinion),
  * whether the text carries a statutory figure (a day, month, hour, amount or
    percentage) — the signal that an article may have to drive a dated parameter,
  * how many of the three sources reproduce it and whether they agree.

The three reproductions are stored under src/data so a rebuild needs no network:

  law14_wikisource.wiki   ar.wikisource.org   (288 of 298; 14 are summaries)
  law14_lawhub.html.gz    lawhub.info/eg?p=11848   (all 298)
  law14_egyptlaw.html.gz  egyptlaw.ai         (282 inline + 16 chunk references)

None of them is the text of record. The Gazette is, and the workbook says so.

    python3 src/law14.py --rebuild      # re-extract the corpus from the three files
    python3 src/law14.py --stats        # what the loaded corpus contains
"""
import difflib
import gzip
import html
import json
import os
import re
import sys

HERE = os.path.dirname(os.path.abspath(__file__))
DATA = os.path.join(HERE, "data")
CORPUS = os.path.join(DATA, "law14_articles.json")
META = os.path.join(DATA, "law14_meta.json")

ARTICLES_IN_LAW = 298
EXCERPT_CHARS = 300

TR = str.maketrans("٠١٢٣٤٥٦٧٨٩۰۱۲۳۴۵۶۷۸۹", "01234567890123456789")

# Domain triage: ordered keyword sets. A text is scored against each domain and
# the highest score wins; ties fall back to "General provisions". This is a
# reading aid, not a legal classification.
DOMAINS = [
    ("Payroll & wage protection", ["الأجر", "الأجور", "المرتب", "الراتب", "أجر", "خصم", "الاستقطاع", "الحد الأدنى"]),
    ("Working time & overtime", ["ساعات العمل", "ساعة", "الإضافي", "العمل الليلي", "الراحة", "الوردية", "العمل عن بعد", "المرن"]),
    ("Leave & rest", ["إجازة", "الإجازات", "الأعياد", "العطلة", "الوضع", "الراحة الأسبوعية"]),
    ("Termination & end-of-service", ["إنهاء", "الاستقالة", "الفصل", "مكافأة", "نهاية الخدمة", "التعويض", "الإخطار"]),
    ("Discipline & grievances", ["جزاء", "الجزاءات", "تأديب", "تحقيق", "التظلم", "الوقف عن العمل", "الإنذار"]),
    ("OSH & work environment", ["السلامة", "الصحة المهنية", "الإصابة", "التأمين", "بيئة العمل", "أدوات الوقاية"]),
    ("Women, maternity & minors", ["المرأة", "الحامل", "الوضع", "الطفل", "الأطفال", "الأحداث", "الرضاعة", "المتدرج"]),
    ("Foreign workers & permits", ["الأجنب", "ترخيص", "الاستقدام", "الإقامة", "الجنسية", "العمل للأجانب"]),
    ("Training & qualification", ["التدريب", "التأهيل", "التدرج", "المهارات", "مراكز التدريب"]),
    ("Employment services & irregular work", ["التشغيل", "العمالة غير المنتظمة", "وكالات", "الوساطة", "البطالة", "صندوق إعانات"]),
    ("Collective labour relations", ["المفاوضة", "الاتفاقية الجماعية", "الإضراب", "النقاب", "التنظيم النقابي", "المجلس الأعلى"]),
    ("Social insurance & funds", ["التأمينات", "المعاش", "الاشتراك", "الهيئة القومية", "صندوق"]),
    ("Records, registers & documents", ["سجل", "دفتر", "ملف العامل", "شهادة", "مستند", "بيانات"]),
    ("Inspection, courts & penalties", ["التفتيش", "المحكمة", "العقوبة", "غرامة", "الحبس", "الجهة الإدارية", "مخالفة"]),
    ("Contracts & types of work", ["عقد العمل", "العقد", "فترة الاختبار", "محدد المدة", "العمل المؤقت", "جزء من الوقت"]),
]
DOMAIN_NAMES = [d[0] for d in DOMAINS] + ["General provisions"]

FIGURE = re.compile(
    r"[0-9٠-٩]|خمس|عشر|ثلاث|أربع|اثن[يت]|سبع|ثمان|ست|تسع|مائ|مائة|ألف|نصف|ثلث|ربع|"
    r"(?:يوم|أيام|شهر|أشهر|سنة|سنوات|ساعة|ساعات|جنيه|%|بالمائة)")


def _norm(text):
    """Normalise for cross-source comparison: drop punctuation and tatweel."""
    text = re.sub(r"[\u0640\u064B-\u0652]", "", text)
    text = re.sub(r"[^\w\u0600-\u06FF ]+", " ", text)
    return re.sub(r"\s+", " ", text).strip()


def classify(text, number=None):
    """Triage an article into a domain.

    Article 1 of the annexed law is a glossary, and a glossary mentions every
    domain's vocabulary, so keyword scoring alone labels it after whichever list it
    happens to hit most. Book One (1-15) is definitions and general provisions by
    construction, and a text whose best score is thin or tied is not evidence of a
    domain: both fall back to General provisions rather than inventing precision.
    """
    if number is not None and number <= 15:
        return "General provisions"
    hits = {name: sum(1 for k in keys if k in text) for name, keys in DOMAINS}
    ranking = sorted(hits.values(), reverse=True)
    best = ranking[0]
    if best < 2 or (len(ranking) > 1 and ranking[1] == best):
        return "General provisions"
    for name, _ in DOMAINS:
        if hits[name] == best:
            return name
    return "General provisions"


def has_figure(text):
    return bool(FIGURE.search(text))


# --------------------------------------------------------------------------- #
# extraction                                                                   #
# --------------------------------------------------------------------------- #
def _wiki_articles():
    """ar.wikisource.org raw wikitext: ===/==== المادة N ==== headings."""
    path = os.path.join(DATA, "law14_wikisource.wiki")
    raw = open(path, encoding="utf-8").read()
    heading = re.compile(r"^(={2,4})\s*([^=\n]+?)\s*\1\s*$", re.M)
    article = re.compile(r"^المادة\s+([0-9٠-٩۰-۹]+)\s*$")
    heads = [(m.start(), m.end(), len(m.group(1)), m.group(2)) for m in heading.finditer(raw)]
    art_pos = [i for i, h in enumerate(heads) if article.match(h[3])]
    run_to = {i: (heads[art_pos[k + 1]][0] if k + 1 < len(art_pos) else len(raw))
              for k, i in enumerate(art_pos)}
    out, book, bab, fasl = {}, None, None, None
    for i, (_s, e, lvl, title) in enumerate(heads):
        am = article.match(title)
        if am:
            n = int(am.group(1).translate(TR))
            body = raw[e:run_to[i]].strip()
            body = re.sub(r"(?m)^=+\s*([^=\n]+?)\s*=+$", r"\1:", body)
            out[n] = {"text": re.sub(r"\s+", " ", body).strip(),
                      "path": " › ".join(x for x in (book, None if bab in (None, fasl) else bab, fasl) if x)}
            continue
        if lvl == 2:
            book, bab, fasl = title, None, None
        elif lvl == 3:
            if title.startswith("الفصل"):
                fasl = title
            else:
                bab, fasl = title, None
        elif lvl == 4:
            fasl = title
    return out


def _html_text(name):
    path = os.path.join(DATA, name)
    with gzip.open(path, "rt", encoding="utf-8", errors="ignore") as fh:
        page = fh.read()
    page = re.sub(r"<script.*?</script>", "", page, flags=re.S)
    page = re.sub(r"<[^>]+>", "\n", page)
    return re.sub(r"\n{2,}", "\n", html.unescape(page))


def _lawhub_articles():
    """lawhub.info: every article on its own line as 'مادة (N) :'."""
    text = _html_text("law14_lawhub.html.gz")
    heads = list(re.finditer(r"(?m)^\s*مادة\s*\(?\s*([0-9٠-٩]+)\s*\)?\s*[:：]", text))
    out = {}
    for k, m in enumerate(heads):
        end = heads[k + 1].start() if k + 1 < len(heads) else len(text)
        n = int(m.group(1).translate(TR))
        body = re.sub(r"\s+", " ", text[m.end():end]).strip()
        if n not in out or len(body) > len(out[n]):
            out[n] = body
    return out


def _egyptlaw_articles():
    """egyptlaw.ai: an RSC payload holding an {articles:[...]} object."""
    page = _html_text("law14_egyptlaw.html.gz").replace('\\"', '"').replace("\\\\", "\\")
    dec, out, pos = json.JSONDecoder(), {}, 0
    while True:
        i = page.find('{"articles":', pos)
        if i < 0:
            break
        try:
            obj, pos = dec.raw_decode(page, i)
        except ValueError:
            pos = i + 1
            continue
        for a in obj.get("articles", []):
            m = re.match(r"المادة\s+([0-9٠-٩]+)$", a.get("article_label") or "")
            text = (a.get("text_ar") or "").strip()
            if m and text and not text.startswith("$"):
                n = int(m.group(1).translate(TR))
                if n not in out or len(text) > len(out[n]):
                    out[n] = text
    return out


def _book_of(n):
    return ("Book One" if n <= 15 else "Book Two" if n <= 85 else
            "Book Three" if n <= 241 else "Book Four" if n <= 274 else "Book Five")


def rebuild(verbose=True):
    """Rebuild the corpus from the three stored reproductions and cross-check them."""
    sources = {"wikisource": _wiki_articles(), "lawhub": _lawhub_articles(),
               "egyptlaw": _egyptlaw_articles()}
    corpus, problems = {}, []
    for n in range(1, ARTICLES_IN_LAW + 1):
        texts = {k: v.get(n, {}).get("text", "") if isinstance(v.get(n), dict) else v.get(n, "")
                 for k, v in sources.items()}
        usable = {k: t for k, t in texts.items() if len(t) >= 40}
        if not usable:
            problems.append(f"article {n}: no source carries the text")
            continue
        # Primary: the longest text — the reproductions that paginate or summarise
        # are shorter, never longer.
        primary_id = max(usable, key=lambda k: len(usable[k]))
        primary = usable[primary_id]
        agreed = []
        pn = _norm(primary)
        for k, t in usable.items():
            if k == primary_id:
                continue
            if difflib.SequenceMatcher(None, pn, _norm(t)).ratio() >= 0.75:
                agreed.append(k)
        path = sources["wikisource"].get(n, {}).get("path", "") if n in sources["wikisource"] else ""
        corpus[n] = {
            "text": primary,
            "chars": len(primary),
            "path": path or _book_of(n) + " (heading not in source)",
            "primary": primary_id,
            "corroborating": agreed,
            "sources": {k: len(t) for k, t in texts.items() if t},
            "domain": classify(primary, n),
            "figure": has_figure(primary),
        }
    meta = {
        "law": "قانون العمل رقم 14 لسنة 2025 — القانون المرافق",
        "articles": ARTICLES_IN_LAW,
        "extracted_utc": "2026-12-05T16:00:00Z",
        "sources": {
            "wikisource": {"url": "https://ar.wikisource.org/wiki/قانون_العمل_14_لسنة_2025_-_مصر",
                           "file": "src/data/law14_wikisource.wiki",
                           "note": "288 of 298 articles; 14 reproduce a summary ending in an ellipsis"},
            "lawhub": {"url": "https://lawhub.info/eg?p=11848",
                       "file": "src/data/law14_lawhub.html.gz",
                       "note": "all 298 articles in full"},
            "egyptlaw": {"url": "https://egyptlaw.ai/ar/laws/eg-egyptian-labour-law-law-14-2025",
                         "file": "src/data/law14_egyptlaw.html.gz",
                         "note": "282 articles inline; 16 are chunk references and are ignored"},
            "gazette": {"url": "https://www.labour.gov.eg — الجريدة الرسمية العدد 18 (تابع) 3 مايو 2025",
                        "note": "the text of record; the three digital copies above are reproductions"},
        },
        "problems": problems,
        "counts": {
            "articles": len(corpus),
            "text_complete": sum(1 for v in corpus.values() if v["chars"] >= 40),
            "corroborated_by_two": sum(1 for v in corpus.values() if v["corroborating"]),
            "with_figure": sum(1 for v in corpus.values() if v["figure"]),
        },
    }
    with open(CORPUS, "w", encoding="utf-8") as fh:
        json.dump({str(k): corpus[k] for k in sorted(corpus)}, fh, ensure_ascii=False, indent=1)
    with open(META, "w", encoding="utf-8") as fh:
        json.dump(meta, fh, ensure_ascii=False, indent=1)
    if verbose:
        print(json.dumps(meta["counts"], ensure_ascii=False))
        print("problems:", problems)
    return corpus, meta


# --------------------------------------------------------------------------- #
# loading                                                                      #
# --------------------------------------------------------------------------- #
_cache = None


def load():
    global _cache
    if _cache is None:
        with open(CORPUS, encoding="utf-8") as fh:
            _cache = {int(k): v for k, v in json.load(fh).items()}
    return _cache


def meta():
    with open(META, encoding="utf-8") as fh:
        return json.load(fh)


def excerpt(n, limit=EXCERPT_CHARS):
    text = load()[n]["text"]
    return text if len(text) <= limit else text[:limit].rstrip() + "…"


def coverage_rows():
    """One tuple per article for the workbook's coverage map."""
    corpus = load()
    rows = []
    for n in range(1, ARTICLES_IN_LAW + 1):
        a = corpus[n]
        rows.append((n, a["path"], a["domain"], "Yes" if a["figure"] else "No",
                     excerpt(n), a["primary"], len(a["corroborating"]) + 1))
    return rows


def stats():
    corpus = load()
    m = meta()
    domains = {}
    for a in corpus.values():
        domains[a["domain"]] = domains.get(a["domain"], 0) + 1
    return {
        "articles": len(corpus),
        "text_complete": sum(1 for a in corpus.values() if a["chars"] >= 40),
        "corroborated_by_two_or_more": sum(1 for a in corpus.values() if a["corroborating"]),
        "with_statutory_figure": sum(1 for a in corpus.values() if a["figure"]),
        "domains": dict(sorted(domains.items(), key=lambda kv: -kv[1])),
        "sources": m["sources"],
    }


if __name__ == "__main__":
    if "--rebuild" in sys.argv:
        rebuild()
    print(json.dumps(stats(), ensure_ascii=False, indent=1))
