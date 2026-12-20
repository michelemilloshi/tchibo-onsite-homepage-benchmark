"""Build tchibo_onsite_homepage_benchmark.xlsx from homepages_2026-12-16.json.

English translations are written by hand (with Claude) and marked as such.
Summary numbers are Excel formulas on the 'Shop comparison' sheet.
"""
import json
from openpyxl import Workbook
import re, shutil, zipfile
from math import ceil
from xml.sax.saxutils import escape
from openpyxl.styles import Alignment, Border, Font, PatternFill, Side
from openpyxl.utils import get_column_letter

rows = json.load(open("homepages_2026-12-16.json", encoding="utf-8"))

EN = {  # translations (Claude), checked against the original wording
    "promo_banner": {
        "tchibo.de": "Today 10% extra off the Advent SALE & 15% off roasted. coffees*",
        "tchibo.at": "2+1 FREE with your TchiboCard on all Tchibo Espresso & Caffè Crema varieties*",
        "tchibo.ch": "Tchibo Advent calendar: getting cosy, underwear & homewear for everyone!",
        "tchibo.pl": "Winter makeovers: 10% off from 99 PLN, 15% from 199 PLN, 20% from 299 PLN",
        "tchibo.cz": "Advent calendar: 15% off* men's and sports clothing",
        "tchibo.sk": "Christmas surprise: 25% off",
        "tchibo.hu": "Our Advent offer: -25% on marked Christmas decorations with the TchiboCard loyalty card",
        "tchibo.com.tr": "A new deal awaits you every day in December!",
    },
    "menu_first_item": {"Themenwelten": "Theme worlds", "Kolekcje Tchibo": "Tchibo collections",
                        "Přehled kolekcí": "Collections overview", "Prehľad kolekcií": "Collections overview",
                        "Heti ajánlat": "Weekly offer", "Tema": "Theme"},
    "menu_sale_label": {"Sale": "Sale", "Outlet": "Outlet", "Slevy": "Discounts", "Zľavy": "Discounts",
                        "İndirim": "Discount"},
    "menu_seasonal_item": {"Weihnachten": "Christmas", "Vánoce": "Christmas", "Vianoce": "Christmas",
                           "Karácsony": "Christmas", "Yılbaşı": "New Year", "": ""},
    "coffee_section_heading": {
        "Der schnelle Weg zu Ihrem Lieblingskaffee": "The quick way to your favourite coffee",
        "Jak kawa, to Tchibo!": "If coffee, then Tchibo!",
        "Vše pro kávové chvíle doma": "Everything for coffee moments at home",
        "Všetko pre milovníkov kvalitnej kávy": "Everything for lovers of quality coffee",
        "Kávé kiválasztása és megrendelése": "Choose and order coffee",
        "Hemen sipariş ver": "Order now"},
    "labels": {
        "tchibo.de": "Deals of the week; Code: XMAS16; Tchibo Advent calendar",
        "tchibo.at": "SALE; Deals of the week; Up to 50% off",
        "tchibo.ch": "SALE; All items heavily reduced; Christmas discount",
        "tchibo.pl": "OUTLET; Offers of the week; Up to 20% off",
        "tchibo.cz": "SALE; Offer valid until 3 January 2027!; Offer of the week",
        "tchibo.sk": "Discounts; Top offer of the week; Valid only until TODAY!",
        "tchibo.hu": "OUTLET; Offers of the week; Our Advent offer",
        "tchibo.com.tr": "DISCOUNT; Add colour to the New Year!; Esperto as a gift with 8 packs of Barista coffee beans",
    },
}

F = "Arial"
BASE, BOLD = Font(name=F, size=10), Font(name=F, size=10, bold=True)
HEAD_FONT = Font(name=F, size=10, bold=True, color="FFFFFF")
HEAD_FILL = PatternFill("solid", fgColor="1F3864")
YES_FILL = PatternFill("solid", fgColor="C6EFCE")
LINE = Border(bottom=Side(style="thin", color="D9D9D9"))
WRAP = Alignment(wrap_text=True, vertical="top")
CENTER = Alignment(horizontal="center", vertical="top", wrap_text=True)


def style(ws, widths, first_bold=True):
    for i, w in enumerate(widths, 1):
        ws.column_dimensions[get_column_letter(i)].width = w
    for row in ws.iter_rows():
        lines = 1
        for c in row:
            w = widths[c.column - 1]
            if c.row == 1:
                c.font, c.fill, c.alignment = HEAD_FONT, HEAD_FILL, Alignment(wrap_text=True, vertical="center")
                continue
            c.font = BOLD if (first_bold and c.column == 1) else BASE
            short = isinstance(c.value, (int, float)) or c.value in ("Yes", "No") or (isinstance(c.value, str) and len(c.value) <= 4)
            c.alignment = CENTER if short else WRAP
            c.border = LINE
            if c.value == "Yes":
                c.fill = YES_FILL
            if isinstance(c.value, str) and not c.value.startswith("="):
                lines = max(lines, ceil(max(len(c.value), 1) / (w * 1.25)))
        ws.row_dimensions[row[0].row].height = 42 if row[0].row == 1 else max(18, 13.5 * lines + 6)
    ws.freeze_panes = "B2"


wb = Workbook()

# --- Shop comparison -------------------------------------------------------
cmp_ = wb.active
cmp_.title = "Shop comparison"
head = ["Shop", "Language", "Promo banner (original)", "Promo banner (English)",
        "Menu: first item", "Menu: sale entry", "Menu: seasonal entry",
        "Homepage sections", "Position of coffee section", "Coffee section heading (English)",
        "Slider teasers", "Sale labels", "TchiboCard labels", "TchiboCard in banner",
        "Coffee subscription: cancel link in footer", "Coffee subscription: teaser on homepage",
        "App benefits section", "Top labels (English)"]
cmp_.append(head)
for r in rows:
    s = r["shop"]
    cmp_.append([
        s, r["language"], r["promo_banner"], EN["promo_banner"][s],
        f'{r["menu_first_item"]} ({EN["menu_first_item"][r["menu_first_item"]]})',
        f'{r["menu_sale_label"]} ({EN["menu_sale_label"][r["menu_sale_label"]]})',
        f'{r["menu_seasonal_item"]} ({EN["menu_seasonal_item"][r["menu_seasonal_item"]]})' if r["menu_seasonal_item"] else "",
        r["n_sections"], r["coffee_section_position"],
        EN["coffee_section_heading"][r["coffee_section_heading"]],
        r["n_slider_teasers"], r["promo_labels_sale"], r["promo_labels_tchibocard"],
        "Yes" if r["tchibocard_in_banner"] else "No",
        "Yes" if r["subscription_cancel_link_in_footer"] else "No",
        "Yes" if r["subscription_teaser_on_homepage"] else "No",
        "Yes" if r["app_benefits_section"] else "No",
        EN["labels"][s]])
style(cmp_, [15, 9, 34, 34, 26, 18, 18, 11, 11, 30, 9, 9, 11, 11, 15, 15, 11, 40])
n = len(rows) + 1
R = f"'Shop comparison'!"

# --- Summary -----------------------------------------------------------------
sm = wb.create_sheet("Summary", 0)
sm.sheet_view.showGridLines = False
summary = [
    ("Tchibo country shops compared (homepage, 16 Dec 2026)", f"=COUNTA({R}A2:A{n})", "Rows in Shop comparison"),
    ("Shops with a coffee subscription (cancel link in footer)", f'=COUNTIF({R}O2:O{n},"Yes")', "Column O"),
    ("...of which promote it on the homepage", f'=COUNTIF({R}P2:P{n},"Yes")', "Column P (only tchibo.de)"),
    ("Shops using the TchiboCard in homepage promotions", f'=SUMPRODUCT(--((({R}M2:M{n})>0)+({R}N2:N{n}="Yes")>0))', "Column M > 0 or column N = Yes"),
    ("Shops with a seasonal entry in the main menu", f'=COUNTIF({R}G2:G{n},"?*")', "Column G not empty"),
    ("Shops with the coffee section right after the first section", f"=COUNTIF({R}I2:I{n},2)", "Column I = 2"),
    ("Average slider teasers on the homepage", f"=ROUND(AVERAGE({R}K2:K{n}),1)", "Column K"),
    ("Slider teasers on tchibo.de", f"=INDEX({R}K2:K{n},MATCH(\"tchibo.de\",{R}A2:A{n},0))", "Column K, tchibo.de"),
]
sm["A1"] = "Tchibo onsite homepage benchmark: 8 country shops"
sm["A1"].font = Font(name=F, size=15, bold=True, color="1F3864")
sm["A2"] = "Work sample for the Tchibo Internship E-Commerce Onsite International. Homepages read on 16 December 2026."
sm["A2"].font = Font(name=F, size=10, italic=True, color="595959")
r0 = 4
for j, h in enumerate(["What was checked", "Result", "Where it comes from"], 1):
    c = sm.cell(r0, j, h)
    c.font, c.fill, c.alignment = HEAD_FONT, HEAD_FILL, Alignment(vertical="center")
sm.row_dimensions[r0].height = 22
for k, (label, formula, src) in enumerate(summary, r0 + 1):
    a, b, c = sm.cell(k, 1, label), sm.cell(k, 2, formula), sm.cell(k, 3, src)
    a.font, b.font, c.font = BASE, Font(name=F, size=11, bold=True), Font(name=F, size=9, color="7F7F7F")
    b.alignment = Alignment(horizontal="center")
    for x in (a, b, c):
        x.border = LINE
    sm.row_dimensions[k].height = 18
k = r0 + len(summary) + 2
sm.cell(k, 1, "HOW TO READ THIS FILE").font = Font(name=F, size=10, bold=True, color="1F3864")
for t in ["Shop comparison: one row per shop, original wording with an English translation.",
          "Ideas to test: three ideas, each with what I saw, how to measure it and what I could not check.",
          "Method & limits: how the data was collected and what it cannot show."]:
    k += 1
    sm.cell(k, 1, "• " + t).font = BASE
k += 1
c = sm.cell(k, 1, "• Scripts, raw data and README: https://github.com/michelemilloshi/tchibo-onsite-homepage-benchmark")
c.hyperlink, c.font = "https://github.com/michelemilloshi/tchibo-onsite-homepage-benchmark", Font(name=F, size=10, color="0563C1", underline="single")
sm.column_dimensions["A"].width = 60
sm.column_dimensions["B"].width = 12
sm.column_dimensions["C"].width = 36

# --- Ideas to test -------------------------------------------------------------
idea = wb.create_sheet("Ideas to test")
idea.append(["#", "What I saw", "Idea to test", "How to measure", "What I could not check"])
idea.append([1, "7 of 8 shops offer a coffee subscription (cancel link in the footer). Only tchibo.de promotes it on the homepage: '10% discount & free delivery in the coffee subscription'.",
             "Run the tchibo.de subscription teaser in the coffee section of one other shop, for example tchibo.at or tchibo.cz, for 4 weeks.",
             "Subscription starts from the homepage, clicks on the teaser, against the 4 weeks before.",
             "Whether the subscription has the same conditions in every country; traffic and subscription numbers."])
idea.append([2, "4 of 8 shops (AT, CZ, SK, HU) use the TchiboCard loyalty card in homepage promotions; DE, CH, PL and TR do not.",
             "Compare card-only promotions with open promotions in a shop that runs both, and share the result with the other markets.",
             "Conversion rate and basket value of card holders vs. other buyers during each promotion; new card sign-ups.",
             "Whether the TchiboCard exists in every country; results of past promotions."])
idea.append([3, "5 of 8 shops (CH, CZ, SK, HU, TR) add Christmas or New Year to the main menu; DE, AT and PL show Christmas only in homepage sections.",
             "Before the next season, compare menu clicks on the seasonal entry with clicks on the Christmas section, and pick one template for all shops.",
             "Clicks per entry point and revenue of seasonal categories, December 2026.",
             "Mobile menu (this snapshot is the desktop menu); click data."])
style(idea, [4, 48, 44, 40, 40], first_bold=False)

# --- Method & limits -------------------------------------------------------------
ml = wb.create_sheet("Method & limits")
ml.append(["Topic", "Detail"])
for row in [
    ("Question", "How do the Tchibo country shops present the shop, the assortment and promotions on the homepage, and what could one market learn from another?"),
    ("Data", "Homepage of 8 shops (tchibo.de, .at, .ch, .pl, .cz, .sk, .hu, .com.tr), downloaded once on 16 Dec 2026 with fetch_homepages.py."),
    ("Extraction", "extract_homepages.py reads the page markup: promo banner, desktop main menu, homepage section headings, slider teasers, promo labels (sale / TchiboCard), footer links. Nothing is typed in by hand."),
    ("Translations", "English translations of banners, menu entries and labels were written with Claude; I do not speak Polish, Czech, Slovak, Hungarian or Turkish."),
    ("Limit 1", "One day only, in the Advent season: banners and labels change every day."),
    ("Limit 2", "Desktop page as served to a script, without cookies or login. Mobile, the app and personalised content can differ."),
    ("Limit 3", "No traffic, click or sales data: every idea is a hypothesis to test, not a result."),
    ("Limit 4", "On-site search was not tested: /search is disallowed in robots.txt, so the script does not call it."),
    ("Limit 5", "The coffee subscription is detected from the footer link 'cancel coffee subscription'. Conditions per country were not checked."),
    ("Limit 6", "The coffee section is the first homepage section where at least half of the links (and at least 3) go to coffee pages."),
]:
    ml.append(list(row))
style(ml, [16, 110])

# Cached results: openpyxl saves formulas without results, so Quick Look, Numbers or a browser preview
# would show 0 or blank. The same results are computed here and stored next to each formula.
tc = sum(1 for r in rows if r["promo_labels_tchibocard"] > 0 or r["tchibocard_in_banner"])
RESULTS = [len(rows), sum(bool(r["subscription_cancel_link_in_footer"]) for r in rows),
           sum(bool(r["subscription_teaser_on_homepage"]) for r in rows), tc,
           sum(bool(r["menu_seasonal_item"]) for r in rows), sum(r["coffee_section_position"] == 2 for r in rows),
           round(sum(r["n_slider_teasers"] for r in rows) / len(rows), 1),
           next(r["n_slider_teasers"] for r in rows if r["shop"] == "tchibo.de")]
CACHE = {f"B{k}": v for k, v in enumerate(RESULTS, r0 + 1)}

OUT = "tchibo_onsite_homepage_benchmark.xlsx"
wb.save(OUT)
summary_file = f"xl/worksheets/sheet{wb.sheetnames.index('Summary') + 1}.xml"
tmp = OUT + ".tmp"
with zipfile.ZipFile(OUT) as zin, zipfile.ZipFile(tmp, "w", zipfile.ZIP_DEFLATED) as zout:
    for item in zin.infolist():
        data = zin.read(item.filename)
        if item.filename == summary_file:
            xml = data.decode("utf-8")
            for ref, val in CACHE.items():
                pat = re.compile(r'<c r="%s"( s="\d+")?><f>(.*?)</f><v ?/>' % ref)
                xml, n_ = pat.subn(lambda m: f'<c r="{ref}"{m.group(1) or ""}><f>{m.group(2)}</f><v>{escape(str(val))}</v>', xml)
                assert n_ == 1, ref
            data = xml.encode("utf-8")
        zout.writestr(item, data)
shutil.move(tmp, OUT)
print("saved", RESULTS)
