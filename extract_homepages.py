"""Extract comparable facts from the 8 homepage snapshots in raw/.

Output: homepages_2026-12-16.json and shop_comparison.csv
Everything is read from the page markup; nothing is typed in by hand.
"""
import csv, html, json, re
from collections import Counter

SHOPS = ["de", "at", "ch", "pl", "cz", "sk", "hu", "com.tr"]
COFFEE_URL = re.compile(r"kaffee|kawa|kava|kav|kave|kahve", re.I)
SEASON = re.compile(r"^(Weihnachten|Vánoce|Vianoce|Karácsony|Yılbaşı|Święta)$")
SALE = re.compile(r"^(Sale|Outlet|Slevy|Zľavy|İndirim|Výprodej|Výpredaj)$", re.I)
# word used in the footer link "cancel coffee subscription", per language
SUBSCRIPTION_WORD = {"de": "Kaffee-Abo", "at": "Kaffee-Abo", "ch": "Kaffee-Abo",
                     "pl": "subskrypcji na kawę", "cz": "předplatného kávy",
                     "sk": "kávového predplatného", "hu": "Kávé előfizetés",
                     "com.tr": "abonelik"}


def text(fragment):
    return re.sub(r"\s+", " ", html.unescape(re.sub(r"<[^>]+>", " ", fragment))).strip()


def extract(shop):
    page = open(f"raw/www.tchibo.{shop}.html", encoding="utf-8", errors="ignore").read()
    page = re.sub(r"<script.*?</script>", "", page, flags=re.S)
    r = {"shop": f"tchibo.{shop}"}
    r["language"] = re.search(r'<html[^>]*lang="([^"]+)"', page).group(1)
    r["promo_banner"] = text((re.findall(r'data-testid="promotion-long"[^>]*>(.*?)</strong>', page, re.S) or [""])[0])

    nav = re.search(r'class="desktop-nav".*?</nav>', page, re.S).group(0)
    items = [html.unescape(x).strip() for x in re.findall(r'class="ds-nav-item-content-text"[^>]*>([^<]+)<', nav)]
    r["menu_items"] = items
    r["menu_first_item"] = items[0]
    r["menu_sale_label"] = next((i for i in items if SALE.match(i)), "")
    r["menu_seasonal_item"] = next((i for i in items if SEASON.match(i)), "")

    # homepage sections: heading + the markup until the next heading
    heads = list(re.finditer(r'data-testid="teaser-head-heading"[^>]*>(.*?)</H2>', page, re.S | re.I))
    sections = []
    for n, m in enumerate(heads):
        end = heads[n + 1].start() if n + 1 < len(heads) else len(page)
        seg = page[m.end():end]
        links = re.findall(r'href="(/(?:c|categories|themeworlds|p)/[^"#?]+)', seg)
        coffee = sum(1 for l in links if COFFEE_URL.search(l))
        title = text(re.split(r"<p|<span", m.group(1))[0]) or text(m.group(1))
        sections.append({"heading": title, "links": len(links), "coffee_links": coffee})
    r["sections"] = sections
    r["n_sections"] = len(sections)
    first_coffee = next((i + 1 for i, s in enumerate(sections)
                         if s["links"] >= 3 and s["coffee_links"] / s["links"] >= 0.5), None)
    r["coffee_section_position"] = first_coffee
    r["coffee_section_heading"] = sections[first_coffee - 1]["heading"] if first_coffee else ""

    r["n_slider_teasers"] = len(re.findall(r'data-testid="teaser-slider-heading"', page))
    labels = re.findall(r'class="ds-banderole[^"]*"[^>]*data-variant="([^"]+)"[^>]*>.*?class="ds-banderole-text"[^>]*>(.*?)</span>', page, re.S)
    variants = Counter(v for v, _ in labels)
    r["promo_labels_sale"] = variants.get("sale", 0)
    r["promo_labels_tchibocard"] = variants.get("tchibo-card", 0)
    r["tchibocard_in_banner"] = "TchiboCard" in r["promo_banner"]
    r["top_label_texts"] = [t for t, _ in Counter(text(x) for _, x in labels).most_common(5)]

    body = text(page)
    r["subscription_cancel_link_in_footer"] = SUBSCRIPTION_WORD[shop] in body
    links = set(re.findall(r'href="(/[^"#?]+)"', page))
    r["subscription_teaser_on_homepage"] = any(re.search(r"kaffee-abo|subscription", l) and "newsletter" not in l for l in links)
    r["app_benefits_section"] = any(re.search(r"App", s["heading"]) for s in sections)
    return r


rows = [extract(s) for s in SHOPS]
json.dump(rows, open("homepages_2026-12-16.json", "w"), ensure_ascii=False, indent=1)
cols = ["shop", "language", "promo_banner", "menu_first_item", "menu_sale_label", "menu_seasonal_item",
        "n_sections", "coffee_section_position", "coffee_section_heading", "n_slider_teasers",
        "promo_labels_sale", "promo_labels_tchibocard", "tchibocard_in_banner",
        "subscription_cancel_link_in_footer", "subscription_teaser_on_homepage", "app_benefits_section"]
with open("shop_comparison.csv", "w", newline="", encoding="utf-8") as f:
    w = csv.DictWriter(f, fieldnames=cols, extrasaction="ignore")
    w.writeheader()
    w.writerows(rows)
for r in rows:
    print({k: r[k] for k in cols})
