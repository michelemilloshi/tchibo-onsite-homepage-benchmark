# Tchibo onsite homepage benchmark: 8 country shops, 16 December 2026

**View the table in your browser:** [Google Sheets (view only)](https://docs.google.com/spreadsheets/d/1QC-RJEI2q1Cp8fp82NazuHOzofntUI7OworkmPWWQSk/edit?usp=sharing)

A one-day comparison of how the Tchibo online shops in Germany, Austria, Switzerland, Poland, Czechia, Slovakia, Hungary and Turkey present the shop, the assortment and promotions on their homepage. I built it as a work sample for the Tchibo Internship E-Commerce Onsite International.

The same file is in this repository: `tchibo_onsite_homepage_benchmark.xlsx`. It has four sheets:
- **Summary**: the main numbers, as formulas on the comparison sheet.
- **Shop comparison**: one row per shop, with the original wording and an English translation.
- **Ideas to test**: three ideas, each with what I saw, how to measure it and what I could not check.
- **Method & limits**: how the data was collected and the limits of the comparison.

## What I found
- **Coffee subscription.** 7 of 8 shops offer a coffee subscription: their footer has a "cancel coffee subscription" link. Only tchibo.de promotes it on the homepage ("10% discount & free delivery in the coffee subscription").
- **TchiboCard.** 4 shops (AT, CZ, SK, HU) use the TchiboCard loyalty card in homepage promotions. DE, CH, PL and TR do not.
- **Seasonal menu entry.** 5 shops (CH, CZ, SK, HU, TR) add Christmas or New Year to the main menu. DE, AT and PL show Christmas only in homepage sections.
- **Coffee section.** In 6 shops the coffee section comes right after the first homepage section. On tchibo.de and tchibo.ch it comes fourth, after the Christmas and theme sections.
- **Menu wording.** The same menu slot is worded differently by country. The first item is "Theme worlds" in DE, AT and CH, "Collections" in PL, CZ and SK, and "Weekly offer" in HU. The sale entry is "Sale", "Outlet" or "Discounts".

## How it works
1. `fetch_homepages.py` downloads each homepage once. It checks robots.txt before each request and waits 2 seconds between requests. The raw HTML is not published.
2. `extract_homepages.py` reads the page markup and writes `homepages_2026-12-16.json` and `shop_comparison.csv`:
   - promo banner;
   - desktop main menu;
   - section headings;
   - slider teasers;
   - sale and TchiboCard labels;
   - footer links.
3. `make_xlsx.py` builds the Excel file. The English translations are written in this script, with Claude.

The scripts were written with Claude Code.

## Limits
- **One day only, in Advent.** Banners and labels change every day.
- **Desktop page only.** I saw the page as a script receives it, without login or cookies. Mobile, the app and personalised content can differ.
- **No traffic, click or sales data.** The ideas are hypotheses to test, not results.
- **On-site search not tested.** `/search` is disallowed in robots.txt.
- **Subscription conditions not checked.** The subscription is detected from the footer link, so I did not check its conditions in each country.
- **Translations by Claude.** I do not speak Polish, Czech, Slovak, Hungarian or Turkish.
