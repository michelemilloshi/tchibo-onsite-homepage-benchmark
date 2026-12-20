"""Download the homepage of 8 Tchibo country shops once, for a one-day snapshot.

Checks robots.txt before each request and waits between requests.
The on-site search (/search) is disallowed in robots.txt, so it is not used.
Raw HTML goes to raw/ and is not published.
"""
import os, time, urllib.request, urllib.robotparser

SHOPS = ["de", "at", "ch", "pl", "cz", "sk", "hu", "com.tr"]
UA = "Mozilla/5.0 (homepage snapshot for a job application work sample)"

os.makedirs("raw", exist_ok=True)
for shop in SHOPS:
    base = f"https://www.tchibo.{shop}/"
    rp = urllib.robotparser.RobotFileParser(base + "robots.txt")
    rp.read()
    if not rp.can_fetch(UA, base):
        print(shop, "homepage not allowed by robots.txt, skipped")
        continue
    req = urllib.request.Request(base, headers={"User-Agent": UA})
    html = urllib.request.urlopen(req, timeout=30).read()
    with open(f"raw/www.tchibo.{shop}.html", "wb") as f:
        f.write(html)
    print(shop, len(html), "bytes")
    time.sleep(2)
