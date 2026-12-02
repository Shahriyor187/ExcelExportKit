from pathlib import Path
from playwright.sync_api import sync_playwright

def check_html(source: Path, out: Path):
    with sync_playwright() as p:
        browser = p.chromium.launch(headless=True, channel="chrome")
        page = browser.new_page(viewport={"width": 420, "height": 720})
        requests = []
        page.on("request", lambda request: requests.append(request.url))
        page.goto(source.resolve().as_uri())
        assert page.locator("h1").inner_text() == "Browser report"
        assert page.locator("tbody tr").count() == 100
        assert page.locator("tbody tr").first.locator("td").first.inner_text() == "Ўзбекистон"
        assert page.locator("tbody tr").nth(1).locator("td").first.inner_text() == "<script>window.fixtureExecuted=true</script>"
        assert page.locator("script, iframe, img, object").count() == 0
        assert page.evaluate("window.fixtureExecuted === undefined")
        assert page.locator("th").first.evaluate("(e) => getComputedStyle(e).backgroundColor") == "rgb(36, 70, 107)"
        assert page.locator("tbody tr").nth(1).evaluate("(e) => getComputedStyle(e).backgroundColor") == "rgb(241, 245, 249)"
        assert page.evaluate("document.documentElement.scrollWidth <= window.innerWidth")
        assert not any(url.startswith(("http:", "https:")) for url in requests)
        page.screenshot(path=str(out / (source.stem + "-mobile.png")), full_page=False)
        page.set_viewport_size({"width": 1280, "height": 900})
        page.screenshot(path=str(out / (source.stem + "-desktop.png")), full_page=False)
        page.emulate_media(media="print")
        assert page.locator("thead").evaluate("(e) => getComputedStyle(e).display") == "table-header-group"
        page.pdf(path=str(out / (source.stem + "-print.pdf")), format="A4", print_background=True)
        browser.close()

import json
import re
import subprocess
import sys
from PIL import Image

root = Path(sys.argv[1])
out = root / "rendered"
out.mkdir(exist_ok=True)

def run(args):
    return subprocess.check_output(args, text=True)

def info(pdf):
    result = run(["pdfinfo", str(pdf)])
    pages = int(re.search(r"^Pages:\s+(\d+)", result, re.M).group(1))
    size = re.search(r"^Page size:\s+([\d.]+) x ([\d.]+) pts", result, re.M)
    assert size, result
    return pages, tuple(float(x) for x in size.groups())

def page_text(pdf, page):
    return run(["pdftotext", "-layout", "-f", str(page), "-l", str(page), str(pdf), "-"])

def verify_pdf(pdf, name, word=False):
    pages, (width, height) = info(pdf)
    assert pages >= 2, (name, pages)
    assert abs(width-792) < 2 and abs(height-612) < 2, (name, width, height)
    all_text = run(["pdftotext", "-layout", str(pdf), "-"])
    for phrase in ("Professional report", "Quarterly results", "Ўзбекистон", "Row 100", "Internal report"):
        assert phrase in all_text, (name, phrase, all_text)
    # Check repeated headers on every printed page, and the footer text.
    for page in range(1, pages+1):
        text = page_text(pdf, page)
        assert "Name" in text and "Amount" in text and "Internal report" in text, (name, page, text)
        assert re.search(r"Page\s+"+str(page)+r"\s*/\s*"+str(pages)+r"(?!\d)", text), (name, page, text)
    if not word:
        fonts = run(["pdffonts", str(pdf)])
        assert any("yes" in line and re.search(r"\byes\s+(?:yes|no)\s+yes\b", line) for line in fonts.splitlines()[2:]), fonts
    subprocess.run(["pdftoppm", "-r", "110", "-png", str(pdf), str(out/name)], check=True)
    images = sorted(out.glob(name+"-*.png"))
    assert len(images) == pages, (name, len(images), pages)
    with Image.open(images[0]) as im:
        count = sum(1 for r,g,b in im.convert("RGB").getdata() if abs(r-36)<8 and abs(g-70)<8 and abs(b-107)<8)
    assert count > 100, (name, count)
    return {"pages":pages,"paperPoints":[width,height],"accentPixelsFirstPage":count,"textVerified":True}

report = {}
for name in ("plain", "styled"):
    report[name] = verify_pdf(root/(name+".pdf"), name)
subprocess.run(["libreoffice", "-env:UserInstallation="+(out/"lo-profile").resolve().as_uri(),
                "--headless", "--convert-to", "pdf", "--outdir", str(out), str(root/"word.docx")],
               check=True, timeout=90)
report["word"] = verify_pdf(out/"word.pdf", "word", word=True)
for name in ("buffered", "streaming"):
    check_html(root/(name+".html"), out)
    printed = out/(name+"-print.pdf")
    pages, _ = info(printed)
    assert pages >= 2, (name, pages)
    for page in range(1, pages+1):
        text = page_text(printed, page)
        assert "Name" in text and "Amount" in text, (name,page,text)
    assert "Row 100" in run(["pdftotext",str(printed),"-"])
    report[name] = {"printedPages":pages,"browserChecks":"passed"}
(out/"report.json").write_text(json.dumps(report,indent=2)+"\n")
print(json.dumps(report,indent=2))
