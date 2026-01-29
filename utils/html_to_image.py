import os
import tempfile
from playwright.sync_api import sync_playwright

def render_html_to_png(html_content: str, out_path: str, selector: str = ".wrap",
                       viewport_width: int = 1400):
    """
    Render HTML string jadi PNG screenshot.
    selector: elemen yang mau di-screenshot (biar crop pas tabel/card).
    """
    with tempfile.NamedTemporaryFile(delete=False, suffix=".html", mode="w", encoding="utf-8") as f:
        f.write(html_content)
        temp_html_path = f.name

    file_url = f"file://{temp_html_path}"

    with sync_playwright() as p:
        browser = p.chromium.launch()
        page = browser.new_page(viewport={"width": viewport_width, "height": 900})
        page.goto(file_url, wait_until="networkidle")

        loc = page.locator(selector).first
        loc.wait_for(state="visible")

        loc.screenshot(path=out_path)

        browser.close()

    try:
        os.remove(temp_html_path)
    except Exception:
        pass

    return out_path
