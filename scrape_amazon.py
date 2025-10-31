from playwright.sync_api import sync_playwright
from openpyxl import Workbook

def main():
    with sync_playwright() as p:
        browser = p.chromium.launch(headless=False)
        page = browser.new_page()
        page.goto("https://www.amazon.com/s?k=wireless+mouse")
        page.wait_for_load_state("domcontentloaded")

        page.wait_for_selector('[data-component-type="s-search-result"]', timeout=60000)

        items = page.locator('[data-component-type="s-search-result"]')
        count = items.count()
        results = []
        for i in range(count):
            container = items.nth(i).locator('.puisg-col-inner')
            # Title
            try:
                title = container.locator('[data-cy="title-recipe"] h2 span').first.inner_text(timeout=1000).strip()
            except Exception:
                continue
            # Price (look for price recipe span under .a-offscreen)
            price = "N/A"
            try:
                price = container.locator('[data-cy="price-recipe"] .a-price .a-offscreen').first.inner_text(timeout=800).strip()
            except Exception:
                try:
                    # Fallback: any visible price
                    price = container.locator('.a-price .a-offscreen').first.inner_text(timeout=400).strip()
                except Exception:
                    pass
            results.append((title, price))
        print(f"Found {len(results)} items.")
        for title, price in results:
            print(f"{title} - {price}")
        wb = Workbook()
        ws = wb.active
        ws['A1'] = "Title"
        ws['B1'] = "Price"
        for i, (title, price) in enumerate(results, start=2):
            ws[f'A{i}'] = title
            ws[f'B{i}'] = price
        wb.save("output.xlsx")
        browser.close()

if __name__ == "__main__":
    main()