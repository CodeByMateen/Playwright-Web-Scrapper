from playwright.sync_api import sync_playwright

def main():
    with sync_playwright() as p:
        browser = p.chromium.launch(headless=False)
        page = browser.new_page()
        page.goto("https://www.amazon.com/s?k=wireless+mouse")
        page.wait_for_load_state("domcontentloaded")
        title = page.title()
        print(title)
        # Save full page layout to HTML
        html = page.content()
        with open('page.html', 'w', encoding='utf-8') as f:
            f.write(html)
        browser.close()

if __name__ == "__main__":
    main()