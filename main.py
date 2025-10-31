from playwright.sync_api import sync_playwright
from openpyxl import Workbook
from urllib.parse import urljoin

def main():
    with sync_playwright() as p:
        browser = p.chromium.launch(headless=False)
        page = browser.new_page()
        page.goto("https://profiles.doe.mass.edu/search/search.aspx?leftNavId=11238")

        # Wait for the org type dropdown and select Public School
        page.wait_for_selector('#ctl00_ContentPlaceHolder1_orgtype')
        page.select_option('#ctl00_ContentPlaceHolder1_orgtype', label='Public School')
        print("Selected: Public School")

        # Click the 'More' button
        page.wait_for_selector('#ctl00_ContentPlaceHolder1_Button2')
        page.click('#ctl00_ContentPlaceHolder1_Button2')
        page.wait_for_load_state('networkidle')

        # Wait for Grades panel and select 09, 10, 11, 12
        page.wait_for_selector('#ctl00_ContentPlaceHolder1_GradesPanel')
        for checkbox_id in [
            '#ctl00_ContentPlaceHolder1_grades_10',  # 09
            '#ctl00_ContentPlaceHolder1_grades_11',  # 10
            '#ctl00_ContentPlaceHolder1_grades_12',  # 11
            '#ctl00_ContentPlaceHolder1_grades_13',  # 12
        ]:
            page.check(checkbox_id)
        print("Selected grades: 09, 10, 11, 12")

        # Click the 'Get Results' button
        page.wait_for_selector('#ctl00_ContentPlaceHolder1_btnGetOrgResultsMore')
        page.click('#ctl00_ContentPlaceHolder1_btnGetOrgResultsMore')
        page.wait_for_load_state('networkidle')
        print("Results loaded.")

        # Collect all school result links (skip anchors without href)
        page.wait_for_selector('table[width="600px"] .newblubg a[href]')
        links = page.eval_on_selector_all(
            'table[width="600px"] .newblubg a[href]',
            'els => els.map(e => ({ text: e.textContent.trim(), href: e.getAttribute("href") }))'
        )
        print(f"Found {len(links)} results")

        # Prepare workbook
        wb = Workbook()
        ws = wb.active
        ws['A1'] = 'School'
        ws['B1'] = 'Grants Coordinator'
        ws['C1'] = 'Email'

        # Visit each school link
        for link in links:
            school_name = link.get('text', '').strip()
            href = link.get('href') or ''
            if not href:
                continue
            target_url = urljoin(page.url, href)

            page.goto(target_url, wait_until='domcontentloaded')

            # Click People in left navigation (if present)
            try:
                page.wait_for_selector('#whiteboxLeft a:has-text("People")', timeout=10000)
                with page.expect_navigation(wait_until='domcontentloaded'):
                    page.locator('#whiteboxLeft a:has-text("People")').first.click()
            except Exception:
                # If no People tab, record N/A and continue
                ws.append([school_name, 'N/A', 'N/A'])
                continue

            # Extract Grants Coordinator from People table
            grants_name = None
            grants_email = None
            try:
                page.wait_for_selector('#whiteboxRight table.t_detail', timeout=15000)
                rows = page.locator('#whiteboxRight table.t_detail tr')
                for i in range(rows.count()):
                    cells = rows.nth(i).locator('td')
                    if cells.count() >= 3:
                        role = cells.nth(0).inner_text().strip()
                        if role.lower() == 'grants coordinator':
                            grants_name = cells.nth(1).inner_text().strip()
                            try:
                                grants_email = cells.nth(2).locator('a[href^="mailto:"]').first.inner_text().strip()
                            except Exception:
                                grants_email = ''
                            break
            except Exception:
                pass

            ws.append([
                school_name,
                grants_name or 'N/A',
                grants_email or 'N/A',
            ])
            print(f"Saved: {school_name}")

        wb.save('results.xlsx')
        print("Saved all results to results.xlsx")

        # input("Browser is open. Press Enter to close...")
        browser.close()

if __name__ == "__main__":
    main()