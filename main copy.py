from playwright.sync_api import sync_playwright
from openpyxl import Workbook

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
        print("Clicked Get Results.")

        # Click the first results-row link that actually has an href (skip <a name="A">)
        page.wait_for_selector('table[width="600px"] .newblubg a[href]', timeout=60000)
        first_result = page.locator('table[width="600px"] .newblubg a[href]').first
        link_text = first_result.inner_text(timeout=5000)
        clicked_school_name = link_text.strip()
        first_result.scroll_into_view_if_needed()
        with page.expect_navigation(wait_until='domcontentloaded'):
            first_result.click(force=True)
        print(f"Opened first result: {link_text}")

        # Click People in left navigation
        page.wait_for_selector('#whiteboxLeft')
        people_link = page.locator('#whiteboxLeft a:has-text("People")').first
        with page.expect_navigation(wait_until='domcontentloaded'):
            people_link.click()
        print("Opened People tab")

        # Use the clicked link text as the school/district name
        school_name = clicked_school_name

        # Find Grants Coordinator row in People table
        page.wait_for_selector('#whiteboxRight table.t_detail')
        rows = page.locator('#whiteboxRight table.t_detail tr')
        grants_name = None
        grants_email = None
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

        print(f"School: {school_name}")
        if grants_name:
            print(f"Grants Coordinator: {grants_name} | Email: {grants_email}")
        else:
            print("Grants Coordinator: Not found")

        # Save to Excel
        wb = Workbook()
        ws = wb.active
        ws['A1'] = 'School'
        ws['B1'] = 'Grants Coordinator'
        ws['C1'] = 'Email'
        ws.append([
            school_name,
            grants_name or 'N/A',
            grants_email or 'N/A',
        ])
        wb.save('results.xlsx')
        print("Saved to results.xlsx")

        input("Browser is open. Press Enter to close...")
        browser.close()

if __name__ == "__main__":
    main()