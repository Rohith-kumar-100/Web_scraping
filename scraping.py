
from playwright.sync_api import sync_playwright
from urllib.parse import urljoin
import pandas as pd


base_url= 'https://books.toscrape.com/'
with sync_playwright() as p:
    browser = p.chromium.launch(headless=True)
    page = browser.new_page()
    page.goto(base_url)
    page.wait_for_selector('ol.row li')
    products = []
    page_count = 1

    while True:

        books = page.query_selector_all('ol.row li')

        for book in books:
            name = book.query_selector('h3 a').get_attribute('title')
            price = book.query_selector('div p').inner_text().strip()


            href = book.query_selector('h3 a').get_attribute('href')
            unique_url = urljoin(page.url, href)

            products.append({
                'name': name,
                'price': price,
                'full_url': unique_url,
            })

        if page_count == 11:
            break

        next_button = page.query_selector('li.next a')
        if next_button:
            next_button.click()
            page.wait_for_selector('ol.row li')
            page_count += 1

        else:
            break


    for product in products:
        try:
            page.goto(product['full_url'], wait_until='domcontentloaded')
            page.wait_for_selector('div.product_main', timeout=5000)

            product['availability'] = page.query_selector('p.instock.availability').inner_text().strip()
        except Exception as e:
            print(f'error at {product["full_url"]}: {e}')
            product['availability'] = None
    browser.close()


df = pd.DataFrame(products)

df['price'] = df['price'].str.replace('£', '').astype(float)

with pd.ExcelWriter('books24.xlsx', engine='xlsxwriter') as writer:
    df.to_excel(writer, sheet_name='Sheet1', index=False)

    worksheet = writer.sheets['Sheet1']
    worksheet.set_column('A:A', 50)
    worksheet.set_column('B:B', 10)
    worksheet.set_column('C:C', 40)
    worksheet.set_column('D:D', 10)


