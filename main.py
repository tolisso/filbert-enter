from dataclasses import dataclass
from typing import List
from pathlib import Path
import time

from selenium import webdriver
from selenium.webdriver.common.by import By
from selenium.webdriver.chrome.options import Options

from openpyxl import Workbook
from openpyxl.styles import Font, Alignment
from openpyxl.utils import get_column_letter

@dataclass
class Item:
    name: str
    description: str
    price_cents: int


def format_money(cents: int) -> str:
    return f"{cents / 100:.2f}"


def create_order_xlsx(
    payment_information: str,
    shipment_information: str,
    tax_information: str,
    total_price_cents: int,
    items: List[Item],
    output_path: str = "order.xlsx",
) -> None:
    wb = Workbook()
    ws = wb.active
    ws.title = "Order"

    title_font = Font(bold=True)
    header_font = Font(bold=True)
    center = Alignment(horizontal="center", vertical="center")
    left = Alignment(horizontal="left", vertical="center")
    right = Alignment(horizontal="right", vertical="center")

    ws.merge_cells("A1:C1")
    ws["A1"] = "Order details"
    ws["A1"].font = title_font
    ws["A1"].alignment = center

    row = 3

    def write_label_value(label: str, value: str):
        nonlocal row
        ws.cell(row=row, column=1, value=label).font = header_font
        ws.cell(row=row, column=1).alignment = left
        ws.cell(row=row, column=2, value=value).alignment = left
        row += 1

    write_label_value("Payment information", payment_information)
    write_label_value("Shipment information", shipment_information)
    write_label_value("Tax", tax_information)
    ws.cell(row=row, column=1, value="Total price").font = header_font
    ws.cell(row=row, column=2, value=format_money(total_price_cents)).alignment = left
    row += 2

    headers = ["Name", "Description", "Price"]
    for col, header in enumerate(headers, start=1):
        cell = ws.cell(row=row, column=col, value=header)
        cell.font = header_font
        cell.alignment = left
    row += 1

    for item in items:
        ws.cell(row=row, column=1, value=item.name).alignment = left
        ws.cell(row=row, column=2, value=item.description).alignment = left
        ws.cell(row=row, column=3, value=item.price_cents / 100).alignment = right
        row += 1

    for col in range(1, 4):
        max_len = 0
        for r in ws.iter_rows(min_col=col, max_col=col):
            for cell in r:
                if cell.value is not None:
                    max_len = max(max_len, len(str(cell.value)))
        ws.column_dimensions[get_column_letter(col)].width = max_len + 2

    wb.save(output_path)


def main():
    project_root = Path(__file__).resolve().parent

    options = Options()
    prefs = {
        "download.default_directory": str(project_root),
        "profile.password_manager_leak_detection": False,
        "credentials_enable_service": False,
        "profile.password_manager_enabled": False,
    }
    options.add_experimental_option("prefs", prefs)

    driver = webdriver.Chrome(options=options)

    items: List[Item] = []

    try:
        driver.get("https://www.saucedemo.com")
        time.sleep(1)

        driver.find_element(By.CSS_SELECTOR, "input[data-test='username']").send_keys("standard_user")
        driver.find_element(By.CSS_SELECTOR, "input[data-test='password']").send_keys("secret_sauce")
        driver.find_element(By.CSS_SELECTOR, "#login-button").click()
        time.sleep(1)

        item_elements = driver.find_elements(By.CSS_SELECTOR, "[data-test='inventory-item-description']")
        for el in item_elements[:3]:
            name = el.find_element(By.CSS_SELECTOR, "[data-test='inventory-item-name']").text
            description = el.find_element(By.CSS_SELECTOR, "[data-test='inventory-item-desc']").text
            price_text = el.find_element(By.CSS_SELECTOR, "[data-test='inventory-item-price']").text
            price_cents = int(price_text.replace("$", "").replace(".", ""))
            el.find_element(By.CSS_SELECTOR, "button").click()
            time.sleep(1)
            items.append(Item(name=name, description=description, price_cents=price_cents))

        driver.find_element(By.CSS_SELECTOR, "[data-test='shopping-cart-link']").click()
        time.sleep(1)

        last_item_name = items[-1].name
        cart_items = driver.find_elements(By.CSS_SELECTOR, "[data-test^='inventory-item']")
        element_to_delete = None
        for el in cart_items:
            try:
                if el.find_element(By.CSS_SELECTOR, "[data-test='inventory-item-name']").text == last_item_name:
                    element_to_delete = el
                    break
            except Exception:
                pass

        if element_to_delete is not None:
            element_to_delete.find_element(By.CSS_SELECTOR, "button").click()
            time.sleep(1)
            items.pop()

        driver.find_element(By.CSS_SELECTOR, "[data-test='checkout']").click()
        time.sleep(1)

        driver.find_element(By.CSS_SELECTOR, "[data-test='firstName']").send_keys("Egor")
        driver.find_element(By.CSS_SELECTOR, "[data-test='lastName']").send_keys("Malko")
        driver.find_element(By.CSS_SELECTOR, "[data-test='postalCode']").send_keys("123456")
        driver.find_element(By.CSS_SELECTOR, "[data-test='continue']").click()
        time.sleep(1)

        payment_information = driver.find_element(By.CSS_SELECTOR, "[data-test='payment-info-value']").text
        shipment_information = driver.find_element(By.CSS_SELECTOR, "[data-test='shipping-info-value']").text
        tax_information = driver.find_element(By.CSS_SELECTOR, "[data-test='tax-label']").text.removeprefix("Tax: $")

        driver.find_element(By.CSS_SELECTOR, "[data-test='finish']").click()
        time.sleep(1)

        driver.find_element(By.CSS_SELECTOR, "[data-test='generate-pdf-order']").click()

        time.sleep(1)

        total_price_cents = sum(item.price_cents for item in items)
        create_order_xlsx(
            payment_information=payment_information,
            shipment_information=shipment_information,
            tax_information=tax_information,
            total_price_cents=total_price_cents,
            items=items,
            output_path="order.xlsx",
        )

    finally:
        driver.quit()


if __name__ == "__main__":
    main()