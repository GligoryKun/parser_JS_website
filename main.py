from selenium import webdriver
from selenium.webdriver.chrome.service import Service
from selenium.webdriver.common.by import By
from selenium.webdriver.support.ui import WebDriverWait
from selenium.webdriver.support import expected_conditions as EC
from webdriver_manager.chrome import ChromeDriverManager

from winotify import Notification, audio
from time import sleep
from pathlib import Path
from openpyxl import Workbook
from openpyxl.styles import Font, PatternFill, Alignment, Border, Side
import json
import csv
import logging

def create_path_folder():
    folder_data = Path.cwd() / "data_files/"
    folder_log = Path.cwd() / "data_log/"
    try:
        folder_data.mkdir(exist_ok=True)
        folder_log.mkdir(exist_ok=True)
    except Exception as E:
        logging.error(E)

    return folder_data, folder_log

folder_data, folder_log = create_path_folder()

def show_toast(title, msg): # f for not.
    toast = Notification(app_id="Парсер", title=title, msg=msg)
    toast.set_audio(audio.Default, loop=False)
    toast.show()

logging.basicConfig(
    filename= folder_log / 'logging_1.log',
    level=logging.INFO,
    format='%(asctime)s - %(levelname)s - %(message)s',
    encoding='utf-8'
)

show_toast("Парсер", "Программа запущена! Подождите пока не появится уведомление о завершении программы!")

def parser():
    logging.info('The parser is starting')

    options = webdriver.ChromeOptions()

    options.add_argument("--headless=new")
    options.add_argument("--window-size=1920,1080")
    options.add_argument("--disable-blink-features=AutomationControlled")
    options.add_argument("--disable-background-timer-throttling")
    options.add_argument("--disable-renderer-backgrounding")
    options.add_argument("--disable-backgrounding-occluded-windows")
    options.add_argument(f"--user-agent={'Mozilla/5.0 (Windows NT 10.0; Win64; x64) AppleWebKit/537.36 (KHTML, like Gecko) Chrome/117.0 Safari/537.36'}")

    driver = webdriver.Chrome(service=Service(ChromeDriverManager().install()), options=options)

    data_xlsx = [["Название", "скидка", "цена", "брэнд", "оценка", "ссылка"]]
    data_csv = []
    data_json = []

    try:
        link_base = "https://www.wildberries.ru/catalog/aksessuary/bizhuteriya/znachki"
        page = 1

        for i in range(3): # pages
            if "?" in link_base:
                link =  f"{link_base}&page={page}"
            else:
                link =  f"{link_base}?page={page}"
            driver.get(link)
            page += 1

            # scrolling
            last_height = driver.execute_script('return document.body.scrollHeight')
            while True:
                driver.execute_script('window.scrollTo(0, document.body.scrollHeight);')
                sleep(2)
                new_height = driver.execute_script('return document.body.scrollHeight')
                if last_height == new_height:
                    break
                last_height = new_height

            WebDriverWait(driver, 20).until(
                EC.presence_of_element_located((By.CSS_SELECTOR, '.product-card__wrapper.enable-swipe-mobile'))
            )

            cards = driver.find_elements(By.CSS_SELECTOR, '.product-card__wrapper.enable-swipe-mobile')

            for card in cards:
                try:
                    name = card.find_element(By.CSS_SELECTOR, 'span.product-card__name').text.strip()
                    name = name.replace('/','').replace(',','')
                    name = name.strip()
                except:
                    name = 'Не указано'
                try:
                    discount = card.find_element(By.CSS_SELECTOR, 'p.product-card__tip.product-card__tip--sale').text.strip()
                except:
                    discount = 'Без скидки(неизвестно)'
                try:
                    price = card.find_element(By.CSS_SELECTOR, '.price__lower-price.wallet-price').text.strip()
                except:
                    price = 'Не указано'
                try:
                    brand = card.find_element(By.CSS_SELECTOR, '.product-card__brand').text.strip()
                except:
                    brand = 'Не указано'
                try:
                    rating = card.find_element(By.CSS_SELECTOR, '.address-rate-mini.address-rate-mini--sm').text.strip()
                except:
                    rating = 'Не указано'
                try:
                    link = card.find_element(By.CSS_SELECTOR, 'a').get_attribute('href')
                except:
                    link = 'Не указано'

                data_xlsx.append([name, discount, price, brand, rating, link])
                data_csv.append([name, discount, price, brand, rating, link])
                data_json.append({'name':name, 'discount':discount, 'price':price, 'brand':brand, 'rating':rating, 'link':link})

    except Exception as E:
        logging.error(f'ERROR {E}')
        driver.quit()

    return data_xlsx, data_csv, data_json


def save_csv(file_path, data):
    file = file_path / 'parser_1.csv'
    with open(file, 'w', newline='', encoding='utf-8') as f:
        writer = csv.writer(f)
        writer.writerows([["Название", "скидка", "цена", "брэнд", "оценка", "ссылка"]])
        writer.writerows(data)

def save_json(file_path, data):
    file = file_path / 'parser_1.json'
    with open(file, 'w', encoding="utf-8") as f:
        json.dump(data, f, ensure_ascii=False, indent=4)

def save_excel(file_path,data):
    wb = Workbook()
    ws = wb.active
    ws.title = "Данные"
    file = file_path / 'parser_1.xlsx'

    for row in data:
        ws.append(row)

    header_fill = PatternFill(fill_type="solid", start_color="A7C4E0", end_color="A7C4E0")
    header_font = Font(bold=True, color="FFFFFF", size=12)
    header_align = Alignment(horizontal="center", vertical="center")
    font = Font(bold=False, color="000000", size=12)
    fill = PatternFill(fill_type="solid", start_color="FFD1D1", end_color="FFD1D1")
    thin = Side(border_style="thin", color="7F7F7F")
    border = Border(top=thin, left=thin, right=thin, bottom=thin)

    for cell in ws[1]:
        cell.fill = header_fill
        cell.font = header_font
        cell.alignment = header_align
        cell.border = border

    for row in ws.iter_rows(min_row=2):
        for cell in row:
            cell.font
            cell.fill = fill
            cell.border = border
            cell.alignment = Alignment(vertical="center")

    ws.row_dimensions[1].height = 28

    ws.column_dimensions["A"].width = 70
    ws.column_dimensions["B"].width = 18
    ws.column_dimensions["C"].width = 12
    ws.column_dimensions["D"].width = 20
    ws.column_dimensions["E"].width = 12
    ws.column_dimensions["F"].width = 55

    wb.save(file)

if __name__ == '__main__':
    data_xlsx, data_csv, data_json = parser()
    save_excel(folder_data, data_xlsx)
    save_csv(folder_data, data_csv)
    save_json(folder_data, data_json)
    logging.info('Parsing id finished')

    show_toast("Парсер", "Работа программы завершена!")


# pyinstaller --onefile --noconsole --add-data "data_files;data_files"  file_name.py
# .exe
# gurivake

