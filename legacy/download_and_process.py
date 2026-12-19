# рабочая версия, которая :
# - берет ссылки из фаила
# - качает их, сохраняет
# - обрабатывает сохраненки
# - соединяет в общий фаил.

import os
import requests
import pandas as pd
from urllib.parse import urlparse
import time

# Имя файла со ссылками
LINKS_FILE = 'links.txt'

def get_filename_from_url(url):
    """Извлекает имя файла из URL"""
    parsed_url = urlparse(url)
    basename = os.path.basename(parsed_url.path)
    if '.' in basename:
        return basename
    else:
        return f"downloaded_file_{int(time.time())}"

def download_file(url, folder='.'):
    """Скачивает один файл с отключённой SSL-проверкой"""
    try:
        requests.packages.urllib3.disable_warnings(
            requests.packages.urllib3.exceptions.InsecureRequestWarning
        )
        response = requests.get(url, stream=True, timeout=30, verify=False)
        response.raise_for_status()

        filename = None
        content_disposition = response.headers.get('content-disposition')
        if content_disposition:
            parts = content_disposition.split(';')
            for part in parts:
                if 'filename=' in part:
                    filename = part.split('=', 1)[1].strip().strip('"\'')
        
        if not filename:
            filename = get_filename_from_url(url)

        filepath = os.path.join(folder, filename)

        # Избегаем перезаписи
        counter = 1
        original_filepath = filepath
        while os.path.exists(filepath):
            name, ext = os.path.splitext(original_filepath)
            filepath = f"{name}_{counter}{ext}"
            counter += 1

        with open(filepath, 'wb') as f:
            for chunk in response.iter_content(chunk_size=8192):
                f.write(chunk)
        
        print(f"✅ Успешно скачан: {url} -> {os.path.basename(filepath)}")
        return True

    except Exception as e:
        print(f"❌ Ошибка при скачивании {url}: {e}")
        return False

def process_excel_files(folder):
    """Обрабатывает все Excel-файлы в папке"""
    file_list = os.listdir(folder)
    combined_data = pd.DataFrame()

    keywords = [
        'за расчетный период',
        'для совокупности  ГТП',
        'для ГТП',
        'участника оптового рынка',
        'Дифференцированная по зонам суток расчетного периода средневзвешенная нерегулируемая цена на электрическую энергию (мощность) на оптовом рынке по трем зонам суток:',
        'Дифференцированная по зонам суток расчетного периода средневзвешенная нерегулируемая цена на электрическую энергию (мощность) на оптовом рынке по двум зонам суток:',
        'Средневзвешенная нерегулируемая цена на электрическую энергию на оптовом рынке, определяемая для соответствующей зоны суток:',
        'Ночная зона',
        'Дневная зона',
        'Полупиковая зона',
        'Пиковая зона',
        'Дифференцированная по зонам суток расчетного периода средневзвешенная нерегулируемая цена на электрическую энергию на оптовом рынке, определяемая по результатам конкурентного отбора ценовых заявок на сутки вперед по двум зонам суток:',
        'Средневзвешенная нерегулируемая цена на мощность на оптовом рынке, руб/МВт'
    ]

    print(f"\n📂 Найдено {len(file_list)} файлов. Начинаю обработку...")

    for file_name in file_list:
        file_path = os.path.join(folder, file_name)

        if not os.path.isfile(file_path):
            continue
        if not (file_name.endswith(".xls") or file_name.endswith(".xlsx")):
            continue

        try:
            df = pd.read_excel(file_path)
            cols_to_drop = ['Unnamed: 2', 'Unnamed: 3', 'Unnamed: 4', 'Unnamed: 5']
            existing_cols = [col for col in cols_to_drop if col in df.columns]
            if existing_cols:
                df = df.drop(columns=existing_cols)

            df.replace('параметры за расчетный период', 'за расчетный период', inplace=True)

            if 'Unnamed: 0' in df.columns:
                df = df.dropna(subset=['Unnamed: 0'])
                df = df[df['Unnamed: 0'].isin(keywords)]
            else:
                print(f"❌ Столбец 'Unnamed: 0' отсутствует в файле: {file_name}. Пропускаем.")
                continue

            new_file_name = os.path.splitext(file_name)[0] + ".xlsx"
            new_file_path = os.path.join(folder, new_file_name)
            df.to_excel(new_file_path, index=False)

            if file_name.endswith(".xls"):
                os.remove(file_path)

            print(f"✅ Обработан: {new_file_name}")

            if 'Unnamed: 1' in df.columns:
                combined_data[new_file_name] = df['Unnamed: 1'].reset_index(drop=True)
            else:
                print(f"⚠️ В файле {new_file_name} нет столбца 'Unnamed: 1'. Пропущен при объединении.")

        except Exception as e:
            print(f"❌ Ошибка при обработке файла {file_name}: {e}")

    return combined_data

def main():
    # === Шаг 1: Определяем папку (текущая — где лежит скрипт) ===
    script_dir = os.path.dirname(os.path.abspath(__file__))
    links_path = os.path.join(script_dir, LINKS_FILE)

    print(f"📁 Все файлы будут сохранены и обработаны в папке:\n{script_dir}\n")

    # === Шаг 2: Скачивание файлов из links.txt ===
    if not os.path.exists(links_path):
        print(f"❌ Файл {LINKS_FILE} не найден в папке скрипта.")
        return

    with open(links_path, 'r', encoding='utf-8') as f:
        urls = [line.strip() for line in f if line.strip().startswith('http')]

    if not urls:
        print("❌ Нет ссылок для скачивания в файле links.txt.")
        return

    print(f"📥 Найдено {len(urls)} ссылок. Начинаю загрузку...\n")
    for url in urls:
        download_file(url, folder=script_dir)
        time.sleep(0.5)

    # === Шаг 3: Обработка всех Excel-файлов в той же папке ===
    combined_data = process_excel_files(script_dir)

    # === Шаг 4: Сохранение итогового файла ===
    if not combined_data.empty:
        output_file = os.path.join(script_dir, "combined_data.xlsx")
        combined_data = combined_data.drop(index=[18, 19, 20, 21], errors='ignore')
        combined_data.to_excel(output_file, index=False)
        print(f"\n📊 Обработка завершена. Итоговый файл: {output_file}")
    else:
        print("\n📭 Не удалось собрать данные для объединения.")

if __name__ == "__main__":
    main()