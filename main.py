import tkinter as tk
from tkinter import filedialog, messagebox, scrolledtext
import subprocess
import sys
import shutil
from difflib import SequenceMatcher
from docx import Document
import csv
from openai import OpenAI
import pandas as pd
import os
import json
from pathlib import Path

CONFIG_FILE = "config.json"

def load_config():
    if Path(CONFIG_FILE).exists():
        with open(CONFIG_FILE, "r", encoding="utf-8") as f:
            return json.load(f)
    return {"api_key": "", "accreditation_path": "ОБЛАСТЬ АККРЕДИТАЦИИ.xlsx", "docx_folder": "word"}

def save_config(cfg):
    with open(CONFIG_FILE, "w", encoding="utf-8") as f:
        json.dump(cfg, f, ensure_ascii=False, indent=4)



class App:
    def __init__(self, root):
        self.root = root
        root.title("Проверка макетов")
        root.geometry("750x600")

        self.cfg = load_config()

        tk.Label(root, text="API ключ  (https://aitunnel.ru/panel/keys):").pack(anchor="w", padx=10, pady=(10, 0))
        self.api_entry = tk.Entry(root, width=80)
        self.api_entry.insert(0, self.cfg.get("api_key", ""))
        self.api_entry.pack(padx=10, pady=5)

        tk.Label(root, text="Папка с макетами (формат docx):").pack(anchor="w", padx=10)
        folder_frame = tk.Frame(root)
        folder_frame.pack(fill="x", padx=10)
        self.docx_entry = tk.Entry(folder_frame, width=60)
        self.docx_entry.insert(0, self.cfg.get("docx_folder", "word"))
        self.docx_entry.pack(side="left", padx=(0, 5))
        tk.Button(folder_frame, text="Выбрать...", command=self.choose_docx_folder).pack(side="left")

        tk.Label(root, text="Файл области аккредитации (формат excel):").pack(anchor="w", padx=10, pady=(10, 0))
        acc_frame = tk.Frame(root)
        acc_frame.pack(fill="x", padx=10)
        self.acc_entry = tk.Entry(acc_frame, width=60)
        self.acc_entry.insert(0, self.cfg.get("accreditation_path", "ОБЛАСТЬ АККРЕДИТАЦИИ.xlsx"))
        self.acc_entry.pack(side="left", padx=(0, 5))
        tk.Button(acc_frame, text="Выбрать...", command=self.choose_accreditation_file).pack(side="left")

        btn_frame = tk.Frame(root)
        btn_frame.pack(pady=15)
        tk.Button(btn_frame, text="1. Поиск строк для проверки в файлах с макетами", command=self.run_docx_to_csv).pack(padx=5, side="left")
        tk.Button(btn_frame, text="2. Подготовить запросы (добавит данные из области аккредитации)", command=self.run_prepare_csv).pack(padx=5, side="left")
        tk.Button(btn_frame, text="3. Отправить запросы (отправка на сервер для обработки)", command=self.run_requests).pack(padx=5, side="left")
        tk.Button(root, text="Очистить папки (чтобы не попали лишние файлы к проверке)", command=self.clean_folders, bg="#ff6666").pack(pady=(0, 10))

        tk.Label(root, text="Логи выполнения:").pack(anchor="w", padx=10)
        self.log_text = scrolledtext.ScrolledText(root, height=15, wrap="word")
        self.log_text.pack(fill="both", expand=True, padx=10, pady=5)

        tk.Button(root, text="Сохранить настройки", command=self.save_settings_with_notice).pack(pady=5)

    def choose_docx_folder(self):
        folder = filedialog.askdirectory(title="Выберите папку с word макетами для проверки")
        if folder:
            self.docx_entry.delete(0, tk.END)
            self.docx_entry.insert(0, folder)

    def clean_folders(self):
        confirm = messagebox.askyesno("Подтверждение", "Удалить все файлы из рабочих папок?")
        if not confirm:
            return

        folders = [self.cfg.get("docx_folder", ""), "tables_csv", "prepared for requests"]
        deleted = []

        for folder in folders:
            path = Path(folder)
            if path.exists() and path.is_dir():
                for file in path.iterdir():
                    try:
                        if file.is_file():
                            file.unlink()
                        elif file.is_dir():
                            shutil.rmtree(file)
                        deleted.append(str(file))
                    except Exception as e:
                        self.log_text.insert(tk.END, f"Ошибка при удалении {file}: {e}\n")

        if deleted:
            self.log_text.insert(tk.END, f"\nУдалено {len(deleted)} файлов:\n" + "\n".join(deleted) + "\n\n")
        else:
            self.log_text.insert(tk.END, "Нет файлов для удаления.\n")
        self.log_text.see(tk.END)

    def choose_accreditation_file(self):
        file = filedialog.askopenfilename(title="Выберите файл области аккредитации (excel)",
                                          filetypes=[("Excel файлы", "*.xlsx"), ("Все файлы", "*.*")])
        if file:
            self.acc_entry.delete(0, tk.END)
            self.acc_entry.insert(0, file)

    def collect_settings(self):
        return {
            "api_key": self.api_entry.get().strip(),
            "docx_folder": self.docx_entry.get().strip(),
            "accreditation_path": self.acc_entry.get().strip(),
        }

    def save_settings(self):
        cfg = self.collect_settings()
        save_config(cfg)
        self.cfg = load_config()

    def save_settings_with_notice(self):
        self.save_settings()
        messagebox.showinfo("Сохранено", "Настройки успешно сохранены")
        self.cfg = load_config()

    def convert_docx_to_csv(self):
        cfg = load_config()

        DOCX_PATH = cfg.get("docx_folder", "")
        OUT_DIR = Path("tables_csv")
        OUT_DIR.mkdir(exist_ok=True)

        CSV_ENCODING = "utf-8-sig"
        CSV_SEP = ";"

        for file_name in os.listdir(DOCX_PATH):

            self.log_text.insert(tk.END, f"Обработка файла  {file_name}\n")
            file_path = Path(DOCX_PATH) / file_name
            print(file_path)
            doc = Document(file_path)
            FULL_DATA = []
            if not doc.tables:
                print("Таблиц в документе не найдено.")
                self.log_text.insert(tk.END, "Таблиц в документе не найдено.\n")
            else:
                for i, table in enumerate(doc.tables, start=1):
                    data = []
                    text = ""
                    for row in table.rows:
                        data.append([cell.text.strip() for cell in row.cells])
                        for txt in row.cells:
                            text += txt.text.strip()
                    if "Фактические показатели" in text:
                        for d in data:
                            FULL_DATA.append(d)
            max_cols = max((len(r) for r in data), default=0)
            for r in FULL_DATA:
                if len(r) < max_cols:
                    r.extend([""] * (max_cols - len(r)))

            df = pd.DataFrame(FULL_DATA)

            out_file = OUT_DIR / f"{file_name}_table.csv"
            df.to_csv(out_file, index=False, header=False, encoding=CSV_ENCODING, sep=CSV_SEP,
                      quoting=csv.QUOTE_MINIMAL)
            print(f"Сохранено: {out_file}")
            self.log_text.insert(tk.END, f"Обработан и сохранен файл  {file_name}_table.csv\n")

    def prepare_csv_with_accreditation(self):
        cfg = load_config()

        CSV_SEP = ";"
        FOLDER_PATH = "tables_csv"
        EXCEL_PATH = cfg.get("accreditation_path", "")
        SHEET_NAME = "data"
        SKIP_ROWS = 0
        Accreditation = pd.read_excel(EXCEL_PATH, sheet_name=SHEET_NAME, skiprows=SKIP_ROWS)
        Accreditation = Accreditation[
            ["ГОСТы", "Определяемая характеристика (Показатель)", "Диапазон определения"]].dropna()
        OUT_FOLDER_PATH = "prepared for requests"
        Path(OUT_FOLDER_PATH).mkdir(exist_ok=True)

        def is_number(x):
            try:
                float(str(x).replace(",", "."))
                return True
            except ValueError:
                return False

        def similarity(a, b):
            return SequenceMatcher(None, str(a), str(b)).ratio()

        def find_best_row(query_gost: str, query_param: str, df):
            df["gost_sim"] = df["ГОСТы"].apply(lambda x: similarity(query_gost, x))
            best_gost_row = df.loc[df["gost_sim"].idxmax()]
            best_gost_value = best_gost_row["ГОСТы"]
            subset = df[df["ГОСТы"] == best_gost_value].copy()
            subset["param_sim"] = subset["Определяемая характеристика (Показатель)"].apply(
                lambda x: similarity(query_param, x))
            best_row = subset.loc[subset["param_sim"].idxmax()]
            return best_row

        for file_name in os.listdir(FOLDER_PATH):
            CSV_PATH = Path(FOLDER_PATH) / file_name
            df = pd.read_csv(CSV_PATH, sep=";", encoding="utf-8-sig")

            self.log_text.insert(tk.END, f"Обработка файла  {file_name}\n")
            if df.columns[0] != "№":
                df.rename(columns={df.columns[0]: "№"}, inplace=True)

            current_gost = None
            grouped_rows = []

            for _, row in df.iterrows():
                first_col = str(row["№"]).strip()
                if not is_number(first_col):
                    current_gost = first_col
                else:
                    row_data = row.to_dict()
                    row_data["ГОСТ"] = current_gost
                    grouped_rows.append(row_data)

            data = pd.DataFrame(grouped_rows)
            # print("Столбцы:", list(data.columns))
            # print(data['Наименование контролируемого показателя'])
            # print(f"Найдено групп данных по ГОСТам: {data['ГОСТ'].nunique()}")
            data["Диапазон определения"] = None
            data["Итоговый запрос"] = None
            data["system"] = None
            for i, row in data.iterrows():
                result = find_best_row(row["ГОСТ"][:15], row["Наименование контролируемого показателя"], Accreditation)
                data.loc[
                    i, "system"] = "Смотри вот есть Фактические измерения надо проверить,не расходится ли оно с областью аккредетации обращай внимание на велечины измерений и в целом данные сначала идет данные из областии аккредитации потом сами измерения. Ответь только да если результаты не противоречат области аккредетации и нет в противном случае(елси в области аккредитации несколько возможных результатов, то достаточно чтобы фактические измерения соответсвовали хотя бы одной из них).Имей ввиду что если в Области аккредетации измерения указаны в одних еденицах то в тех же и в измерениях мм см и метры это разное и считается ошибкой если не совпадает в области аккредитации и измерения,также с минутами секундами часами и подобных велечинах которые можно пересчитать."
                if result["gost_sim"] < 0.65:
                    data.loc[i, "Диапазон определения"] = "Gost error in Accreditation"
                    data.loc[i, "Итоговый запрос"] = "Gost error in Accreditation"

                    self.log_text.insert(tk.END, f"Появилась ошибка по поиску госта в области аккредитации в   {i}й строке\n")
                else:
                    if result["param_sim"] < 0.65:
                        data.loc[i, "Диапазон определения"] = "Range error in Accreditation"
                        data.loc[i, "Итоговый запрос"] = "Range error in Accreditation"

                        self.log_text.insert(tk.END,f"Появилась ошибка по поиску диапазона опредления в области аккредитации в   {i}й строке\n")
                    else:
                        data.loc[i, "Диапазон определения"] = result["Диапазон определения"]
                        data.loc[i, "Итоговый запрос"] = (
                                "данные по порядку, наименование контролируемого показателя:" + row[
                            "Наименование контролируемого показателя"] + ".Диапазон определения:  " + result[
                                    "Диапазон определения"] + ". Фактические измерения:" + row[
                                    "Фактические показатели"])
            data.columns = data.columns.str.replace('\n', ' ', regex=False)
            data.to_csv((Path(OUT_FOLDER_PATH) / f"{Path(CSV_PATH).stem}_prepared.csv"), index=False,encoding='utf-8-sig',sep=CSV_SEP)

            self.log_text.insert(tk.END, f"Обработан и сохранен файл  {Path(CSV_PATH).stem}_prepared.csv\n")

    def send_requests_to_api(self):
        cfg = load_config()

        api_key = cfg.get("api_key", "")
        prepared_dir = "prepared for requests"

        client = OpenAI(
            api_key=api_key,
            base_url="https://api.aitunnel.ru/v1/",
        )

        SYSTEM_PROMPT = "Отвечай только да или нет.Смотри вот есть Фактические измерения надо проверить,не расходится ли оно с областью аккредетации обращай внимание на велечины измерений и в целом данные сначала идет данные из областии аккредетации потом сами измерения. Ответь только да если результаты не противоречат области аккредетации и нет в противном случае(елси в области аккредетации несколько возможных результатов, то достаточно чтобы фактические измерения соответсвовали хотя бы одной из них).Имей ввиду что если в Области аккредетации измерения указаны в одних еденицах то в тех же и в измерениях мм см и метры это разное и считается ошибкой если не совпадает в области аккредетации и измерения,также с минутами секундами часами и подобных велечинах которые можно пересчитать.Не обращай внимание на регистр написаных слов или букв"
        CSV_SEP = ";"

        for csv_file in os.listdir(prepared_dir):
            if not csv_file.lower().endswith(".csv"):
                continue
            CSV_PATH = Path(prepared_dir) / csv_file
            df = pd.read_csv(CSV_PATH, sep=";", encoding="utf-8-sig")
            df["answer"] = None
            self.log_text.insert(tk.END, f"Обработка файла  {csv_file}\n")
            for i, row in df.iterrows():
                row_text = row["Итоговый запрос"]
                if row_text == "Gost error in Accreditation" or row_text == "Range error in Accreditation":
                    df.loc[i, "answer"] = "error"
                else:
                    try:
                        messages = [
                            {"role": "system", "content": SYSTEM_PROMPT},
                            {"role": "user", "content": row_text}
                        ]
                        resp = client.responses.create(
                            input=messages,
                            reasoning={
                                "effort": "low",
                                "exclude": True,
                            },
                            model="gpt-5-mini",
                            temperature=0,
                            max_output_tokens=1500,
                        )
                        if resp.status == "incomplete" and resp.incomplete_details.reason == "max_output_tokens":
                            print("Ran out of tokens")

                            self.log_text.insert(tk.END, "Ran out of tokens\n")
                        else:
                            if resp.output_text:
                                df.loc[i, "answer"] = resp.output_text
                            else:
                                print("Ran out of tokens during reasoning")
                                self.log_text.insert(tk.END, "Ran out of tokens during reasoning\n")
                    except Exception as e:
                        print(f"Request error at row {i}: {e}")
                        self.log_text.insert(tk.END, f"Request error at row {i}: {e}\n")
                        df.loc[i, "answer"] = "request error"

            df.to_csv(f"ANSWER_{Path(CSV_PATH).stem}.csv", index=False, encoding="utf-8-sig", sep=CSV_SEP)
            self.log_text.insert(tk.END, f"Обработан и сохранен файл  ANSWER_{Path(CSV_PATH).stem}.csv\n")

    def run_docx_to_csv(self):
        self.save_settings()
        self.log_text.insert(tk.END, f"\n=== Запуск поиска таблиц ===\n")
        self.log_text.see(tk.END)
        self.convert_docx_to_csv()
        self.log_text.insert(tk.END, f"\n=== Поиск завершен ===\n")

    def run_prepare_csv(self):
        self.save_settings()
        self.log_text.insert(tk.END, f"\n=== Подготовка таблиц ===\n")
        self.log_text.see(tk.END)
        self.prepare_csv_with_accreditation()
        self.log_text.insert(tk.END, f"\n=== Подготовка завершена ===\n")

    def run_requests(self):
        self.save_settings()
        self.log_text.insert(tk.END, f"\n=== Отправка запросов ===\n")
        self.log_text.see(tk.END)
        self.send_requests_to_api()
        self.log_text.insert(tk.END, f"\n=== Обработка завершена ===\n")




if __name__ == "__main__":
    root = tk.Tk()
    app = App(root)
    root.mainloop()
