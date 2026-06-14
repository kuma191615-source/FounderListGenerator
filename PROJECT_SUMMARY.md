# FounderListGenerator - 發起人名單生成工具

## 專案概述
簡易發起人名單轉 Word 工具。能夠讀取 Excel 發起人資料，並自動填入 Word 範本，生成標準化的發起人名單報表。

---

## 📁 專案架構

```
FounderListGenerator/
├── main.py                           # 程式執行入口（GUI選取Excel）
├── requirements.txt                  # 專案依賴套件
├── PROJECT_SUMMARY.md                # 專案文檔總結
│
├── models/
│   └── founder.py                    # 發起人資料結構與清洗邏輯
│
├── services/
│   ├── excel_reader.py               # 讀取Excel並轉換為Founder物件
│   └── word_generator.py             # 生成Word文檔的核心邏輯
│
├── utils/
│   ├── logger.py                     # 日誌配置
│   └── validator.py                  # Excel欄位驗證
│
├── word/
│   ├── formatter.py                  # Word儲存格文字格式設置
│   ├── founder_table.py              # 填寫發起人表格數據
│   ├── statistics_page.py            # 填寫統計表（縣市統計）
│   └── dynamic_page.py               # 動態頁面與表格生成
│
├── templates/
│   └── 發起人格式.docx              # Word範本檔案
│
├── input/                            # Excel來源檔存放目錄
├── output/                           # Word輸出檔存放目錄
└── logs/
    └── founder_generator.log         # 執行日誌檔案
```

---

## 📦 依賴套件

```
pandas==2.2.3           # 資料處理與Excel讀取
openpyxl==3.1.5         # Excel檔案支持
python-docx==1.1.2      # Word文檔操作
```

---

## 🔧 核心檔案代碼

### 1. main.py - 程式執行入口
```python
import os

import tkinter as tk

from tkinter import (
    filedialog,
    messagebox
)

from services.excel_reader import (
    load_founders_from_excel
)

from services.word_generator import (
    generate_word_document
)


def main():

    root = tk.Tk()

    root.withdraw()

    excel_file = (
        filedialog.askopenfilename(
            title="選擇Excel",
            filetypes=[
                (
                    "Excel",
                    "*.xlsx *.xls"
                )
            ]
        )
    )

    if not excel_file:

        return

    template_path = (
        "templates/發起人格式.docx"
    )

    if not os.path.exists(
        template_path
    ):

        messagebox.showerror(
            "錯誤",
            f"找不到範本\n{template_path}"
        )

        return

    os.makedirs(
        "output",
        exist_ok=True
    )

    try:

        founders = (
            load_founders_from_excel(
                excel_file
            )
        )

        output_file = (
            generate_word_document(
                template_path,
                founders
            )
        )

        messagebox.showinfo(
            "完成",
            f"輸出成功\n\n{output_file}"
        )

    except Exception as ex:

        messagebox.showerror(
            "錯誤",
            str(ex)
        )


if __name__ == "__main__":

    main()
```

---

### 2. models/founder.py - 發起人資料模型
```python
import re
from dataclasses import dataclass


@dataclass
class Founder:
    no: str
    name: str
    gender: str
    birthday: str
    id_no: str
    job: str
    education: str
    phone: str
    address: str
    city: str

    @classmethod
    def from_series(cls, row):
        # 1. 基礎清洗：去除首尾空白，並將「台」統一轉換為「臺」
        address = str(row["戶籍（工作）地址"]).strip().replace("台", "臺")

        # 2. 進階清洗：利用正規表達式移除非必要的開頭（例如：不小心填入的 3 碼或 5 碼郵遞區號、全半形空格）
        #    例如將 "100 臺北市中正區..." 或 "23545新北市中和區..." 修正為以縣市開頭
        address_clean = re.sub(r"^\d+\s*", "", address).strip()

        city = "未知"

        city_list = [
            "臺北市", "新北市", "桃園市", "臺中市",
            "臺南市", "高雄市", "基隆市", "新竹市",
            "嘉義市", "新竹縣", "苗栗縣", "彰化縣",
            "南投縣", "雲林縣", "嘉義縣", "屏東縣",
            "宜蘭縣", "花蓮縣", "臺東縣", "澎湖縣",
            "金門縣", "連江縣"
        ]

        # 3. 縣市判定：優先比對開頭；若因特殊原因未在前三個字，則掃描前 6 個字元內是否包含縣市名稱
        for c in city_list:
            if address_clean.startswith(c) or c in address_clean[:6]:
                city = c
                break

        return cls(
            no=str(row["項次"]).strip(),
            name=str(row["姓名"]).strip(),
            gender=str(row["性別"]).strip(),
            birthday=str(row["出生年月日"]).strip(),
            id_no=str(row["國民身分證統一編號"]).strip(),
            job=str(row["現職"]).strip(),
            education=str(row["學歷（學校科系所）"]).strip(),
            phone=str(row["聯絡電話"]).strip(),
            address=address,  # 欄位仍保留原始完整地址（已修正臺字）
            city=city         # 用於統計表的標準化縣市名稱
        )
```

---

### 3. services/excel_reader.py - Excel讀取器
```python
import pandas as pd

from models.founder import Founder
from utils.validator import validate_dataframe
from utils.logger import logger


def load_founders_from_excel(file_path):

    logger.info(
        f"開始讀取Excel：{file_path}"
    )

    df = pd.read_excel(
        file_path,
        dtype=str
    )

    df.columns = [
        str(c).strip()
        for c in df.columns
    ]

    validate_dataframe(df)

    df = df.fillna("")

    founders = []

    for _, row in df.iterrows():

        founders.append(
            Founder.from_series(row)
        )

    logger.info(
        f"成功讀取 {len(founders)} 筆"
    )

    return founders
```

---

### 4. services/word_generator.py - Word文檔生成器
```python
from datetime import datetime
import re
from copy import deepcopy

from docx import Document

from word.statistics_page import fill_statistics
from word.founder_table import fill_one_founder
from word.dynamic_page import (
    add_dynamic_page_with_table,
    trim_unused_rows
)

from utils.logger import logger

ROW_PER_FOUNDER = 3
FIRST_PAGE_COUNT = 5
OTHER_PAGE_COUNT = 6


def extract_group_name(doc):
    """
    從Word範本中抓取：
    團體名稱：XXX
    """

    text_pool = []

    for p in doc.paragraphs:

        txt = p.text.strip()

        if txt:
            text_pool.append(txt)

    for table in doc.tables:

        for row in table.rows:

            for cell in row.cells:

                txt = cell.text.strip()

                if txt:
                    text_pool.append(txt)

    pattern = re.compile(
        r"團體名稱\s*[：:]\s*(.+)"
    )

    for txt in text_pool:

        match = pattern.search(txt)

        if match:

            return match.group(1).strip()

    return "未命名團體"


def find_target_tables(doc):
    """
    找出：
    1. 統計表
    2. 第2頁表格(A)
    3. 第3頁表格(B)
    """

    stat_table = None

    founder_tables = []

    for table in doc.tables:

        all_text = "".join(
            cell.text
            for row in table.rows
            for cell in row.cells
        )

        # 第一頁統計表

        if (
            "臺北市" in all_text
            or
            "高雄市" in all_text
        ):
            stat_table = table

        # 發起人表

        if (
            "國民身分證統一編號"
            in all_text
        ):
            founder_tables.append(
                table
            )

    return (
        stat_table,
        founder_tables
    )


def fill_first_page_table(
        table,
        founders):

    count = min(
        FIRST_PAGE_COUNT,
        len(founders)
    )

    for i in range(count):

        start_row = (
            len(table.rows)
            - 15
            + i * ROW_PER_FOUNDER
        )

        fill_one_founder(
            table=table,
            start_row=start_row,
            founder=founders[i],
            display_no=i + 1
        )


def fill_second_page_table(
        table,
        founders):

    count = min(
        OTHER_PAGE_COUNT,
        max(
            0,
            len(founders) - FIRST_PAGE_COUNT
        )
    )

    for i in range(count):

        founder_index = (
            FIRST_PAGE_COUNT + i
        )

        fill_one_founder(
            table=table,
            start_row=i * ROW_PER_FOUNDER,
            founder=founders[founder_index],
            display_no=6 + i
        )


def create_dynamic_pages(doc, template_xml, founders):
    current_index = FIRST_PAGE_COUNT + OTHER_PAGE_COUNT  # 5 + 6 = 11
    display_no = current_index + 1
    page_no = 4

    # 🔴 關鍵點：確保 current_index 真的小於總人數才進入迴圈
    while current_index < len(founders):
        remain = len(founders) - current_index
        page_count = min(OTHER_PAGE_COUNT, remain)

        logger.info(f"建立第 {page_no} 頁，本頁填寫 {page_count} 筆資料")

        # 1. 建立包含防火牆的新頁面與表格
        new_table = add_dynamic_page_with_table(doc, template_xml)

        # 2. 填寫該頁資料
        for i in range(page_count):
            founder = founders[current_index + i]
            fill_one_founder(
                table=new_table,
                start_row=i * ROW_PER_FOUNDER,
                founder=founder,
                display_no=display_no + i
            )

        # 3. 🔴 調整順序：先填完資料，再「精準修剪」這一個表格多餘的列！
        # 如果最後一頁不滿 6 人（例如 39 人時最後一頁只有 4 人），把後面 2 人的格子刪掉
        if page_count < OTHER_PAGE_COUNT:
            trim_unused_rows(new_table, page_count)

        # 進位
        current_index += page_count
        display_no += page_count
        page_no += 1


def generate_word_document(
        template_path,
        founders):

    logger.info(
        f"開始生成Word文檔，共 {len(founders)} 筆資料"
    )

    doc = Document(template_path)

    group_name = extract_group_name(doc)
    logger.info(f"團體名稱：{group_name}")

    stat_table, founder_tables = find_target_tables(doc)

    # 【步驟1】填寫統計表
    if stat_table:
        fill_statistics(stat_table, founders)
        logger.info("已填寫統計表")

    # 【步驟2】填寫第1、2頁的表格
    if len(founder_tables) >= 2:
        fill_first_page_table(founder_tables[0], founders)
        fill_second_page_table(founder_tables[1], founders)
        logger.info("已填寫第1、2頁表格")

    # 【步驟3】為超過11筆的資料動態建立新頁面
    if len(founders) > FIRST_PAGE_COUNT + OTHER_PAGE_COUNT:
        template_xml = deepcopy(founder_tables[1]._tbl)
        create_dynamic_pages(doc, template_xml, founders)

    # 【步驟4】保存文檔
    output_filename = (
        f"output/{group_name}_{datetime.now().strftime('%Y%m%d_%H%M%S')}.docx"
    )

    doc.save(output_filename)

    logger.info(f"文檔已保存：{output_filename}")

    return output_filename
```

---

### 5. utils/logger.py - 日誌配置
```python
import logging
import os

os.makedirs("logs", exist_ok=True)

logging.basicConfig(
    filename="logs/founder_generator.log",
    level=logging.INFO,
    format="%(asctime)s %(levelname)s %(message)s",
    encoding="utf-8"
)

logger = logging.getLogger("FounderGenerator")
```

---

### 6. utils/validator.py - 資料驗證
```python
REQUIRED_COLUMNS = [
    "項次",
    "姓名",
    "性別",
    "出生年月日",
    "國民身分證統一編號",
    "現職",
    "學歷（學校科系所）",
    "聯絡電話",
    "戶籍（工作）地址"
]


def validate_dataframe(df):

    missing = []

    for col in REQUIRED_COLUMNS:

        if col not in df.columns:
            missing.append(col)

    if missing:

        raise Exception(
            f"Excel缺少欄位：{','.join(missing)}"
        )
```

---

### 7. word/formatter.py - 儲存格文字格式設置
```python
from docx.shared import Pt
from docx.enum.text import WD_ALIGN_PARAGRAPH
from docx.oxml import OxmlElement
from docx.oxml.ns import qn


def set_cell_text(
        cell,
        text,
        font_name="標楷體",
        font_size=12,
        bold=False,
        align=None):
    """
    安全地在儲存格寫入文字，保留儲存格原有的段落樣式與垂直對齐。
    """
    # 確保儲存格至少有一個段落
    if not cell.paragraphs:
        p = cell.add_paragraph()
    else:
        p = cell.paragraphs[0]
        # 清空舊文字，但保留段落物件本身的對齐與格式
        for run in p.runs:
            run.text = ""

    # 如果有指定對齐方式，則進行設定
    if align is not None:
        p.alignment = align

    # 新增文字區塊
    run = p.add_run(str(text))
    run.font.name = font_name
    run.font.size = Pt(font_size)
    run.bold = bold

    # 強制設定 Word 的中文字型 XML 屬性（解決 python-docx 中文字型失效問題）
    rPr = run._r.get_or_add_rPr()
    rFonts = rPr.find(qn("w:rFonts"))
    if rFonts is None:
        rFonts = OxmlElement("w:rFonts")
        rPr.append(rFonts)
    
    rFonts.set(qn("w:eastAsia"), font_name)
```

---

### 8. word/founder_table.py - 發起人表格填寫
```python
from docx.enum.text import WD_ALIGN_PARAGRAPH
from word.formatter import set_cell_text

ROW_PER_FOUNDER = 3


def fill_one_founder(
        table,
        start_row,
        founder,
        display_no):
    """
    將單一發起人資料填入 Word 表格指定的列區間中。
    每位發起人佔用 3 列 (ROW_PER_FOUNDER = 3)。
    """

    # 1. 第一列：填入項次編號（置中對齐）
    set_cell_text(
        table.rows[start_row].cells[0],
        f"{display_no:02d}.",
        align=WD_ALIGN_PARAGRAPH.CENTER
    )

    # 2. 第二列：填入主要的個人基本資料
    data_row = table.rows[start_row + 1]

    # 姓名 (靠左)
    set_cell_text(
        data_row.cells[1],
        founder.name,
        align=WD_ALIGN_PARAGRAPH.LEFT
    )

    # 性別 (置中)
    set_cell_text(
        data_row.cells[2],
        founder.gender,
        align=WD_ALIGN_PARAGRAPH.CENTER
    )

    # 出生年月日 (置中)
    set_cell_text(
        data_row.cells[3],
        founder.birthday,
        align=WD_ALIGN_PARAGRAPH.CENTER
    )

    # 國民身分證統一編號 (置中)
    set_cell_text(
        data_row.cells[4],
        founder.id_no,
        align=WD_ALIGN_PARAGRAPH.CENTER
    )

    # 現職 (靠左)
    set_cell_text(
        data_row.cells[5],
        founder.job,
        align=WD_ALIGN_PARAGRAPH.LEFT
    )

    # 學歷（學校科系所） (靠左)
    set_cell_text(
        data_row.cells[6],
        founder.education,
        align=WD_ALIGN_PARAGRAPH.LEFT
    )

    # 聯絡電話 (靠左)
    set_cell_text(
        data_row.cells[7],
        founder.phone,
        align=WD_ALIGN_PARAGRAPH.LEFT
    )

    # 3. 第三列：填入戶籍地址（通常合併儲存格後對應在 cells[2]，靠左）
    set_cell_text(
        table.rows[start_row + 2].cells[2],
        founder.address,
        align=WD_ALIGN_PARAGRAPH.LEFT
    )
```

---

### 9. word/statistics_page.py - 統計表填寫
```python
from collections import Counter
from word.formatter import set_cell_text


def fill_statistics(
        stat_table,
        founders):

    city_counts = Counter(
        [
            x.city
            for x in founders
        ]
    )

    for row in stat_table.rows:

        for i in range(
            len(row.cells)
        ):

            text = row.cells[i].text.strip()

            if text in city_counts:

                if i + 1 < len(row.cells):

                    set_cell_text(
                        row.cells[i + 1],
                        city_counts[text]
                    )

    total_count = len(founders)

    total_city = len(
        [
            x
            for x in city_counts.values()
            if x > 0
        ]
    )

    for row in stat_table.rows:

        for cell in row.cells:

            if "總人數" in cell.text:

                set_cell_text(
                    cell,
                    f"總人數：{total_count}人",
                    bold=True
                )

            if "直轄市" in cell.text:

                set_cell_text(
                    cell,
                    f"直轄市、縣（市）總數：{total_city}個",
                    bold=True
                )
```

---

### 10. word/dynamic_page.py - 動態頁面生成
```python
# word/dynamic_page.py
from copy import deepcopy
from docx.table import Table
from docx.oxml import OxmlElement
from docx.oxml.ns import qn

ROW_PER_FOUNDER = 3

def add_dynamic_page_with_table(doc, template_xml):
    """
    在文檔尾端建立一個完全獨立的新分頁，並置入乾淨的表格樣板。
    同時在表格後方補上空段落，防止下一頁的表格黏上來。
    """
    body = doc._body._body

    # 1. 【前方防火牆】建立一個帶有分頁符號（Page Break）的段落
    p_top = OxmlElement('w:p')
    r_top = OxmlElement('w:r')
    br = OxmlElement('w:br')
    br.set(qn('w:type'), 'page')
    r_top.append(br)
    p_top.append(r_top)
    body.append(p_top)  # 推入底層，強制換頁

    # 2. 【主體】複製並置入乾淨的表格 XML
    tbl_xml = deepcopy(template_xml)
    body.append(tbl_xml)  # 推入底層

    # 3. 【後方防火牆】在表格後面「立刻」補一個全新的空段落
    # 這是解決「第四頁與第五頁黏在一起」的關鍵！
    p_bottom = OxmlElement('w:p')
    body.append(p_bottom)  # 推入底層

    # 4. 回傳 Table 物件給主程式操作
    return Table(tbl_xml, doc)


def trim_unused_rows(table, actual_count):
    keep_rows = actual_count * ROW_PER_FOUNDER
    while len(table.rows) > keep_rows:
        tr = table.rows[-1]._tr
        table._tbl.remove(tr)
```

---

## 🚀 使用方法

### 1. 安裝依賴
```bash
pip install -r requirements.txt
```

### 2. 準備Excel檔案
Excel 檔案必須包含以下欄位：
- 項次
- 姓名
- 性別
- 出生年月日
- 國民身分證統一編號
- 現職
- 學歷（學校科系所）
- 聯絡電話
- 戶籍（工作）地址

### 3. 執行程式
```bash
python main.py
```
- 選擇 Excel 檔案
- 程式將自動填寫 Word 範本
- 輸出檔案保存至 `output/` 資料夾

---

## ⚙️ 核心功能說明

### 資料清洗與處理
- **地址標準化**：將「台」轉換為「臺」，移除郵遞區號
- **縣市識別**：根據地址自動識別所屬縣市
- **資料驗證**：確保 Excel 包含所有必需欄位

### Word 文檔生成
- **靜態頁面填寫**：第1頁填5筆、第2頁填6筆資料
- **動態頁面創建**：超過11筆自動建立新頁面
- **統計表自動更新**：按縣市統計人數
- **格式保留**：保留範本原有的樣式與格式

### 特殊處理
- **多頁表格防粘連**：使用分頁符號與空段落分隔
- **行數精準修剪**：最後一頁不足時移除多餘行
- **中文字型強制設置**：解決 python-docx 中文字型失效問題

---

## 📝 配置常數

| 常數 | 值 | 說明 |
|------|-----|------|
| `ROW_PER_FOUNDER` | 3 | 每位發起人佔用的表格列數 |
| `FIRST_PAGE_COUNT` | 5 | 第1頁填寫的發起人數量 |
| `OTHER_PAGE_COUNT` | 6 | 第2頁及後續頁面填寫的人數 |

---

## 📊 流程圖

```
Excel 檔案
    ↓
[讀取] → 驗證欄位 → 資料清洗 → Founder 物件列表
    ↓
[Word 生成]
    ├─ 抓取團體名稱
    ├─ 找出目標表格
    ├─ 填寫統計表
    ├─ 填寫第1、2頁資料
    └─ 動態建立後續頁面 (若需要)
    ↓
輸出 Word 檔案
```

---

## 🔍 日誌記錄

所有執行過程記錄於 `logs/founder_generator.log`，包括：
- Excel 讀取狀態
- 資料行數統計
- Word 文檔生成進度
- 輸出檔案路徑

---

## ✨ 特色亮點

1. **智能地址處理**：自動識別並標準化台灣各縣市
2. **動態頁面擴展**：無上限支持任意數量發起人
3. **完整日誌追蹤**：便於問題診斷與流程驗證
4. **中文字型完美支持**：解決 python-docx 常見問題
5. **簡潔 GUI 介面**：易於使用，適合非技術用戶
