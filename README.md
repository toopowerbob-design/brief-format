# brief-format

台灣訴訟書狀自動排版。貼上純文字或放進 Word，拿回排好版的 Word。免費、開源、不用 AI。

![同一份虛構書狀，左邊是亂排的原稿，右邊是重新排版後](docs/before-after.png)

> [!IMPORTANT]
> 它只管版面，不判斷內容對錯。產出的是草稿，遞狀前請自己逐頁看過。
> 請不要把真實案件的檔案、截圖或文字貼到這個專案的 issue。

- **離線**：不連網、不用 AI、不需要帳號，書狀不會離開你的電腦。
- **真的自動編號**：壹、一、（一）、1.、（1）五層，產出的是 Word 原生多層編號，之後插一段，後面自己往下跳。
- **不動你的字**：排版前後逐字比對，出現說不清楚的差異就停下，不給檔案。原稿少一行也會停下。疑似錯字只提醒，不代改。
- **原稿不會被改寫**：有追蹤修訂時，先另做一份已接受修訂的副本再排。

## 請你的 AI 幫你安裝

有在用能操作電腦的 AI（例如 Claude Code、Codex），把這段話貼給它就好：

```text
請讀 https://github.com/toopowerbob-design/brief-format 的 AGENTS.md，照步驟幫我安裝這個書狀排版工具，先用裡面的虛構書狀排一份 Word 給我看。
```

> [!WARNING]
> 工具本身不連網，但 AI 不一樣：你讓 AI 讀過的書狀內容，會送到那個 AI 的公司。真實案件要不要交給 AI 處理，請自己決定；不想的話，裝好後自己用下面的網頁介面排，AI 就看不到內容。

## 自己安裝

需要 Python 3.10 以上。

```bash
pip install https://github.com/toopowerbob-design/brief-format/archive/refs/heads/main.zip
```

## 使用

### 網頁介面

```bash
brief-format serve
```

瀏覽器開 <http://127.0.0.1:8080>，左邊貼文字或上傳 Word，右邊按「開始排版」。

### 指令

純文字變成 Word（範例檔在這個專案的 `examples/`）：

```bash
brief-format build examples/民事起訴狀.txt 民事起訴狀.docx --report 報告.md
```

既有 Word 重新排版：

```bash
brief-format format 原稿.docx 排好版.docx
```

只檢查、不改檔（待填、跳號、疑似錯字、版面）：

```bash
brief-format check 排好版.docx
```

轉成 PDF：

```bash
brief-format pdf 排好版.docx
```

也可以排版時一次做完，加 `--pdf` 就會同時存一份同名的 PDF。改完內容後重跑同一行即可，`--force` 會直接覆蓋上一版：

```bash
brief-format build 書狀.txt 書狀.docx --pdf --force
```

轉檔在背景進行，不會跳出視窗打斷你。Mac 有裝 Microsoft Word 就用 Word 轉，版面和 Word 一致；第一次使用時，系統會問你是否允許控制 Word。其他情況用 LibreOffice，斷行可能和 Word 不同，只適合預覽。Windows 目前沒有背景 Word 轉檔，正式的 PDF 請在 Word 裡另存。原理見 [docs/DESIGN.md](docs/DESIGN.md#word-轉-pdf-怎麼不搶前景)。

| 選項 | 用途 |
|---|---|
| `--no-autonumber` | 保留手打編號 |
| `--allow-renumber` | 原稿跳號或重號時，照順序重編（預設停下來告訴你哪裡不對） |
| `--keep-size` | 只用在 `format`：保留原稿的字級與章節標題樣式（預設統一） |
| `--allow-pending` | 文中還有 `[待填]` 時先出草稿（預設擋下） |
| `--font tw-kai` | 改用全字庫正楷體（預設標楷體） |
| `--constitutional` | 憲法訴訟書狀版面 |
| `--config` | 套用事務所設定 |
| `--force` | 覆蓋已存在的輸出檔 |
| `--json` | 結果以 JSON 輸出，方便串接 |

結束代碼：0 完成；1 輸入或環境問題；2、3 被檢查擋下；4 編號不一致。

### 純文字怎麼寫

一行一段，照平常的寫法打就好，不需要任何標記。完整範例見 [examples/民事起訴狀.txt](examples/民事起訴狀.txt)。

### 事務所設定

複製 [config/office.example.json](config/office.example.json)，改成你的資料，再用 `--config` 指定。之後：

- 文中寫 `〔lawyer_name〕`、`〔address〕` 等標記，會自動換成設定值；
- 狀頭寫了你的律師姓名，下方會補上事務所地址、電話、傳真；
- Word 檔案屬性的作者改成你，前案留下的標題、公司等屬性會清掉。

## 部署到事務所內網

```bash
docker compose up -d --build
```

預設只開在本機的 8080。要給同事用，把 `compose.yaml` 裡的 `127.0.0.1` 換成那台機器的內網位址。

這個服務**沒有登入機制**，不要開到公開網路。每次請求在獨立程序內處理，檔案放在暫存區，回應後就刪除，也不寫請求紀錄。

## 你的檔案去了哪裡

| 做什麼 | 檔案在哪裡處理 | 會不會連網 |
|---|---|---|
| 安裝 | 不涉及書狀 | 會，下載程式與兩個相依套件 |
| 排版、檢查 | 你的電腦 | 不會 |
| 網頁介面 | 執行 `serve` 的那台電腦 | 不會連外；架在內網時，檔案會經內網送到那台主機 |
| 轉 PDF | 你電腦上的 Word 或 LibreOffice | 本工具不會；Word 本身的連線設定依你的 Office 而定 |

沒有帳號、沒有使用統計，也不留轉檔紀錄。

## 版面規則

| 項目 | 設定 |
|---|---|
| 紙張 | A4，四邊各 2.5 公分 |
| 行距 | 固定 28 點 |
| 字級 | 狀名與日期 20 點粗體；內文 16 點 |
| 狀頭 | 當事人稱謂撐開對齊，冒號切齊，折行對到冒號之後 |
| 內文 | 五層編號各有固定縮排，靠左對齊 |
| 狀尾 | 謹狀、公鑒、證據、日期、具狀人各有固定位置，具狀人旁保留用印空間 |

### 對照《民事訴訟書狀規則》第 3 條

依 [全國法規資料庫](https://law.moj.gov.tw/LawClass/LawAll.aspx?pcode=B0010027) 民國 114 年 8 月 29 日修正版，電腦製作的書狀除經法院同意外：

| 規定 | 本工具 |
|---|---|
| A4 | 自動設定 |
| 上下左右邊界均為 2.5 公分 | 自動設定 |
| 字型 14 號以上、20 號以下 | 內文 16、狀名 20（使用 `--keep-size` 時沿用原稿，請自行確認） |
| 單行間距，或固定行高 25 至 30 點 | 固定 28 點 |
| 頁面底端編頁碼 | 自動加上；頁首或頁尾已有其他內容時不動，只提醒 |
| 超過 30 頁，首頁編目錄 | 估算超過時提醒，目錄要自己加 |
| 雙面列印 | 列印時請自己設定 |

條文沒有指定字型，標楷體是慣例。刑事、行政等其他書狀另有規定，不同法院也可能另行指定，遞狀前仍請自行確認。本專案與司法院及各級法院無關。

設計理由見 [docs/DESIGN.md](docs/DESIGN.md)，怎麼走到今天見 [docs/HISTORY.md](docs/HISTORY.md)。

## 已知限制

- 只吃 `.docx`，舊版 `.doc` 請先另存。
- 表格式狀頭只提醒，不重排。
- 含追蹤修訂的檔案，成品是「全部接受」後的版本，修訂摘要寫在報告裡。
- 頁首、頁尾與註腳不在逐字比對範圍，請自行看過。
- 頁數是估算值；用 LibreOffice 開啟時，版面可能和 Word 略有出入。
- 掃描檔、圖片裡的文字不能處理。
- 和解書、契約不適用。

## 開發

```bash
pip install -e '.[test]'
```

```bash
pytest
```

測試與範例只使用虛構資料。回報問題的方式見 [CONTRIBUTING.md](CONTRIBUTING.md)。

## 授權

用本工具排出來的書狀是你的，不受本專案授權限制。程式碼採 Apache License 2.0，見 [LICENSE](LICENSE) 與 [NOTICE](NOTICE)。
