# 給 AI 代理的操作說明

這份檔案寫給替使用者操作電腦的 AI。照順序做，就能裝好並排出一份台灣訴訟書狀。使用者多半是律師，不熟程式，請用白話繁體中文回報。

## 先知道三件事

1. **你讀到的內容會離開使用者的電腦。** 工具本身不連網，但你讀進來的文字會送到你的模型供應商。處理真實書狀前，先告訴使用者這點並取得同意。能只給檔案路徑就不要打開內容；指令的輸出、`--json` 和報告檔也可能含書狀文字。
2. **不要代替使用者改字。** 這個工具只排版。工具停下來時，把原因告訴使用者，由使用者決定怎麼改。
3. **產出是草稿。** 請使用者遞狀前自己逐頁看過。

## 一、安裝

需要 Python 3.10 以上，不需要 git。裝在獨立資料夾，不影響電腦上其他程式；要移除時刪掉 `.brief-format-app` 這個夾。旁邊若有 `.brief-format`，那是工具執行時的暫存，不要拿來當安裝位置，也不要自行刪除。

macOS／Linux：

```bash
python3 -m venv ~/.brief-format-app
~/.brief-format-app/bin/pip install https://github.com/toopowerbob-design/brief-format/archive/refs/heads/main.zip
~/.brief-format-app/bin/brief-format --version
```

Windows（PowerShell）：

```powershell
py -m venv "$HOME\.brief-format-app"
& "$HOME\.brief-format-app\Scripts\pip.exe" install https://github.com/toopowerbob-design/brief-format/archive/refs/heads/main.zip
& "$HOME\.brief-format-app\Scripts\brief-format.exe" --version
```

看到 `brief-format` 加版本號就是裝好了。Python 版本太舊或沒有 Python 時，先問使用者能不能安裝，不要自行更動系統的 Python。更新時在 `pip install` 後面加 `--upgrade --force-reinstall`。

以下指令以 `brief-format` 代表上面裝好的那支程式，請換成完整路徑。

## 二、用虛構書狀試一次

下載虛構範例，或自己寫一份虛構的，存成 UTF-8 純文字：

```bash
curl -L -o sample.txt "https://raw.githubusercontent.com/toopowerbob-design/brief-format/main/examples/%E6%B0%91%E4%BA%8B%E8%B5%B7%E8%A8%B4%E7%8B%80.txt"
brief-format build sample.txt sample.docx --report report.md
brief-format check sample.docx
```

`build` 印出「完成」、結束代碼是 0，就成功了。把 `sample.docx` 的位置告訴使用者，請他用 Word 打開看。

## 三、排使用者的書狀

| 使用者給的是 | 指令 |
|---|---|
| 純文字、Markdown | `brief-format build 書狀.txt 書狀.docx --report 報告.md` |
| 既有的 Word（.docx） | `brief-format format 原稿.docx 排好版.docx --report 報告.md` |
| 只想檢查、不改檔 | `brief-format check 書狀.docx` |
| 要 PDF | `brief-format pdf 書狀.docx` |
| 想自己貼、不讓 AI 看到內容 | `brief-format serve`，再請使用者開 http://127.0.0.1:8080 |

純文字一行一段，照平常寫法即可，不需要標記。輸出檔已存在時會停下，加 `--force` 才覆蓋；覆蓋前先問使用者。加 `--json` 可拿到機器好讀的結果。`serve` 會一直執行，用完要關掉，也不要開到公開網路。

轉 PDF 需要電腦上有 Microsoft Word（限 Mac）或 LibreOffice。兩者都沒有時只交 Word，請使用者自己另存成 PDF。

## 四、工具停下來怎麼辦

| 結束代碼 | 意思 | 怎麼做 |
|---|---|---|
| 0 | 完成 | 把提醒事項一併轉告使用者 |
| 1 | 輸入或環境問題 | 看訊息修正路徑、檔案格式或安裝 |
| 2、3 | 被檢查擋下 | 把原因告訴使用者。不要自己刪改書狀內容來讓它通過 |
| 4 | 編號跳號或重號 | 問使用者：修原稿，或加 `--allow-renumber` 照順序重編，或加 `--no-autonumber` 保留手打編號 |

文中還有 `[待填]` 會停下。使用者只想先看草稿時，才加 `--allow-pending`。

## 五、不要做的事

- 不要把真實案件的檔案、截圖或文字貼到這個專案的 issue 或 pull request。
- 不要自行把書狀或報告上傳到雲端、寄出或分享，除非使用者明確要求。
- 不要為了通過檢查而修改本工具的程式。

要修改這個專案本身，請看 [CONTRIBUTING.md](CONTRIBUTING.md)。其他選項與版面規則見 [README.md](README.md)。
