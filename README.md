# eMedical 502 Chest X-Ray Automation

![GitHub Release](https://img.shields.io/github/v/release/hsinming/autoemed)
![CI](https://github.com/hsinming/autoemed/actions/workflows/ci.yml/badge.svg)
![GitHub License](https://img.shields.io/github/license/hsinming/autoemed)

autoemed 在 eMedical 網站上批次登錄 502 Chest X-Ray 的正常病例。它從 Excel 檔讀取 eMedical No.，再用 Chrome 逐一填寫表單。登入與 email 2FA 由你在瀏覽器中自己完成，app 不保存帳號或密碼。

---

## 功能

- 按 **Browse** 選擇 Excel 檔後，立刻顯示要處理的 eMedical No. 與 Flagged Case 清單，不必先登入。
- 依 eMedical No. 的前綴判斷國家（澳大利亞、紐西蘭、加拿大、美國），並使用該國的表單流程。
- 有顏色標記的儲存格（Flagged Case）不會自動處理，會列在 **Flagged (manual)** 清單中，由人工處理。
- 每個批次寫一份 Run Log，記錄每個病例的結果與失敗步驟，不含病人個資。
- 網路擋住 ChromeDriver 的自動下載時，app 會自己下載與 Chrome 相符的 driver。

---

## 安裝

1. 從 [Releases](https://github.com/hsinming/autoemed/releases/latest) 下載 `autoemed-<版本>-embed.zip`。
2. 解壓縮到一個你可以寫入的資料夾，例如桌面或 `D:\autoemed`。不要放在 `C:\Program Files`。
3. 確認電腦已安裝 Google Chrome。

這個 zip 內含 Python，不需要另外安裝任何軟體。

---

## 使用方式

1. 執行 `autoemed.bat`。
2. 按 **Browse**，選擇 Excel 檔。
3. 檢查 **eMedical No. 清單** 與 **Flagged (manual)** 清單，確認數量正確。
4. 按 **Start**。Chrome 會開啟 eMedical 網站。
5. 在 Chrome 中登入並完成 email 2FA。你有 5 分鐘的時間進入 Case search 頁面。
6. app 逐一處理病例。結果會出現在 **成功** 與 **失敗** 清單中。
7. 要中途停止時，按 **Stop**。目前的病例處理完後，批次就會停止。按過 Stop 之後，要重新開啟 app 才能再執行批次。

勾選 **Kill Browser After Completion** 後，批次結束時 app 會關閉 Chrome。

### Excel 檔的格式

- 工作表中要有一個內容剛好是 `eMedical No.` 的標題儲存格。app 讀取它下方的每一列。
- 黑字且無底色的儲存格是要自動處理的病例。
- 字不是黑色或有底色的儲存格是 Flagged Case，app 不會處理它們。沒有數字的說明列不算病例。

### app 產生的檔案

這些檔案都在 `autoemed.bat` 所在的資料夾中：

| 檔案 | 內容 |
|---|---|
| `log.txt` | 詳細記錄。登入失敗或發生錯誤時，請先看這個檔案。 |
| `run_logs\run_<日期>_<時間>.jsonl` | 每個批次的 Run Log。 |
| `drivers\<版本>\chromedriver.exe` | app 自己下載的 ChromeDriver。Chrome 更新後，app 會再下載新版。 |

### 常見問題

- **按 Start 後 Chrome 沒有開啟**：查看 `log.txt` 中的 `Browser error` 或 `ChromeDriver download failed`。app 用 Windows 內建的 `curl.exe` 下載 driver，所以電腦必須能連到 `googlechromelabs.github.io` 與 `storage.googleapis.com`。
- **狀態列顯示 `No eMedical No. read.`**：Excel 檔中沒有 `eMedical No.` 標題，或所有病例都是 Flagged Case。

---

## 開發

開發環境使用 [uv](https://docs.astral.sh/uv/getting-started/installation/)。

```bash
uv sync                                  # 安裝依賴
uv run python main.py                    # 啟動 GUI
uv run python scripts/quality_gate.py    # syntax、lint、tests、test protection
```

- **CI**：每個 PR 都在 Windows 與 Python 3.10 上執行 `quality_gate.py`。CI 失敗時，PR 不能合併到 `main`。
- **Smoke Test**：`uv run python main.py --smoke "<eMed No.>"` 會在真實的 eMedical 網站上做唯讀檢查。只能由人執行，因為你要自己登入。
- **Release**：修改 `main.py` 的 `VERSION` 與 `pyproject.toml` 的版本，然後執行 `uv lock`。在 `CHANGELOG.md` 加上該版本的段落並合併，再 push `v<版本>` tag。GitHub Actions 會建置 embed zip，並建立 draft release。

`build_app.ps1` 用 Nuitka 建置執行檔，只供本機使用。Release 使用 `build_embed.ps1`，原因見 [ADR-0003](docs/adr/0003-release-ships-the-embed-build.md)。

### 專案結構

```
autoemed/
├── main.py              # 主程式（Excel 讀取、瀏覽器自動化、批次流程、GUI）
├── build_embed.ps1      # Release 用的 embed 版建置腳本
├── build_app.ps1        # Nuitka 建置腳本（本機用）
├── scripts/             # quality_gate.py（Tester）與 commit_gate.py
├── tests/               # 測試，不連線到 eMedical
├── docs/adr/            # 架構決策紀錄
├── CHANGELOG.md         # 版本變更（Release notes 的來源）
├── GLOSSARY.md          # 專案用語
└── .github/workflows/   # CI 與 Release
```

---

## 授權

本專案採用 **MIT License**，詳見 [LICENSE](LICENSE)。

## 聯絡方式

如果有問題，請開 [Issue](https://github.com/hsinming/autoemed/issues)，或寄信到 hsinming.chen@gmail.com。
