# Outlook DeDupe Tool

安全偵測並處理 Microsoft Outlook 桌面版中的重複郵件。

## 系統需求

- **作業系統**：Windows 10 / 11
- **Python**：3.10+
- **Outlook**：Microsoft Outlook 桌面版（已設定至少一個 Profile）
- **禁止使用**：Microsoft Graph API、EWS、任何雲端服務

## 安裝

```bash
cd OutlookDeDupe
pip install -r requirements.txt
```

## 啟動

```bash
python main.py
```

## 使用流程

1. **選擇 Profile**：啟動後自動偵測本機 Outlook Profile。若只有一個會自動選用，多個則需手動選擇。
2. **勾選資料夾**：左側 TreeView 顯示帳號與信件匣結構，勾選欲參與比對的資料夾。
3. **設定策略**：
   - **Dry Run**（預設）：僅預覽，不移動任何郵件
   - **保留最早的一封**：將較新的重複郵件移至 Duplicates 資料夾
   - **保留最新的一封**：將較舊的重複郵件移至 Duplicates 資料夾
4. **設定時間差**：0～1800 秒，用於比對日期時的容忍範圍（預設 0 = 精確比對）。
5. **按下「開始」**：開始掃描，可隨時暫停或取消。
6. **查看結果**：完成後自動產生 JSON 與 CSV 報告於 `reports/` 目錄。

## 專案結構

```
OutlookDeDupe/
├── main.py                     # 程式進入點
├── config.json                 # 使用者設定
├── requirements.txt            # 依賴套件
│
├── core/
│   ├── outlook_profile.py      # Profile 列舉（Registry）
│   ├── outlook_session.py      # COM Session 管理
│   ├── folder_walker.py        # 帳號/Store/Folder 遍歷
│   ├── duplicate_engine.py     # 重複判斷核心引擎
│   ├── action_executor.py      # 資料夾建立與郵件搬移
│   └── report_writer.py        # JSON / CSV 報告輸出
│
├── gui/
│   ├── main_window.py          # 主視窗
│   ├── profile_selector.py     # Profile 選擇元件
│   ├── folder_tree_model.py    # TreeView + 三態 Checkbox
│   ├── options_panel.py        # 策略與參數設定
│   ├── progress_panel.py       # 進度條與日誌
│   └── worker_thread.py        # QThread 背景工作執行緒
│
├── reports/                    # 報告輸出目錄（自動建立）
├── docs/
│   └── phase1-system-design.md # 系統設計文件
└── tests/
```

## 核心設計原則

### 資料安全
- **永不刪除郵件**：重複郵件僅「移動」至 `Duplicates YYYYMMDD HHMMSS` 資料夾
- **跨資料夾衝突不處理**：同一重複出現在不同信件匣 → 僅輸出報告
- **取消不回滾**：已移動的郵件保留在 Duplicates，可手動還原

### Idempotent（冪等性）
- 所有名稱以 `Duplicates` 開頭的資料夾自動跳過，不參與比對
- 重複執行不會產生額外的移動或副作用
- Dry Run 模式完全無副作用

### 帳號隔離
- 每個 Store（帳號）為獨立處理單位
- 嚴禁跨帳號比對或跨帳號移動郵件

### 重複判斷邏輯（三層漸進）
1. **Message-ID**：若存在，直接作為唯一識別
2. **欄位組合**：Subject + From + To/Cc + SentOn + ReceivedTime + 附件數量
3. **內容 Hash**：Body SHA-256 + 附件 SHA-256 確認

## 報告格式

報告輸出於 `reports/` 目錄：
- `dedupe_report_YYYYMMDD_HHMMSS.json`：完整 JSON 報告
- `dedupe_report_YYYYMMDD_HHMMSS.csv`：摘要 CSV

## 授權

本專案採用 [MIT License](LICENSE) 授權。
