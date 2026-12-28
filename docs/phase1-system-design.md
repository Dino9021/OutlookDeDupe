# 【第一階段：系統設計與架構說明】

## Outlook 重複信件偵測與處理工具

---

## 1. 專案結構（Project Layout）

```
OutlookDeDupe/
├── main.py                     # 程式進入點，啟動 QApplication
├── config.json                 # 使用者設定持久化
│
├── core/
│   ├── __init__.py
│   ├── outlook_profile.py      # Profile 列舉與選擇
│   ├── outlook_session.py      # COM Session 生命週期管理
│   ├── folder_walker.py        # 帳號/Store/Folder 樹狀遍歷
│   ├── duplicate_engine.py     # 重複判斷核心（Key 生成、Hash、衝突偵測）
│   ├── action_executor.py      # Duplicates 資料夾建立與郵件搬移
│   └── report_writer.py        # JSON / CSV / Console 報告輸出
│
├── gui/
│   ├── __init__.py
│   ├── main_window.py          # 主視窗佈局與 Signal 連接
│   ├── profile_selector.py     # Profile 選擇 UI（下拉選單或對話框）
│   ├── folder_tree_model.py    # QStandardItemModel + Checkbox 三態勾選
│   ├── options_panel.py        # 策略選擇、時間差設定
│   ├── progress_panel.py       # 進度條、日誌顯示區
│   └── worker_thread.py        # QThread 掃描工作執行緒
│
└── tests/
    ├── test_duplicate_engine.py
    ├── test_folder_walker.py
    └── test_action_executor.py
```

---

## 2. 模組職責與邊界

| 模組 | 職責 | 不做什麼 |
|---|---|---|
| **`outlook_profile.py`** | 透過 Windows Registry (`HKCU\Software\Microsoft\Office\16.0\Outlook\Profiles`) 列舉本機所有 Outlook Profile 名稱 | 不初始化 COM Session |
| **`outlook_session.py`** | 以指定 Profile 呼叫 `win32com.client.Dispatch("Outlook.Application").GetNamespace("MAPI").Logon(profile)` 建立唯一 Session；管理 Session 生命週期（建立/登出） | 不做資料夾遍歷 |
| **`folder_walker.py`** | 接收 `Namespace` 物件，遍歷所有 `Stores` → 每個 Store 的 `GetRootFolder()` → 遞迴子資料夾；**自動跳過名稱以 `Duplicates` 開頭的資料夾**；回傳樹狀結構供 GUI 渲染 | 不讀取任何郵件內容 |
| **`duplicate_engine.py`** | 接收「已勾選資料夾清單」（同一帳號內），讀取每封郵件屬性，生成 DedupKey，分群比對，輸出重複群組與跨資料夾衝突清單 | 不執行任何搬移/刪除 |
| **`action_executor.py`** | 依使用者策略，在帳號根目錄建立 `Duplicates YYYYMMDD HHMMSS` 資料夾，將重複郵件 `Move()` 至對應子資料夾 | 不永久刪除郵件 |
| **`report_writer.py`** | 輸出 JSON（必要）、CSV（可選）、Console log | 不做任何 Outlook 操作 |
| **`worker_thread.py`** | 在 `QThread` 中執行掃描與處理流程，透過 Signal 回報進度；支援暫停/取消旗標 | 不直接操作 UI 元件 |

---

## 3. 核心資料流程

### 3.1 啟動流程

```
main.py
  │
  ├─► outlook_profile.py
  │     Registry 列舉 Profiles
  │     ╰─ 1 個 → 自動選用
  │     ╰─ 多個 → profile_selector.py 讓使用者選
  │
  ├─► outlook_session.py
  │     Logon(selected_profile)
  │     回傳 Namespace 物件
  │
  ├─► folder_walker.py
  │     遍歷 Namespace.Stores
  │     每個 Store → 遞迴 GetRootFolder()
  │     過濾: 跳過 "Duplicates*" 資料夾
  │     回傳: List[AccountNode] 樹狀結構
  │
  └─► GUI 渲染 folder_tree_model.py
        使用者勾選資料夾 + 設定策略
```

### 3.2 執行流程

```
使用者按下 [開始]
  │
  ├─► worker_thread.py (QThread)
  │     │
  │     │  ┌── 逐帳號獨立處理 (嚴禁跨帳號) ───────────┐
  │     │  │                                          │
  │     ├──┤  1. 收集該帳號下所有已勾選資料夾          │
  │     │  │                                          │
  │     │  │  2. duplicate_engine.py                  │
  │     │  │     讀取每個資料夾的 Items                │
  │     │  │     為每封信生成 DedupKey                 │
  │     │  │     分群 → 找出重複群組                   │
  │     │  │     偵測跨資料夾衝突 → 標記不處理         │
  │     │  │                                          │
  │     │  │  3. action_executor.py                   │
  │     │  │     Dry Run → 僅輸出報告                 │
  │     │  │     保留最早/最新 →                      │
  │     │  │       建立 "Duplicates YYYYMMDD HHMMSS"  │
  │     │  │       建立鏡像子資料夾結構                │
  │     │  │       Move() 重複郵件                    │
  │     │  │                                          │
  │     │  └──────────────────────────────────────────┘
  │     │
  │     ├─► report_writer.py → JSON + CSV + Console
  │     │
  │     └─► Signal: finished / progress / error
  │
  └─► GUI 更新進度條、顯示摘要
```

---

## 4. Outlook Profile 設計細節

### 4.1 Profile 列舉方式

```
Registry Path:
  HKEY_CURRENT_USER\Software\Microsoft\Office\16.0\Outlook\Profiles\
  （Office 版本號需動態偵測：16.0 / 15.0 / 14.0）

每個子機碼名稱 = 一個 Profile 名稱
```

使用 `winreg` 模組讀取，**不依賴 COM**，確保在尚未初始化 Outlook Session 前就能取得清單。

### 4.2 Profile 使用原則

| 規則 | 說明 |
|---|---|
| 單一 Session | 每次執行僅允許一個 Profile，不可中途切換 |
| 先選後連 | 必須在 Profile 確定後才初始化 COM Session |
| 切換需重啟 | 若使用者需要處理另一個 Profile，須關閉並重新啟動程式 |
| COM 生命週期 | Session 在主視窗關閉時 `Logoff()` 並釋放 COM 參照 |

### 4.3 COM 初始化策略

```python
# 概念性虛擬碼，非最終實作
pythoncom.CoInitialize()  # 在 QThread 中必須獨立呼叫
outlook = win32com.client.Dispatch("Outlook.Application")
namespace = outlook.GetNamespace("MAPI")
namespace.Logon(profile_name)
```

**關鍵**：COM 物件是 apartment-threaded，`QThread` 中必須在該執行緒內部呼叫 `CoInitialize()` 並建立自己的 COM 物件，**不可跨執行緒傳遞 COM 物件參照**。

---

## 5. 多帳號存取模型

### 5.1 帳號 ↔ Store 對應

```
Namespace.Stores  (集合)
  ├── Store A  ←  帳號 user1@company.com (Exchange)
  │     └── GetRootFolder()
  │           ├── Inbox
  │           ├── Sent Items
  │           └── ...
  ├── Store B  ←  帳號 user2@gmail.com (IMAP)
  │     └── GetRootFolder()
  │           ├── INBOX
  │           └── ...
  └── Store C  ←  本機 PST 檔案
        └── GetRootFolder()
              └── ...
```

### 5.2 帳號隔離原則

| 原則 | 實作方式 |
|---|---|
| **獨立批次** | 外層迴圈以 `Store` 為單位，每個 Store 的勾選資料夾形成一個獨立任務 |
| **禁止跨帳號比對** | `duplicate_engine` 的輸入永遠只有「同一 Store 內的資料夾清單」 |
| **禁止跨帳號移動** | `Duplicates` 資料夾建立在該 Store 的 `GetRootFolder()` 下 |
| **帳號辨識** | 以 `Store.StoreID` 為唯一識別，`Store.DisplayName` 為顯示用途 |

---

## 6. 多資料夾掃描與 TreeView 勾選設計

### 6.1 TreeView 模型

使用 `QStandardItemModel`，每個節點為 `QStandardItem`，攜帶：

| 屬性 | 型別 | 說明 |
|---|---|---|
| `display_name` | `str` | 資料夾顯示名稱 |
| `entry_id` | `str` | `Folder.EntryID`（唯一識別） |
| `store_id` | `str` | 所屬 Store ID |
| `folder_path` | `str` | 完整路徑，用於報告 |
| `checkState` | `Qt.CheckState` | Checked / Unchecked / PartiallyChecked |

### 6.2 三態勾選邏輯

```
使用者勾選帳號節點 (Store)
  → 所有子資料夾遞迴設為 Checked

使用者取消某子資料夾
  → 向上遞迴：若同層有任一 Unchecked → 父節點設為 PartiallyChecked
  → 若同層全部 Unchecked → 父節點設為 Unchecked

使用者取消帳號節點
  → 所有子資料夾遞迴設為 Unchecked
```

### 6.3 資料夾過濾（Idempotent 關鍵）

在 `folder_walker.py` 遍歷時：

```
if folder.Name.startswith("Duplicates"):
    skip — 不加入樹、不讀取、不比對、不處理
```

這確保了：

- 重複執行不會將已處理的郵件再次納入比對
- TreeView 中不會顯示 Duplicates 資料夾
- 使用者無法意外勾選 Duplicates 資料夾

---

## 7. Idempotent（冪等性）完整設計

| 面向 | 機制 |
|---|---|
| **Duplicates 資料夾排除** | 遍歷時 `startswith("Duplicates")` 一律跳過 |
| **時間戳唯一資料夾** | 每次執行建立 `Duplicates YYYYMMDD HHMMSS`，不覆蓋前次結果 |
| **不重複移動** | 已在 Duplicates 資料夾中的郵件不參與比對，故不會被再次移動 |
| **Dry Run 無副作用** | Dry Run 模式不建立資料夾、不移動郵件，僅輸出 JSON 報告 |
| **跨資料夾衝突不處理** | 重複信出現在不同信件匣 → 僅記錄、不移動 |
| **報告不影響狀態** | JSON/CSV 報告寫入本機檔案系統，不影響 Outlook 資料 |

### 重複執行安全性保證

```
第一次執行: Inbox 有 100 封 → 發現 20 組重複 → 移動 15 封至 "Duplicates 20260402 143000"
第二次執行: Inbox 剩 85 封（Duplicates 資料夾被跳過）→ 不會產生額外移動
第三次執行: 結果與第二次完全相同 → 冪等
```

---

## 8. 重複信件判斷核心設計

### 8.1 信件類型判別

```python
def classify_mail(mail_item) -> MailType:
    """
    判斷依據：mail_item.Class == 43 (olMail)
    再依 Folder 類型判斷：
      - olFolderSentMail (5) → SentItem
      - 其他 → ReceivedItem
    備援：檢查 SenderEmailAddress 是否為帳號擁有者
    """
```

### 8.2 DedupKey 生成策略

#### 收件郵件（ReceivedItem）

```
Level 1 — Message-ID 存在:
  Key = hash(Message-ID)
  → 直接判定為重複，不需進一步比對

Level 2 — Message-ID 不存在:
  Key = hash(
    normalize(Subject),
    SenderEmailAddress,
    sorted(To + Cc),
    attachment_count,
    truncate_to_tolerance(SentOn),       # 套用時間差容忍
    truncate_to_tolerance(ReceivedTime)
  )

Level 3 — Level 2 Key 相同時:
  計算 Body hash (SHA-256)
  計算附件 hash (逐個附件名稱+大小+SHA-256)
  全部一致 → 確認為重複
```

#### 寄件備份（SentItem）

```
Key = hash(
    normalize(Subject),
    sorted(To + Cc),
    attachment_count,
    truncate_to_tolerance(SentOn)        # 無 ReceivedTime，僅用 SentOn
)
# Message-ID 可能不存在，不作為主要判斷依據
```

### 8.3 時間差容忍實作

```python
def truncate_to_tolerance(dt: datetime, tolerance_sec: int) -> datetime:
    """
    將時間截斷至 tolerance 的整數倍區間
    tolerance=0 → 精確比對（不截斷）
    tolerance=60 → 截斷至分鐘
    tolerance=300 → 截斷至 5 分鐘區間
    """
    if tolerance_sec == 0:
        return dt
    epoch = dt.timestamp()
    truncated = (epoch // tolerance_sec) * tolerance_sec
    return datetime.fromtimestamp(truncated)
```

### 8.4 跨資料夾衝突偵測

```
同一 DedupKey 的郵件群組中：
  if len(set(mail.folder_path for mail in group)) > 1:
      → 標記為 "CONFLICT"
      → 加入衝突報告
      → 不執行任何移動
```

---

## 9. Action Executor 處理流程

```
輸入: duplicate_groups: List[DuplicateGroup]
      strategy: "dry_run" | "keep_oldest" | "keep_newest"
      store_root_folder: COM Folder 物件

Step 1: 若 strategy == "dry_run"
          → 僅輸出報告，return

Step 2: 建立目標根資料夾
          store_root.Folders.Add("Duplicates 20260402 143000")

Step 3: 遍歷每個 duplicate_group:
          for group in groups:
              if group.is_conflict:
                  skip  (跨資料夾衝突不處理)

              keeper = select_keeper(group, strategy)  # 最早 or 最新
              to_move = [m for m in group.mails if m != keeper]

              for mail in to_move:
                  subfolder = get_or_create_subfolder(
                      dup_root, mail.original_folder_path
                  )
                  mail.com_object.Move(subfolder)

Step 4: 回傳移動結果清單供報告使用
```

---

## 10. GUI 佈局結構

```
┌─────────────────────────────────────────────────────────────┐
│  Outlook DeDupe Tool                               [—][□][✕]│
├─────────────────────────────────────────────────────────────┤
│  Profile: [ user-profile-1      ▼ ]     (唯一時自動填入)     │
├──────────────────────┬──────────────────────────────────────┤
│                      │  處理策略                              │
│  帳號與資料夾         │  ◉ Dry Run（不移動）                   │
│  ┌────────────────┐  │  ○ 保留最早的一封                      │
│  │ ☑ Account A    │  │  ○ 保留最新的一封                      │
│  │   ☑ Inbox      │  │                                      │
│  │   ☑ Sent Items │  │  時間差容忍（秒）                      │
│  │   ☐ Drafts     │  │  [ 0          ] (0~1800)             │
│  │ ☑ Account B    │  │                                      │
│  │   ☑ INBOX      │  ├──────────────────────────────────────┤
│  │   ☑ Sent       │  │  執行進度                              │
│  └────────────────┘  │  [████████░░░░░░░░░░░░] 45%          │
│                      │                                      │
│  [全選] [取消全選]    │  掃描中: Account A / Inbox             │
│                      │  已處理: 1,234 / 5,678 封             │
│                      │                                      │
│                      │  ┌─ 日誌 ──────────────────────────┐  │
│                      │  │ [INFO] 開始掃描 Account A       │  │
│                      │  │ [INFO] Inbox: 2,345 封郵件      │  │
│                      │  │ [WARN] 跳過 Duplicates 20260401 │  │
│                      │  │ [INFO] 發現 12 組重複            │  │
│                      │  └─────────────────────────────────┘  │
├──────────────────────┴──────────────────────────────────────┤
│         [ ▶ 開始 ]    [ ⏸ 暫停 ]    [ ✕ 取消 ]              │
└─────────────────────────────────────────────────────────────┘
```

---

## 11. 執行緒與 Signal/Slot 設計

```
MainWindow (UI Thread)
    │
    ├── Signal: start_scan(config)  ──────►  WorkerThread (QThread)
    │                                            │
    │   ◄── Signal: progress(int, str)  ◄────────┤  進度百分比 + 訊息
    │   ◄── Signal: log_message(str)    ◄────────┤  日誌文字
    │   ◄── Signal: scan_finished(result)◄───────┤  完成 + 結果物件
    │   ◄── Signal: error(str)          ◄────────┤  錯誤訊息
    │                                            │
    ├── pause_flag: threading.Event  ────────────┤  暫停控制
    └── cancel_flag: threading.Event ────────────┘  取消控制
```

### 暫停機制

Worker 在每封郵件處理後檢查 `pause_flag.wait()`，若被 clear 則阻塞等待。

### 取消機制

Worker 在每封郵件處理後檢查 `cancel_flag.is_set()`，若為 True 則安全退出迴圈，已移動的郵件保留在 Duplicates 資料夾中（不回滾，因為回滾本身可能失敗）。

### COM 執行緒安全

Worker 執行緒內部獨立呼叫 `pythoncom.CoInitialize()`，獨立建立 COM Session，**絕不從 UI 執行緒傳入 COM 物件**。

---

## 12. 風險與對策

| # | 風險 | 衝擊 | 對策 |
|---|---|---|---|
| 1 | COM 物件跨執行緒存取導致崩潰 | 程式閃退 | Worker 執行緒獨立 `CoInitialize` + 獨立 COM Session |
| 2 | 大量郵件（>50K）導致記憶體不足 | OOM | 分批讀取郵件（每次 500 封），生成 Key 後釋放 COM 參照 |
| 3 | `Mail.Move()` 過程中 Outlook 當掉 | 郵件遺失風險 | Move 是原子操作（COM 底層保證）；每次 Move 後記錄 EntryID 至日誌 |
| 4 | `Move()` 失敗（權限/鎖定） | 單封處理失敗 | try/except 包裹，記錄失敗郵件，繼續處理下一封 |
| 5 | 使用者勾選過多資料夾導致長時間執行 | UX 不佳 | 非 UI 執行緒 + 進度回報 + 暫停/取消機制 |
| 6 | Outlook Profile 不存在或已損壞 | 無法啟動 | 啟動時 Registry 檢查 + 友善錯誤提示 |
| 7 | 寄件備份缺少 Message-ID / ReceivedTime | 誤判 | 獨立的 SentItem 比對策略，容忍缺欄位 |
| 8 | 時間差容忍設過大導致誤判 | 非重複被歸為重複 | 多層比對（Key → Body Hash → 附件 Hash），僅 Key 相同不足以判定重複 |
| 9 | 重複執行時舊 Duplicates 資料夾被比對 | 冪等性破壞 | 資料夾遍歷時一律跳過 `Duplicates*` |
| 10 | 跨資料夾重複被自動處理 | 使用者預期外行為 | 跨資料夾衝突僅輸出報告，絕不自動處理 |

---

## 13. JSON 報告結構（概要）

```json
{
  "run_id": "20260402_143000",
  "profile": "Default Outlook Profile",
  "strategy": "keep_oldest",
  "time_tolerance_sec": 60,
  "accounts": [
    {
      "store_id": "...",
      "display_name": "user1@company.com",
      "folders_scanned": ["Inbox", "Sent Items"],
      "total_mails": 5678,
      "duplicate_groups": [
        {
          "dedup_key": "sha256:abc123...",
          "match_level": "message_id",
          "mails": [
            {
              "entry_id": "...",
              "subject": "Meeting Tomorrow",
              "from": "boss@company.com",
              "sent_on": "2026-03-15T10:00:00",
              "folder": "Inbox",
              "action": "moved"
            },
            {
              "entry_id": "...",
              "subject": "Meeting Tomorrow",
              "from": "boss@company.com",
              "sent_on": "2026-03-15T10:00:00",
              "folder": "Inbox",
              "action": "kept"
            }
          ]
        }
      ],
      "conflicts": [
        {
          "dedup_key": "sha256:def456...",
          "reason": "cross_folder",
          "folders_involved": ["Inbox", "Archive"],
          "mail_count": 2,
          "action": "none — report only"
        }
      ],
      "errors": [],
      "summary": {
        "groups_found": 45,
        "mails_moved": 40,
        "conflicts": 3,
        "errors": 0
      }
    }
  ]
}
```

---

## 14. 關鍵設計決策摘要

| 決策 | 選擇 | 理由 |
|---|---|---|
| Profile 列舉 | `winreg` 讀 Registry | COM Session 建立前就需要 Profile 清單 |
| COM 執行緒模型 | Worker 內獨立 `CoInitialize` + 獨立 Session | 避免 STA apartment 跨緒存取崩潰 |
| 帳號隔離 | 以 `Store` 為批次邊界 | 防止跨帳號比對/移動；符合 Outlook 資料模型 |
| Duplicates 資料夾命名 | `Duplicates YYYYMMDD HHMMSS` | 時間戳確保唯一性；`startswith("Duplicates")` 確保冪等跳過 |
| 重複判斷 | 三層漸進（Message-ID → 欄位組合 → Body/附件 Hash） | 平衡效能與準確度 |
| 跨資料夾重複 | 僅報告、不處理 | 「寧可保守，不可誤刪」核心原則 |
| 取消後不回滾 | 已移動的郵件留在 Duplicates | 回滾本身有失敗風險，保留在 Duplicates 可手動還原 |

---

## 最重要原則

> **寧可保守，也不可誤刪郵件。**
> **任何不確定或衝突情況，一律只輸出報告、不自動處理。**
