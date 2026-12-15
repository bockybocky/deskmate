# Deskmate：只在自己電腦開的 Outlook 工作網頁

打開瀏覽器就看到今天要處理的事：待處理信件、我答應的事、等別人回覆、今天的行程、
會議邀請、附件中心、本週工作摘要、我的待辦。
只讀這台電腦上的 Outlook，信件資料不會送出這台電腦。各功能的用法見 `使用說明.txt`。

## 為什麼有 lib 資料夾（2026-12-15）

第一版的安裝步驟是 `pip install flask pywin32`。
公司電腦不能上網，這一步一定失敗，所以「傳進公司不能用」。

改法：在家裡有網路的電腦，把這兩個套件（含相依套件）下載成「給 Python 3.15 用」的版本，
直接解開放進 `lib/`。`app.py` 一開始就把 `lib/` 加進搜尋路徑，所以公司那邊**不用安裝**，
解壓縮就能跑。

- `flask` 那一串（網頁）大多是純 Python。`markupsafe` 有編譯過的加速檔，但沒有也能跑。
- `pywin32`（讀 Outlook）是編譯過的程式，**跟 Python 版本綁死**。公司 Python 升版，
  `lib/` 就要重做一包。`app.py` 啟動時版本不對會印一行「注意」提醒。
- `start.bat` 優先用 `py -3.15` 啟動，沒有 `py` 才用 `python`。

`lib/` 不放進倉庫（裡面是別人的編譯檔，約 22 MB）；成品壓縮檔放在 Releases。

## 怎麼重做一包（在你自己的電腦跑）

需要一台能上網、有 Python 和 pip 的 Windows 電腦。

```
git clone https://github.com/bockybocky/deskmate.git
cd deskmate
python build_lib.py          # 給 Python 3.15
python build_lib.py 3.16     # 公司升版到 3.16 時
```

跑完會產生 `Deskmate.zip`。把它帶進公司，解壓縮到 `C:\Deskmate`，雙擊 `start.bat`。

## 怎麼驗過的

- 用免安裝版 Python 3.15.3（關掉 site-packages，模擬什麼都沒裝的電腦）啟動，
  首頁和八個功能頁都回應正常。
- 在路徑有空格和中文的乾淨資料夾解壓縮後再跑一次，一樣正常。
- 讀 Outlook：家裡那台 Outlook 沒設信箱帳號，回的是 Outlook 自己的「您未連線」，
  表示程式已經接上 Outlook；實際讀信要在公司電腦驗。

## 加新功能

做一個新的 `xxx_tool.py`（照 `calendar_tool.py` 的寫法），再到 `app.py` 的 `TOOLS` 清單加一行。
