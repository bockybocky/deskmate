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

## 為什麼換掉 pywin32、拿掉 start.bat（2026-12-17）

第二版（v1.0-offline）帶進公司時，**壓縮檔被防毒軟體攔下**。
原因：`pywin32` 解開後有 `.dll`、`.pyd`、`.exe`（例如 `pythonservice.exe`、`Pythonwin.exe`、
`PyISAPI_loader.dll`），加上 `start.bat`，共二十多個程式檔。研究單位的防毒看到壓縮檔裡夾程式檔就擋。

改法：壓縮檔裡**一個程式檔都不放**。
- 讀 Outlook 改用 `comtypes`：純 Python，靠 Windows 內建的 ctypes 叫 Outlook，沒有任何 .dll。
  用 `dynamic=True`，不產生型別包裝檔、不寫硬碟。
- `markupsafe` 的加速檔（.pyd）刪掉，它會自動改用純 Python 版。
- 拿掉 `start.bat`，改成雙擊 `app.py` 啟動；出錯時黑色視窗會停住讓人拍照。
- `build_lib.py` 打包完會自己檢查壓縮檔，裡面有 .exe／.dll／.pyd／.bat 等任何一種就算失敗、刪掉成品。
- 因為全是純 Python，公司 Python 升版也不用重做 `lib/`。

`lib/` 不放進倉庫；成品壓縮檔放在 Releases。

## 怎麼重做一包（在你自己的電腦跑）

需要一台能上網、有 Python 和 pip 的 Windows 電腦。

```
git clone https://github.com/bockybocky/deskmate.git
cd deskmate
python build_lib.py
```

跑完會產生 `Deskmate.zip`。把它帶進公司，解壓縮到 `C:\Deskmate`，雙擊 `app.py`。

## 怎麼驗過的

- 用免安裝版 Python 3.15.3（關掉 site-packages，模擬什麼都沒裝的電腦）啟動，
  首頁和八個功能頁都回應正常。
- 在路徑有空格和中文的乾淨資料夾解壓縮後再跑一次，一樣正常。
- 讀 Outlook：家裡那台 Outlook 沒設信箱帳號，回的是 Outlook 自己的「您未連線」，
  表示程式已經接上 Outlook；實際讀信要在公司電腦驗。

## 加新功能

做一個新的 `xxx_tool.py`（照 `calendar_tool.py` 的寫法），再到 `app.py` 的 `TOOLS` 清單加一行。
