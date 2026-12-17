# Deskmate：只在自己電腦開的 Outlook 工作網頁

打開瀏覽器就看到今天要處理的事：待處理信件、我答應的事、等別人回覆、今天的行程、
會議邀請、附件中心、本週工作摘要、我的待辦。
只讀這台電腦上的 Outlook，信件資料不會送出這台電腦。各功能的用法見 `使用說明.txt`。

## 怎麼重做一包（在你自己的電腦跑）

需要一台能上網、有 Python 和 pip 的 Windows 電腦。

```
git clone https://github.com/bockybocky/deskmate.git
cd deskmate
python build_lib.py
```

跑完會產生 `Deskmate_v<版本>.zip`。把它帶進公司，解壓縮到 `C:\Deskmate`，雙擊 `app.py`。

## 怎麼驗過的

- 用免安裝版 Python 3.15.3（關掉 site-packages，模擬什麼都沒裝的電腦）啟動，
  首頁和八個功能頁都回應正常。
- 在路徑有空格和中文的乾淨資料夾解壓縮後再跑一次，一樣正常。
- 讀 Outlook：家裡那台 Outlook 沒設信箱帳號，回的是 Outlook 自己的「您未連線」，
  表示程式已經接上 Outlook；實際讀信要在公司電腦驗。

## 加新功能

做一個新的 `xxx_tool.py`（照 `calendar_tool.py` 的寫法），再到 `app.py` 的 `TOOLS` 清單加一行。
