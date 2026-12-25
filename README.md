# Excel 編輯器 (excelViewer)

純網頁嘅 Excel / CSV 開啟同編輯工具。唔使安裝伺服器,唔使登入任何帳戶,資料只喺你部電腦嘅瀏覽器入面處理,唔會上傳。

## 功能

- 開啟 `.xlsx` `.xlsm` `.xls` `.csv`(拖放或按「開啟檔案」)
- 顯示並保留 `.xlsx`、`.xls` 嘅格式:顏色、字型、框線、對齊、欄寬列高、合併儲存格、凍結窗格、數字格式
- 直接改儲存格、公式列、公式即時重算,支援跨工作表(`=工作表2!A1`)同成欄、成列範圍(`A:A`、`1:1`)
- 支援函數:
  - 統計:`SUM` `AVERAGE` `MIN` `MAX` `COUNT` `COUNTA` `COUNTBLANK` `MEDIAN` `PRODUCT` `STDEV(.S/.P)` `STDEVP` `VAR(.S/.P)` `VARP` `LARGE` `SMALL` `RANK(.EQ)` `SUMPRODUCT` `SUBTOTAL`(只計篩選後見到嘅列)
  - 條件統計:`SUMIF(S)` `COUNTIF(S)` `AVERAGEIF(S)` `MAXIFS` `MINIFS`
  - 查找:`VLOOKUP` `HLOOKUP` `XLOOKUP` `LOOKUP` `INDEX` `MATCH` `CHOOSE` `ROW(S)` `COLUMN(S)`
  - 邏輯:`IF` `IFS` `SWITCH` `IFERROR` `IFNA` `AND` `OR` `XOR` `NOT` `TRUE` `FALSE` `NA` `ISBLANK` `ISNUMBER` `ISTEXT` `ISERROR` `ISNA`
  - 日期時間:`TODAY` `NOW` `DATE` `TIME` `DATEVALUE` `YEAR` `MONTH` `DAY` `HOUR` `MINUTE` `SECOND` `WEEKDAY` `WEEKNUM` `ISOWEEKNUM` `EDATE` `EOMONTH` `DATEDIF` `DAYS` `NETWORKDAYS` `WORKDAY`
  - 文字:`LEFT` `RIGHT` `MID` `LEN` `TRIM` `UPPER` `LOWER` `PROPER` `SUBSTITUTE` `REPLACE` `FIND` `SEARCH` `TEXT` `VALUE` `REPT` `EXACT` `CHAR` `CONCAT` `CONCATENATE` `TEXTJOIN`
  - 數學:`ROUND` `ROUNDUP` `ROUNDDOWN` `TRUNC` `INT` `MOD` `ABS` `SIGN` `SQRT` `POWER` `CEILING` `FLOOR` `MROUND` `PI` `RAND` `RANDBETWEEN`
- 直接輸入 `2026-01-05` 或 `2026/1/5` 會當係日期,可以用嚟計算
- 一開啟就係空白工作表,可直接輸入;亦可開啟現有檔案
- 格式工具列:粗體、斜體、底線、刪除線、字體大小、填色、字色、框線、對齊(左中右、上中下)、自動換行、合併儲存格、數字格式、增減小數位、清除格式
- 縮放只影響格線:兩指縮放、Ctrl+滾輪、Ctrl +/-/0,或右下角嘅按鈕(50%–300%)
- 輸入公式時,喺 `=`、`(`、`,` 或運算符號之後點選或拖拉格仔、欄名、列號,就會插入參照;漏咗嘅右括號會自動補上
- 工具分頁:檔案(新增、開啟、儲存、匯出)、格式、資料(插入刪除列欄、排序、搜尋取代)、檢視(標題、凍結窗格、淺色深色外觀)
- 「檢視」分頁嘅標題設定:用第一列作為欄名、第一欄作為列名;雙擊名稱可以修改(呢個設定唔會存入檔案,資料會照常保留)
- 框線面板:可連續畫線,揀線條粗幼、樣式同顏色,再按一次就移除;面板開住時可以改選其他儲存格,亦可拖走。直接按「框線」會重複上次嘅畫法
- 拖曳欄名或列號邊界調整欄寬列高(雙擊自動調整,選多欄多列可一次調整)
- 填滿控點:拖曳選取範圍右下角,按規律延伸數字、「項目1、項目2」類文字,公式會自動調整參照;雙擊控點填滿到相鄰資料末端;Ctrl+D 向下填滿、Ctrl+R 向右填滿
- 右鍵選單(儲存格、欄名、列號、工作表分頁),可插入或刪除、清除、排序、自動調整欄寬列高、重新命名或複製或刪除工作表
- 搜尋與取代(Ctrl+F、Ctrl+H):標示全部符合項目,支援區分大小寫、整格相符、全部取代
- 篩選(資料分頁或 Ctrl+Shift+L):標題列每欄有箭嘴,可勾選或搜尋要顯示嘅項目、由小到大或由大到小排序,可以多欄一齊篩選。篩選隱藏咗嘅列唔會被複製、清除、改格式、填滿或刪除影響;篩選會存入 `.xlsx`,亦會讀取檔案原有嘅篩選
- 排序:依選取欄由小到大或由大到小,自動偵測標題列,整列一齊移動,公式參照會跟住調整
- 凍結首列、首欄或目前位置;名稱方塊可輸入 `B5` 或 `A1:C3` 跳轉
- 拖曳或 Shift+方向鍵選取多格,複製、剪下、貼上(程式內複製貼上會連格式一齊帶走)、清除
- 復原(Ctrl+Z)、重做(Ctrl+Y 或 Ctrl+Shift+Z),多工作表
- 快捷鍵:Ctrl+B/I/U、Ctrl+方向鍵跳到資料邊緣、Ctrl+Home/End、PageUp/PageDown、Shift+F10 或選單鍵開右鍵選單
- 儲存為 `.xlsx`(Ctrl+S),或匯出目前工作表為 CSV

## 使用

網址(開啟 GitHub Pages 後):<https://sam0610.github.io/excelViewer/>

或者喺本機行:

```sh
python3 -m http.server 8000
# 然後用瀏覽器開 http://localhost:8000
```

## 儲存方式

| 瀏覽器 | 儲存 |
| --- | --- |
| Chrome / Edge | 彈出「另存新檔」視窗,可揀位置;揀返原檔會由系統確認是否取代 |
| Safari / Firefox | 下載成新檔,放喺瀏覽器下載位置 |

程式唔會靜默覆蓋原檔。

## 設為 Excel 預設開啟程式(Mac)

1. 用 Chrome 或 Edge 打開網址,選單入面選「安裝 Excel 編輯器」(Chrome:網址列右邊嘅安裝圖示;Edge:選單 → 應用程式 → 將此網站安裝為應用程式)。
2. 喺 Finder 揀一個 `.xlsx` 檔,按 Command+I(取得資訊),喺「打開方式」揀「Excel 編輯器」,再按「全部更改⋯」。
3. 之後雙擊 Excel 檔就會用呢個程式開。

已安裝嘅程式離線都可以用。有新版本時,連網開啟會自動更新。

## 已知限制

- 儲存時唔會保留:圖表、圖片、條件式格式、資料驗證(下拉選單)、巨集、樞紐分析表。
- `.ods`、CSV 同 Excel 95 或更舊嘅 `.xls` 只讀到資料,冇格式。
- 表格(Table)樣式只支援「中等 1–7」,儲存時會變成一般儲存格格式。
- 公式只支援上面列出嘅函數,未支援已命名範圍、表格參照同陣列公式(包括會溢出多格嘅結果)。其他函數會顯示檔案內原有嘅結果,用 Excel 開啟會重新計算。
- 開啟有密碼保護嘅檔案會失敗。

## 檔案

- `index.html`:整個程式(單一頁面)
- `lib/`:第三方元件 [SheetJS](https://sheetjs.com/) 0.18.5(Apache-2.0)、[ExcelJS](https://github.com/exceljs/exceljs) 4.4.0(MIT)
- `manifest.webmanifest`、`sw.js`、`icon*`:安裝成應用程式、註冊開啟 Excel 檔同離線使用
