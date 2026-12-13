# MyGetWordPlainText

這是一份Word內容解析的練習專案，利用OpenXml類別解析特定字串與表格，然後寫入至excel的解決過程。程式是 C# Windows Forms，最後更新於 2019 年。

專案以微軟範例程式 CSOpenXmlGetPlainText（原始檔頭註明 Copyright Microsoft Corporation、Microsoft Public License）為基礎修改，原本的英文說明文件保留在 `C#/CSOpenXmlGetPlainText/Documentation/ReadMe.htm`。

## 功能

程式處理的是「規格代號編碼原則」一類的 Word 文件，把裡面的編碼表整理成 Excel。視窗上有三個步驟各自的按鈕：

1. **Create Excel**（`GetWordPlainText.cs`）：開啟選定的 `.docx`，逐段讀取內容。
   - 段落文字中含有「52」但不含「規格」的，當作主料選型代碼；
   - 之後遇到的表格，略過第一列（標題列），其餘每一列的儲存格依序寫入 Excel，並在第一欄填上對應的主料選型代碼；
   - 輸出一個工作表名為 `plm` 的 Excel，欄位為「主料選型代碼、位數、規格、編碼說明」，存到「Excel Path」指定的位置。
2. **Reset Excel**：重新開啟上一步的 Excel，對第 2、3 欄去除空白，並把第 2、3、4 欄中以空白分隔的多個值改用 `$` 串接（處理第 2 到 999 列）。
3. **Final Excel**：讀取整理後的 Excel，依「位數」拆出起始位數與長度（例如 `1─4` 會變成起始 1、長度 4），把「編碼說明」中以 `$` 分隔、`代號=標籤` 形式的內容拆成多列，另存到結果路徑欄位（視窗下方沒有標籤的文字框）指定的新 Excel。新檔欄位為「主料選型代碼、位數、規格、編碼代號、編碼標籤、起始位數、長度」，每個主料選型代碼前會先補兩列固定的「類別」與「區分」。

另外保留了範例原有的「Save as Text」，可把畫面上的文字存成 `.txt`。

## 使用方式

1. 用 Visual Studio 開啟 `C#/CSOpenXmlGetPlainText.sln`，建置後執行（產出檔名為 `CSUsingOpenXmlPlainText.exe`）。
2. 按「Open」選擇 Word 檔，確認「Excel Path」與下方結果路徑兩個欄位。
3. 依序按「Create Excel」、「Reset Excel」、「Final Excel」。

## 環境需求

- Windows、Visual Studio 2015（`.suo` 放在 `.vs/.../v14`）
- .NET Framework 4.0 Client Profile
- NuGet 套件：DocumentFormat.OpenXml 2.7.2、ClosedXML 0.87.1（已一併放在 `C#/packages/`）

## 使用前要注意

- 三個路徑欄位的預設值在 `MainForm.Designer.cs` 中寫死為某台電腦桌面上的資料夾，換電腦要先改。
- 解析規則是針對特定格式的文件寫的（以「52」判斷代碼段落、表格第一列為標題），其他格式的 Word 文件不適用。（待作者補充：適用的文件格式範例）
- 「Reset Excel」與「Final Excel」固定只處理到第 999 列。
- Word 檔是以可寫入模式開啟（`WordprocessingDocument.Open(filepath, true)`），檔案被 Word 開著時會無法讀取。
- 「Create Excel」執行後，畫面上的純文字欄位不會出現內容（程式沒有把段落文字加入回傳值）。
- 專案裡一併提交了 `bin/`、`obj/` 建置產出與 `.suo` 檔。
