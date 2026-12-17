# Installing the VBA module

The VBA module, `modCSVReadWrite.bas`, is imported into a workbook or add-in of your own. It works
in 64-bit and 32-bit Excel, and in Word and PowerPoint, and needs no installing, so it is the one
to use if you can't install add-ins. It is the version that this project, then called VBA-CSV, offered up to v0.33. In 64-bit
Excel, the [C# add-in](install-addin.md) is faster, and you install it once for all your
workbooks.

Install either the add-in or the VBA module, not both. They have the same function names, so
with both installed a worksheet formula might call either one.

## Installing

1. Download `modCSVReadWrite.bas` from the [latest release](https://github.com/PGS62/VBA-CSV/releases).
2. Import `modCSVReadWrite.bas` into your project (Open VBA Editor, `Alt + F11`; File > Import File).
3. Add three references (In VBA Editor Tools > References)
   * `Microsoft Scripting Runtime`  
   * `Microsoft VBScript Regular Expressions 5.5`  
   * `Microsoft ActiveX Data Objects 6.1 Library`  

   ![The References dialog with the three references ticked](https://user-images.githubusercontent.com/18028484/202697906-283c287f-9c8c-49cb-8818-cde58c1d9bb0.png)

4. If you plan to call the functions from worksheet formulas then you might like to tell Excel's Function Wizard about them (their descriptions, and a "Help on this function" link to this site) by adding calls to `RegisterCSVRead` and `RegisterCSVWrite` to the project's `Workbook_Open` event, which lives in the `ThisWorkbook` class module.
```vba
Private Sub Workbook_Open()
    RegisterCSVRead
    RegisterCSVWrite
End Sub
```
5. Alternatively (or in addition), install [Excel-DNA Intellisense](https://github.com/Excel-DNA/IntelliSense) and copy the worksheet `_Intellisense_` from `VBA-CSV-Intellisense.xlsx` (in the [latest release](https://github.com/PGS62/VBA-CSV/releases)) into the same workbook into which you copied `modCSVReadWrite`.
