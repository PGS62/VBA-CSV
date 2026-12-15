# Errors
You can call `CSVRead` and `CSVWrite` both from spreadsheets (best with Excel 365 and [dynamic array formulas](https://support.microsoft.com/en-us/office/dynamic-array-formulas-and-spilled-array-behavior-205c6b06-03ba-4151-89a1-87a7eb36e531)) and from VBA. When an error occurs, the functions return a string starting with `#` and ending with `!` which gives an explanation of what went wrong.

So, to get robust error handling from VBA, you should wrap calls to `CSVRead` and `CSVWrite` inside calls to a function `ThrowIfError`:
```vba
FileContents = ThrowIfError(CSVRead("c:\path\filename.csv"))
```
[source](https://github.com/PGS62/VBA-CSV/blob/0dd19a63aa25f0fc1bad6e0aff8aaf0e5bcb249a/vba/VBA-CSV.xlsm/modCSVReadWrite.bas#L3481-L3670)

An alternative approach is to change the constant `m_ErrorStyle` (at the top of module `modCSVRead`) from , `es_ReturnString` to `es_RaiseError`, but in that case calls from spreadsheet formulas will return `#VALUE!` if any error happens, with no description provided.
