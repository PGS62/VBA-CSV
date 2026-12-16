# Errors
You can call `CSVRead` and `CSVWrite` both from spreadsheets (best with Excel 365 and [dynamic array formulas](https://support.microsoft.com/en-us/office/dynamic-array-formulas-and-spilled-array-behavior-205c6b06-03ba-4151-89a1-87a7eb36e531)) and from VBA. When an error occurs, the functions return a string starting with `#` and ending with `!` which gives an explanation of what went wrong.

So, to get robust error handling from VBA, you should wrap calls to `CSVRead` and `CSVWrite` inside calls to a function `ThrowIfError`:
```vba
FileContents = ThrowIfError(CSVRead("c:\path\filename.csv"))
```
[source](https://github.com/PGS62/VBA-CSV/blob/main/vba/VBA-CSV.xlsm/VBA/modCSVReadWrite.bas)

An alternative approach is to change the constant `m_ErrorStyle` (at the top of module `modCSVReadWrite`) from `es_ReturnString` to `es_RaiseError`, but in that case calls from spreadsheet formulas will return `#VALUE!` if any error happens, with no description provided.

## Calling the add-in from VBA

[Called from VBA](install-addin.md#Calling-the-add-in-from-VBA), the add-in's `CSVRead` and `CSVWrite` also return an error string rather than raising an error. `ThrowIfError` is part of the VBA module, not the add-in, so copy this one into a module of your own:

```vba
Public Function ThrowIfError(Data As Variant) As Variant
    ThrowIfError = Data
    If VarType(Data) = vbString Then
        If Left$(Data, 1) = "#" Then
            If Right$(Data, 1) = "!" Then
                Err.Raise vbObjectError + 1, , CStr(Data)
            End If
        End If
    End If
End Function
```

and use it in the same way:

```vba
Dim CSV As New CSVReadWrite.ComServer, FileContents As Variant
FileContents = ThrowIfError(CSV.CSVRead("c:\path\filename.csv"))
```

The error's `Description` is the add-in's explanation of what went wrong. If you are [moving from the VBA version](install-addin.md#Moving-from-the-VBA-version), remember that removing `modCSVReadWrite` removes its `ThrowIfError` too.
