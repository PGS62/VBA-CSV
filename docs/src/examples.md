# Examples

## Read from URL

[Rdatasets](https://vincentarelbundock.github.io/Rdatasets/) provides 1,752 csv files including one containing names of passengers on the Titanic, their sex, age and passenger class, and whether or not they survived the sinking. In this file, missing data is indicated by the two characters `NA`.

To see the data in a worksheet, enter this formula[^1]:
`=CSVRead("https://vincentarelbundock.github.io/Rdatasets/csv/carData/TitanicSurvival.csv",TRUE,,,,,,,,,,,,,"NA",NA())`

![example3](assets/images/CSVReadTitanic.gif)

To load the data into an array in VBA:
```vba
Sub Demo()
    Dim TitanicData
    TitanicData = CSVRead(FileName:="https://vincentarelbundock.github.io" & _
                  "/Rdatasets/csv/carData/TitanicSurvival.csv", _
                  ConvertTypes:=True, MissingStrings:="NA")
End Sub
```
## Write and Read "round-tripping"

In the GIF below, strings, numbers, dates and Booleans in the input `Data` range are written to file with the formula `=CSVWrite(A2:D8,"C:\Temp\Test.csv")` at cell F2, and the file is read back with the formula `=CSVRead(F2,TRUE)` at cell J2, so that the original types of the fields are recovered. The formula `=CSVRead(F2,,FALSE)` at H2 demonstrates how `CSVRead` can display the "raw" contents of a text file by passing `Delimiter` as `FALSE`. Refresh your browser (F5) to replay the GIF.

![CSVReadWrite](assets/images/CSVReadWrite.gif)


[^1]: Assumes you're using Excel 365 or Excel 2021 with [dynamic array formulas](https://support.microsoft.com/en-us/office/dynamic-array-formulas-and-spilled-array-behavior-205c6b06-03ba-4151-89a1-87a7eb36e531). If you're using an older version of Excel, [this page](https://support.microsoft.com/en-us/office/create-an-array-formula-e43e12e0-afc6-4a12-bc7f-48361075954d) explains how to enter a formula that returns an array.
