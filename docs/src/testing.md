# Testing

Both versions, the add-in and the VBA module, are tested before each release. Most of the tests are shared: the same test suite runs against either version, so it also checks that the two give the same results.

## The shared tests

The tests live in the workbook [VBA-CSV.xlsm](https://github.com/PGS62/VBA-CSV/tree/main/workbooks), which can run them against the VBA module or against the add-in.

- **331 tests of `CSVRead`.** Each reads one of the 239 [test files](https://github.com/PGS62/VBA-CSV/tree/main/testfiles), or some CSV text, with a given set of arguments, and compares the result with the expected one. The [test code](https://github.com/PGS62/VBA-CSV/blob/main/vba/VBA-CSV.xlsm/VBA/modCSVTest.bas) is in `modCSVTest.bas`, and the worksheet "Test" lists every test with its arguments. The tests cover almost all of the code in `modCSVReadWrite.bas`.
- **Round-trip tests.** These write data with `CSVWrite` and read it back with `CSVRead`, many times over, with different encodings (ANSI, UTF-8, UTF-16), line endings (Windows, Unix and old Mac), delimiters and date formats, and with line feeds inside quoted fields. They also check that `CSVRead` detects the delimiter, the encoding and the line endings by itself. The code is in [`modCSVTestRoundTrip.bas`](https://github.com/PGS62/VBA-CSV/blob/main/vba/VBA-CSV.xlsm/VBA/modCSVTestRoundTrip.bas).
- **Worksheet tests.** The worksheets "CSVReadTests", "CSVWriteTests" and "DateParsingTest" call the functions as worksheet formulas, the VBA module's version beside the add-in's, and check that each gives the expected result. These cover what the tests from VBA can't: how arguments arrive from cells, and how results are returned to the sheet. "CSVWriteTests" also checks the errors `CSVWrite` returns for invalid arguments.

## The add-in's own tests

- **Test harness.** The project [`CSVReadWrite.AddIn.TestHarness`](https://github.com/PGS62/VBA-CSV/tree/main/dotnet-addin/CSVReadWrite.AddIn.TestHarness) tests the add-in's code directly, without Excel. It checks argument handling, encodings, reading in chunks and the IntelliSense help, and tests number conversion in depth:
  - Every number `CSVRead` reads must be the nearest double to the text. 300,000 random numbers are checked against an exact calculation, along with known hard cases.
  - 1,000,000 doubles must survive being written by `CSVWrite` and read back.
  - The text `CSVWrite` writes for 100,000 doubles of each of several kinds is checked against the expected text.
- **Smoke test.** [`Run-SmokeTest.ps1`](https://github.com/PGS62/VBA-CSV/blob/main/dotnet-addin/vba/Run-SmokeTest.ps1) checks the installed add-in end to end in a hidden copy of Excel: the worksheet functions, and the methods called from VBA both [late-bound and early-bound](install-addin.md#Calling-the-add-in-from-VBA).
- **Build check.** On every push to GitHub, the add-in is rebuilt from source and compared with the committed files, which must be identical. See [Security](security.md) for why that matters and how to do the same check yourself.

The tests are in the [source code](https://github.com/PGS62/VBA-CSV); the instructions for running the add-in's tests are in [dotnet-addin/README.md](https://github.com/PGS62/VBA-CSV/blob/main/dotnet-addin/README.md).
