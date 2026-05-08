# Subaward Parser

In this project I built a small .NET console application that reads the sample Excel budget files and finds the subaward information from them.

The app starts by reading all `.xlsx` files from the `Data` folder. For each spreadsheet, it opens the workbook and checks each worksheet. I used ClosedXML because it makes it easier to read Excel files in C# without manually parsing the file.

My main logic is in `ExcelReader`. First, I find the `Other Direct Costs` section because the subaward rows are listed under that part of the budget. After that, I go row by row and look for rows that start with `Subaward:`.

Some files have the subrecipient name in the same cell, like `Subaward: Mayo`. Other files have `Subaward:` in one cell and the name in the next cell. I handled both cases.

For the amount, I read the total amount column for that row. If the next row is `Exempt Subaward Costs (>$25k)`, I add that amount too because it is still part of the same subaward total.

After reading all files, the app prints two things:

- the subrecipients found in each file
- the combined total for each subrecipient across all files

I also added a unit test for the first sample spreadsheet. The test checks that `Indiana`, `Mayo`, `Purdue`, and `Florida` are found in `SubawardBudgetExample1.xlsx`.

Assumptions I made:

- I assumed the subaward rows will always be under the `Other Direct Costs` section.
- I assumed a valid subaward row starts with `Subaward:`.
- I assumed the subrecipient name can be either in the same cell as `Subaward:` or in the next cell to the right.
- I assumed the `Exempt Subaward Costs (>$25k)` row right below a subaward row belongs to that same subaward, so I added it to the total.
- If a subaward row has no name, I skipped it because I would not know what subrecipient to group it under.

Questions I would ask if this was real work:

- Should cost share amounts be included in the total, or should they be shown separately?
- What should happen if a subaward row has an amount but no subrecipient name?
- Can one file have more than one budget sheet that should be included?
- Are there other versions of this spreadsheet format that the app should support?

To run the app:

```bash
dotnet run
```

To run the test:

```bash
dotnet test tests/SubawardParser.Tests/SubawardParser.Tests.csproj
```
