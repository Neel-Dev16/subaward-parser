# Subaward Parser

This is a small .NET 10 console app for reading the attached subaward budget spreadsheets.

It prints the subrecipients found in each file, then prints a combined total by subrecipient.

## Requirements

- .NET 10 SDK

## Run the App

From the repository root:

```bash
dotnet run
```

The app reads Excel files from the `Data` folder by default. A different folder can also be passed in:

```bash
dotnet run -- /path/to/spreadsheet-folder
```

## Run the Tests

```bash
dotnet test tests/SubawardParser.Tests/SubawardParser.Tests.csproj
```

## Notes

- The parser looks for the `Other Direct Costs` section.
- It reads rows that start with `Subaward:`.
- The subrecipient name can be in the same cell as `Subaward:` or in the next cell to the right.
- I included the following `Exempt Subaward Costs (>$25k)` row in the subaward total when it appears right under a subaward row.
- If a subaward row has an amount but no name, I skip it because there is no subrecipient name to group by.

For the cost share example, I include the columns under the `Total` heading. If this were a production request, I would confirm whether cost share should be included with sponsor costs or shown separately.

## Questions I Would Ask in Real Work

- Should cost-share amounts be included, reported separately, or excluded?
- If a subaward row has no name but has an amount, should it be flagged as a data-quality issue instead of skipped?
- Can one workbook contain multiple budget tabs that should all be reported?
- Are there other versions of this template that should be added to the tests?
