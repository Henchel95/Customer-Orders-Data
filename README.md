# Dirty Customers: Data Cleaning in Power Query

Cleaning a messy customer dataset (`dirty_customers.csv`) in Power Query, with the reasoning behind each decision.

- **Tool:** Power Query (M language)
- **Input:** `dirty_customers.csv`, 10,666 rows and 11 columns
- **Output:** `Dirty_Customers_cleaned.xlsx`

## Summary

| Problem | Scale | Approach |
|---|---|---|
| Four mixed date formats in `signup_date` | all 10,666 rows | Detect format per row, split, rebuild with `#date` |
| Placeholder and junk values in `age` | 1,965 invalid | Convert to number, null anything not a plausible age |
| Negatives, outliers and junk in `order_amount` | 1,476 invalid | Convert to number, null junk and placeholders |
| Inconsistent `account_status`, `country`, `region` | many variants | Standardize casing and labels |
| Blank and whitespace-only cells | multiple columns | Convert to null |
| Empty `unused_flag` column | 100% empty | Drop |
| Exact duplicate rows | 666 | Remove (10,000 unique customers remain) |
| Extra spaces inside `full_name` | 1,761 rows | Collapse to single spaces |
| Damaged and placeholder `notes` | about 3,900 rows | Null corrupted values, repair or flag the rest |

## 1. Dates

`signup_date` contained four formats mixed together:

| Format | Example | Rows |
|---|---|---|
| `dd-MM-yyyy` | 16-10-2023 | 2,698 |
| `yyyy-MM-dd` | 2023-04-10 | 2,671 |
| `MM/dd/yyyy` | 02/14/2023 | 2,602 |
| `Month dd, yyyy` | November 16, 2023 | 2,695 |

**Why not just Change Type:** Power Query guesses using the machine's locale. A value like `06-11-2023` can be silently read as the wrong day and month.

**Assumption:** in the dash format the first part exceeds 12 in 1,613 rows and the second never does, so it is day-first. In the slash format it is the reverse, so it is month-first. Rows where both parts are 12 or less (about 1,085 dash and 1,027 slash) cannot be verified individually and follow the same convention as their format.

**Note on `Date.FromText`:** the `Format` option is not supported in older Power Query versions, and wrapping it in `try ... otherwise null` hides the error. Splitting the text and using `#date` works everywhere.

Custom column (`signup_date_clean`):

```m
let
    s = Text.Trim(Text.From([signup_date])),
    months = {"January","February","March","April","May","June",
              "July","August","September","October","November","December"}
in
    if Text.Contains(s, "/") then
        let p = Text.Split(s, "/") in
        #date(Number.From(p{2}), Number.From(p{0}), Number.From(p{1}))
    else if Text.Length(s) = 10 and Text.At(s, 4) = "-" then
        let p = Text.Split(s, "-") in
        #date(Number.From(p{0}), Number.From(p{1}), Number.From(p{2}))
    else if Text.Length(s) = 10 and Text.At(s, 2) = "-" then
        let p = Text.Split(s, "-") in
        #date(Number.From(p{2}), Number.From(p{1}), Number.From(p{0}))
    else
        let p = Text.Split(s, " ") in
        #date(Number.From(p{2}),
              List.PositionOf(months, p{0}) + 1,
              Number.From(Text.Replace(p{1}, ",", "")))
```

How it works: detect the format from the separator and position, split into parts, then rebuild with `#date(year, month, day)`, reordering the parts per format.

**Validation:** all dates fall between 2023-01-01 and 2024-11-30, with none in the future.

## 2. Blanks to nulls

Empty and whitespace-only text becomes null across all columns. Do this before changing column types.

```m
Table.TransformColumns(
    PreviousStep,
    List.Transform(
        Table.ColumnNames(PreviousStep),
        (col) => {col, each if _ is text and Text.Trim(_) = "" then null else _}
    )
)
```

Placeholder text such as `N/A`, `none` and `-` is not a blank to Power Query and needs its own Replace Values step.

## 3. Age

Both columns were stored as text. `age` held:

- `-5` in 217 rows
- `999` in 186 rows
- `unknown`, `?`, `-` and spaces in 932 rows
- 630 rows already blank

The `-5` and `999` values are system placeholders, not real data. Anything that is not a plausible age becomes null. Rows are not deleted, because the rest of the customer's data is still valid. Values are not replaced with the mean either, because that invents data. Null is ignored by `Average`, `Sum` and `Median`, so statistics stay correct.

Custom column (`age_clean`):

```m
let n = try Number.From([age]) otherwise null
in if n = null or n < 0 or n > 120 then null else n
```

Result: age ranges from 18 to 89, with no negatives and no 999s.

## 4. Order amount

`order_amount` held:

- negatives in 330 rows (minimum -250)
- `1,000,000` placeholders in 186 rows, against a median of about 246
- `?` and `-` in 393 rows
- 567 rows already blank

Negatives could in principle be refunds, so I checked: only 16 of the 330 negatives had a refund-related note. They were therefore treated as invalid rather than as refunds.

Custom column (`order_amount_clean`):

```m
let n = try Number.From([order_amount]) otherwise null
in if n = null or n < 0 or n > 100000 then null else n
```

Result: amounts range from 5.01 to 499.96. If your business does record refunds as negatives, remove `n < 0` from the condition and add a flag column `[order_amount_clean] < 0` instead.

## 5. Categorical standardization

| Column | Before | After |
|---|---|---|
| `account_status` | Active, active, ACTIVE, ` Active`, Inactive, inactive | Active, Inactive |
| `country` | uk, UK, United Kingdom, United States, U.S.A., USA, usa | United Kingdom, United States Of America |
| `region` | north, south | North, South |

## 6. Dropped column

`unused_flag` was 100% empty and was removed.

## 7. Second-pass fixes

Issues found when reviewing the cleaned file.

### Duplicate rows (666)

Rows 10,001 to 10,666 were exact copies of the first 666 customers. Select all columns, then Home, Remove Rows, Remove Duplicates. Expected result: 10,000 rows.

### Double spaces inside names (1,761 rows)

`Text.Trim` only removes spaces from the ends, so `Jack  Anderson` survives it. Custom column (`full_name_clean`):

```m
Text.Combine(List.Select(Text.Split(Text.Trim([full_name]), " "), each _ <> ""), " ")
```

Split on spaces, drop the empty pieces, rejoin with one space. Wrap with `if [full_name] = null then null else ...` if names can be null.

### Notes column

- `Corrupted Note` (552 rows): originally garbled characters, so it carries no information. Replace with null.
- `Receivedpartial Refund` (666 rows): an encoding-damaged "Received partial refund" that lost its space during cleaning. Replace with `Received partial refund`.
- `Test`, `Sample` and `Lorem Ipsum Dolor Sit Amet` (about 2,700 rows): placeholder text. Null them or add a test-record flag.
- `Customer Requested Faster Shipping.` is the only note with a trailing period. Minor inconsistency.

```m
Table.ReplaceValue(PreviousStep, "Corrupted Note", null, Replacer.ReplaceValue, {"notes"})
Table.ReplaceValue(PreviousStep, "Receivedpartial Refund", "Received partial refund", Replacer.ReplaceValue, {"notes"})
```

### Column names

The cleaned file had `Sign_up Date`, `Age.` and `Order Amount` alongside `customer_id`. Use one style, for example `signup_date`, `age`, `order_amount`. Spaces and periods in names cause problems in SQL and Python.

## Data quality notes

- Some names look truncated at the source (`Frank Mille`, `Alice Johnso`) and the emails match them. This is in the original data and was left unchanged.
- The placeholder assumptions (`-5`, `999`, `1,000,000`) are inferred from patterns, not from a data dictionary. In a real project, confirm them with the data owner before nulling.

## Checklist

- [x] Dates parsed to a single date type
- [x] Age and order amount converted and invalid values nulled
- [x] Status, country and region standardized
- [x] `unused_flag` dropped
- [ ] Duplicates removed (10,000 rows)
- [ ] Names collapsed to single spaces
- [ ] Notes repaired or nulled
- [ ] Columns renamed consistently

## Key lessons

1. Profile the data before cleaning: count the patterns, do not guess.
2. Never trust automatic type conversion on mixed-format text.
3. Null means unknown. Deleting rows or filling with 0 or the mean distorts results.
4. `try ... otherwise null` is useful but hides errors. Remove it while debugging.
5. Verify the result after each step with column profiling.
