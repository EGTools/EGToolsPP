# EXRATE

**Category**: EGTools-only function

Looks up the KRW standard exchange rate for a date (up to 10 days back).

## Syntax

```
=EXRATE([currency], [date])
```

## Arguments

| Argument | Required | Description |
|---|---|---|
| currency | Optional | 3-letter code, e.g. USD (default), EUR, JPY… |
| date | Optional | date or date text, e.g. "2026-11-20" (default today); invalid values return #VALUE! |

## Returns

Returns the KRW standard exchange rate as a numeric scalar. Returns #VALUE! when the date is an empty cell, empty string, unparseable text, a logical, an error value, a number outside the valid date range (0, negative, after 9999-12-31) or a future date. Dates before 1990-03-02 (start of the market average rate system) return #N/A without a network call; an unsupported currency code or no published rate within the 10-day look-back also returns #N/A.

## Examples

| Formula | Result | Description |
|---|---|---|
| `=EXRATE("USD")` |  | Result depends on date and network |
| `=EXRATE("USD","2026-11-20")` |  | Date as text — result depends on network |
| `=EXRATE("USD",DATE(2026,11,20))` |  | Date as serial number — result depends on network |
| `=EXRATE("USD",2026-11-20)` | #N/A | Unquoted, it is subtraction (1995 = 1905-06-17), so #N/A |

## Notes

- Fetches the standard rate from smbs.biz (Seoul Money Brokerage) over HTTP — a network connection is required.
- If no rate is published for the date, it looks back up to 10 days (holidays).
- The date accepts a date serial number (any time fraction is ignored) or text DATEVALUE can convert ("2026-11-20", "2026/11/20", "2026-11-20 15:30"). Korean dot style ("2026.11.20", "2026.11.20.") is also accepted; leading/trailing spaces are trimmed.
- CNY is mapped to CNH automatically. Registered non-macro and thread-safe for parallel recalculation.
- An array in the currency and date returns #VALUE! — for multiple items, copy the formula down row by row.
- Writing `=EXRATE("USD", 2026-11-20)` without quotes is arithmetic (2026-11-20 = 1995 → 1905-06-17) and returns #N/A — quote it as `"2026-11-20"` or use `DATE(2026,11,20)`.
- Supported: Excel 2010+. Always registered as `EXRATE` on every Excel version.
