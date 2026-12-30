# BIGNUMBER

**Category**: EGTools-only function

Calculates with numbers beyond Excel's 15-digit limit. Results longer than 15 digits are returned as text with thousands separators.

## Syntax

```
=BIGNUMBER(operation, [decimals], value1, ...)
```

## Arguments

| Argument | Required | Description |
|---|---|---|
| operation | Required | operator or function as text: + - * / SUM AVERAGE MAX MIN STDEV.S STDEV.P VAR.S VAR.P PRODUCT COUNT MEDIAN MOD POWER |
| decimals | Optional | decimal places to round to; omitted: exact result (0 for /, AVERAGE, STDEV, VAR, negative POWER) |
| value1 | Required | number, number text (1,234,567 allowed) or range; enter 16+ digits as text |
| ... | Optional | the argument(s) above may be repeated |

## Returns

Returns a number when the result has 15 digits or fewer in total (integer plus decimal digits), otherwise text with thousands separators. Returns #VALUE! for an unknown operation or a value that cannot be read as a number, #DIV/0! for division by zero or too few values, and #NUM! when the result text exceeds the cell limit (32,767 characters, or 24,576 digits for a positive integer).

## Examples

| Formula | Result | Description |
|---|---|---|
| `=BIGNUMBER("+",,"1,234,567,890,123,456,789",1)` | 1,234,567,890,123,456,790 | Addition beyond 15 digits |
| `=BIGNUMBER("*",,"123,456,789,012","987,654,321")` | 121,932,631,124,487,120,852 | Product longer than 15 digits |
| `=BIGNUMBER("+",,0.1,0.2)` | 0.3 | 15 digits or fewer: returned as a number |
| `=BIGNUMBER("/",20,1,3)` | 0.33333333333333333333 | Division to 20 decimal places |
| `=BIGNUMBER("STDEV.S",3,{1,2,3,4})` | 1.291 | Sample standard deviation, 3 decimals |
| `=BIGNUMBER("POWER",,2,100)` | 1,267,650,600,228,229,401,496,703,205,376 | 2 to the power of 100 |
| `=BIGNUMBER("MOD",,"123,456,789,012,345,678,901",97)` | 31 | Remainder of a large number |
| `=BIGNUMBER("MEDIAN",,{4,1,3,2})` | 2.5 | Median |

## Notes

- Enter numbers of 16 or more digits as text (text-formatted cell or quotes). Excel turns the 16th digit onward into 0 when they are typed as numbers, so numeric cells of 10^15 or more return #VALUE!. Text inside a formula is limited to 255 characters; use a cell reference for longer numbers.
- In text, the comma is the thousands separator and the period is the decimal point. Values whose comma groups are not three digits, such as "1,5", return #VALUE!.
- When decimals is omitted, + - * SUM MAX MIN PRODUCT COUNT MEDIAN MOD POWER return the exact value, while / AVERAGE STDEV VAR and POWER with a negative exponent round to an integer. Rounding matches ROUND, including negative decimals.
- With several values, - and / work from left to right. Empty cells count as 0 for the operators (+ - * /), MOD and POWER and are skipped by the functions (SUM and so on).
- MOD (number, divisor) and POWER (base, exponent) take exactly two values. The result of MOD has the sign of the divisor, and the exponent of POWER must be an integer (otherwise #NUM!). COUNT counts only the values that can be read as numbers and ignores text and error cells.
- Results returned as text are ignored by Excel's SUM and similar functions, so use BIGNUMBER for follow-up calculations too. Spellings such as STDEV_S, VAR_P and AVR are also accepted.
- Supported: Excel 2010+. Always registered as `BIGNUMBER` on every Excel version.
