# Excel FISHER, FISHERINV, PHI, GAUSS and STANDARDIZE caches

Microsoft Excel for Windows 16.0, build 20625 (EXCEL.EXE 16.0.20625.20174,
x64), created `evidence/stat-transforms.xlsx` on December 7, 2026 with
Windows locale pl-PL (decimal separator `,`, system separators in use). The
source baseline is `3addce8c9aa6b008b24eea23733082c0b01c8d6d`. The workbook
is the unchanged Excel output, SHA-256
`637257becd5e7c19659928742ff8aed1cb6beca903c8e45d9317ff28c93b5993`
(16,758 bytes).

`Cases!D2:D186` holds 185 formulas: FISHER 41, FISHERINV 33, PHI 29,
GAUSS 33 and STANDARDIZE 49. They cover typical positive, negative and zero
arguments, domain endpoints, native error literals and error precedence,
numeric and nonnumeric text, Boolean literals, references to numbers, text,
Booleans, a true blank, a formula returning `""` and errors (`Inputs!A1:A13`),
and precision boundaries. Columns A:C hold the case id, function and category.

The capture script starts a dedicated hidden Excel through COM, refuses to
reuse an existing Excel process, sets manual calculation without calculation
on save, writes every formula with `Range.Formula2`, runs
`CalculateFullRebuild`, reads `Value2`, `Formula2`, `Formula` and `Text`,
saves with `SaveAs` (xlOpenXMLWorkbook), closes the workbook and quits Excel.

## Saved file

- All 185 saved caches match the pre-save COM `Value2` bit for bit: 116
  numeric cells (omitted `c/@t`, 17 significant digits) and 69 error cells
  (`t="e"`). No `cm` attribute or `xl/metadata.xml` part was written, so these
  scalar Formula2 entries are stored as ordinary formulas.
- PHI and GAUSS are stored with the future-function prefix
  (`_xlfn.PHI`, `_xlfn.GAUSS`, 62 cells). FISHER, FISHERINV and STANDARDIZE
  are stored without a prefix.
- `calcPr` is `calcMode="manual" calcOnSave="0"`.
- The formula empty input is saved as `t="str"` with `<f>""</f>` and no `<v>`;
  the true blank has no cell element.

## Parser normalization

Excel rewrote 22 of the written formulas. `Formula2` reads back the
normalized text, which is also what the file stores:

- `0.9999999999999999` became `0.999999999999999` (15 significant digits), so
  FISHER-011 equals FISHER-009.
- `1E-15`, `1E-8` and `1E-17` became plain decimals such as
  `0.000000000000001`; `1E100` became `1E+100`.
- `1E-308` became `0`, so `STANDARDIZE(…,1E-308)` returns `#NUM!` for a
  zero standard deviation.
- `1E308` is rejected by `Formula2` (0x800A03EC); the script uses
  `9.99999999999999E307` instead.

## Behaviour and discrepancies

The inspector compares 97 literal-argument cases with 50-digit reference
values. Excel agrees within one unit in the last place except for the
following, all recorded in `evidence/saved-caches.json`:

| Case | Excel | Exact result |
|---|---|---|
| `FISHER(±1E-20)`, `FISHER(1E-300)` | 0 | ±1E-20, 1E-300 |
| `FISHERINV(±1E-20)` | 0 | ±1E-20 |
| `PHI(±38)` | 0 | 1.0972E-314 (subnormal) |
| `PHI(1.4E154)` | `#NUM!` | 0 (the square overflows) |
| `GAUSS(1)` | 0.34134474606854304 | 0.3413447460685429 (2 ulp) |
| `GAUSS(±1E-15)` | ±3.9894228040143279E-16 | ±3.989422804014327E-16 (2 ulp) |
| `GAUSS(1E-8)` | 3.9894227921166703E-9 | 3.989422804014327E-9 (relative error 3E-9) |
| `STANDARDIZE(9.99999999999999E307,-9.99999999999999E307,9.99999999999999E307)` | `#NUM!` | 2 (x−mean overflows) |
| `STANDARDIZE(1E-307,0,10)`, `STANDARDIZE(2^-1074,0,1)` | 0 | subnormal results |

`GAUSS(±1E-20)` is exact, so the small-argument cancellation appears between
about 1E-15 and 1E-8 rather than at the smallest inputs. Other boundaries:

- FISHER returns `#NUM!` for |x| ≥ 1, including TRUE; `FISHER(1-2^-53)` is
  18.714973875118524. FISHERINV(18) is 0.99999999999999956, FISHERINV(19)
  and beyond are exactly ±1, and ±710, ±1E100 and 9.99999999999999E307
  return ±1 rather than an error.
- `PHI(37.5)` is 1.7282337322841054E-306; `PHI(±40)` and `PHI(±1E150)` are 0.
  `GAUSS(9)` and larger cache exactly ±0.5. `GAUSS(8)` is
  0.49999999999999933 but `GAUSS(-8)` is -0.4999999999999994, so the two
  tails are not symmetric.
- STANDARDIZE returns `#NUM!` for a zero or negative standard deviation and
  for overflow, 0 for equal x and mean (also with sd 1E-300) and for underflow.
  `STANDARDIZE(1,,1)` treats the omitted mean as 0.
- `-0.5^2`, `-2^2` and `-1^2` negate before exponentiation (0.25, 4, 1).

Coercion:

- Literal text is parsed with the Windows locale: `"0.5"` and `" -0.5 "`
  give `#VALUE!` under pl-PL while `"1"`, `"50%"`, `"-1E-1"` and `"1E-20"`
  convert. A referenced text cell (`Inputs!A2` "0.5", `Inputs!A13` "1") is
  converted the same way: `"1"` converts, `"0.5"` is `#VALUE!` under pl-PL.
- `"abc"`, `""` and a referenced formula `""` give `#VALUE!`.
- Literal and referenced TRUE/FALSE convert to 1/0. A referenced true blank
  is 0 (so `STANDARDIZE(1,0,blank)` is `#NUM!`).
- Errors propagate from the first erroneous argument in left-to-right order,
  whether it is an error literal or text that fails to convert:
  `STANDARDIZE("abc",#N/A,1)` is `#VALUE!`, `STANDARDIZE(#N/A,"abc",1)` is
  `#N/A`, and argument errors win over a nonpositive standard deviation.

The locale-dependent text cases should be rerun under an en-US separator
setting before they are treated as locale-independent expectations.

## Replay

Verify the original file on any platform with Python 3.11 or later. The
inspector reads the ZIP/XML directly, checks the SHA-256, every cache, cell
type and stored formula prefix against `capture.json`, and rewrites
`saved-caches.json`.

```powershell
python -I ./inspect_caches.py ./evidence
```

Reproduce the experiment on Windows with desktop Excel and PowerShell 7 into a
new directory. A new run produces a new file hash.

```powershell
./Capture-ExcelStatTransforms.ps1 -OutputDirectory ./replay-output
python -I ./inspect_caches.py ./replay-output
```
