# 🩺 ExcelFormulaDoctor

**Broken Excel formula paste karo — galti Hinglish mein samjho, sudhara formula pao.**

`#VALUE!`, `#REF!`, `#NAME?` office ka kaam rok dete hain, aur online
explanations hard English mein hoti hain. ExcelFormulaDoctor formula ko
parse karke batata hai *kyun* error aa raha hai — plain Hinglish mein —
aur jahan safe ho, wahan fixed formula bhi suggest karta hai.
**100% offline, Python standard library only, zero dependencies.**

> Companion project to [SheetSaaf](https://github.com/Zanster01) (offline
> Excel/CSV cleaner) — SheetSaaf data saaf karta hai, Doctor formula.

## Demo

```bash
python3 -m excel_formula_doctor "=VLOOKUP(A2,Sheet1!A:D,5)"
```

```text
Formula: =VLOOKUP(A2,Sheet1!A:D,5)
❌ [VLOOKUP_COL_TOO_BIG] VLOOKUP column 5 range se bahar hai
   Kyun: Aapka range sirf 4 column chauda hai, lekin aap 5va column maang rahe ho — isiliye #REF! aata hai. Yaad rakho: column number range ke andar gina jata hai, sheet ke column letter se nahi.
   Fix:  Column number 4 ya kam rakho, ya range bada karo.
⚠️ [VLOOKUP_APPROXIMATE] VLOOKUP mein exact-match (FALSE) nahi hai
   Kyun: Chautha argument na do to VLOOKUP 'lagbhag match' dhoondhta hai aur chup-chaap galat row ki value de sakta hai — salary/price wali sheet mein ye sabse khatarnak galti hai.
   Fix:  Aakhir mein ,FALSE jodo taaki exact match hi mile.
💡 [VLOOKUP_NA_RISK] #N/A ka risk: value na mili to?
   Kyun: Lookup value table mein na mili to #N/A aayega. Ye galti nahi hai, lekin report mein saaf dikhna chahiye.
   Fix:  Chaaho to poore formula ko IFERROR(...,\"Not found\") mein lapet do.
🔧 Sudhara hua formula (suggestion): =VLOOKUP(A2,Sheet1!A:D,4,FALSE)
```

Browser demo: [`demo.html`](demo.html) — single file, offline chalta hai,
koi data bahar nahi jata.

## Kya-kya pakadta hai (20 checks)

| Check | Example | Error jo bachta hai |
|---|---|---|
| Missing / extra bracket | `=SUM(A1:A10` | formula reject |
| Missing `=` | `SUM(A1:A10)` | text ban jata hai |
| `;` separator | `=SUM(A1;A10)` | formula reject |
| Unbalanced quotes | `=IF(A1>1,"Yes)` | formula reject |
| Function typo (difflib match) | `=VLOKUP(...)` | `#NAME?` |
| Unknown function | `=FOO(A1)` | `#NAME?` risk |
| Wrong argument count | `=ROUND(A1)` | formula reject |
| IF else missing | `=IF(A1>100,"Bada")` | `FALSE` dikhta hai |
| VLOOKUP column > range width | `A:D` mein column 5 | `#REF!` |
| VLOOKUP bina `FALSE` | 3-argument VLOOKUP | chup-chaap galat row |
| Text par arithmetic | `=A1+"Rs 500"` | `#VALUE!` |
| Quoted number | `="100"+A1` | `#VALUE!` risk |
| Text `+` se jodna | `="Ram"+" Kumar"` | `#VALUE!` (use `&`) |
| `/0` literal | `=A1/0` | `#DIV/0!` pakka |
| Unguarded division | `=A1/B1` | `#DIV/0!` risk → `IFERROR` fix |
| Error literal andar | `=SUM(#REF!)` | hamesha error |
| Trailing operator / empty arg | `=A1+`, `=SUM(A1,,A2)` | formula reject |
| Ulta / adhoora range | `A10:A2`, `A1:` | confusion / reject |
| Invalid cell (row 0) | `=A0+B1` | `#REF!` |
| Circular reference (`--cell`) | B2 mein `=B2+1` | gol-gol calculation |

Severity teen level ki hai: ❌ error, ⚠️ warning, 💡 tip.
Auto-fix sirf wahi hota hai jo bina data dekhe safe hai
(bracket band karna, `;`→`,`, typo, `FALSE`/`""` jodna, `IFERROR` guard).
Baaki jagah sirf samjhaya jata hai — andha fix nahi diya jata.

## Usage

```bash
git clone https://github.com/Zanster01/excel-formula-doctor.git
cd excel-formula-doctor

python3 -m excel_formula_doctor "=IF(A1>100,\"Bada\")"
python3 -m excel_formula_doctor --cell B2 "=B2+1"          # circular check
python3 -m excel_formula_doctor --file examples/broken_formulas.txt
python3 -m excel_formula_doctor --json "=SUM(A1:A10"       # machine-readable
echo "=A1/B1" | python3 -m excel_formula_doctor -
```

Exit code: `0` = koi hard error nahi, `1` = error mila (scripts/CI ke liye).

Library ki tarah:

```python
from excel_formula_doctor import diagnose
d = diagnose("=VLOOKUP(A2,Sheet1!A:D,5)")
print(d.ok, [i.code for i in d.issues], d.fixed_formula)
```

## How it works

- String-literal-aware scanner (`"a;b"` ke andar ka `;` nahi badalta),
  nested-call finder, top-level argument splitter, range-width calculator.
- Har check ek chhota, testable rule hai; corpus
  (`examples/corpus.csv`, `examples/broken_formulas.txt`) fictional hai —
  koi real sheet/data nahi.
- 29 unit tests: `python3 -m unittest discover -s tests -v`

## Honest limitations

- **Ye Excel engine nahi hai.** Cell ke andar ki values nahi dekh sakta,
  isliye "A1 mein text hai isliye #VALUE! aaya" pakka nahi keh sakta —
  sirf risk batata hai. Sahi formula bhi galat data par error de sakta hai.
- Array formulas, dynamic-array spill (`#SPILL!`), structured references
  (Tables), aur naye/regional functions poori tarah cover nahi hain;
  unknown function par warning aati hai, pakka error nahi.
- Auto-fix suggestion hai, guarantee nahi — paste karne se pehle apni
  sheet se mila lo (khaas karke VLOOKUP column clamp).
- Circular check sirf tab hai jab aap `--cell` se batao formula kis
  cell mein hai; poori workbook ka dependency graph nahi banta.

## Roadmap

- Hindi formula translator ("agar A1 bada hai to… " → `IF`)
- Google Sheets vs Excel compatibility checker
- Aur error patterns community corpus se

## License

MIT — see [LICENSE](LICENSE). Built by **Tushar Parihar (Zanster01)**.
