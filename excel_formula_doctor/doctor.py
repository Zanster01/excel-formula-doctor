"""ExcelFormulaDoctor core: explain broken Excel formulas in Hinglish.

Pure standard library. This is a *pattern / lightweight-parser* checker,
not a full Excel engine: it never evaluates cell values (it cannot see
your workbook), so it flags structural mistakes and well-known error
risks, and only auto-fixes changes that are safe without knowing data.
"""
from __future__ import annotations

import difflib
import re
from dataclasses import dataclass, field, asdict

KNOWN_FUNCTIONS = {
    "ABS", "AND", "AVERAGE", "AVERAGEIF", "AVERAGEIFS", "CEILING", "CHOOSE",
    "CLEAN", "CONCAT", "CONCATENATE", "COUNT", "COUNTA", "COUNTBLANK",
    "COUNTIF", "COUNTIFS", "DATE", "DAY", "EXACT", "FIND", "FLOOR", "HLOOKUP",
    "IF", "IFERROR", "IFNA", "INDEX", "INDIRECT", "INT", "ISBLANK", "ISERROR",
    "ISNA", "ISNUMBER", "LEFT", "LEN", "LOOKUP", "LOWER", "MATCH", "MAX",
    "MID", "MIN", "MOD", "MONTH", "NOT", "NOW", "OR", "POWER", "PROPER",
    "RAND", "REPLACE", "RIGHT", "ROUND", "ROUNDDOWN", "ROUNDUP", "SEARCH",
    "SQRT", "SUBSTITUTE", "SUM", "SUMIF", "SUMIFS", "SUMPRODUCT", "TEXT",
    "TODAY", "TRIM", "UPPER", "VALUE", "VLOOKUP", "XLOOKUP", "YEAR",
}

# Minimum / maximum argument counts for functions we check arity for.
ARITY = {
    "IF": (2, 3), "VLOOKUP": (3, 4), "HLOOKUP": (3, 4), "INDEX": (2, 3),
    "MATCH": (2, 3), "IFERROR": (2, 2), "IFNA": (2, 2), "SUMIF": (2, 3),
    "COUNTIF": (2, 2), "AVERAGEIF": (2, 3), "LEFT": (1, 2), "RIGHT": (1, 2),
    "MID": (3, 3), "ROUND": (2, 2), "VALUE": (1, 1), "LEN": (1, 1),
    "TRIM": (1, 1), "DATE": (3, 3), "XLOOKUP": (3, 6),
}

ERROR_LITERALS = ("#REF!", "#VALUE!", "#DIV/0!", "#N/A", "#NAME?", "#NUM!", "#NULL!")


@dataclass
class Issue:
    code: str
    severity: str  # "error" | "warning" | "tip"
    title: str
    explanation: str  # Hinglish, plain words
    suggestion: str


@dataclass
class Diagnosis:
    formula: str
    ok: bool
    issues: list = field(default_factory=list)
    fixed_formula: str | None = None

    def to_dict(self):
        return {
            "formula": self.formula,
            "ok": self.ok,
            "issues": [asdict(i) for i in self.issues],
            "fixed_formula": self.fixed_formula,
        }


# ---------- small parsing helpers (string-literal aware) ----------

def _outside_strings(s: str):
    """Yield (index, char) for chars not inside a double-quoted string."""
    in_str = False
    i = 0
    while i < len(s):
        ch = s[i]
        if ch == '"':
            if in_str and i + 1 < len(s) and s[i + 1] == '"':  # escaped ""
                i += 2
                continue
            in_str = not in_str
            i += 1
            continue
        if not in_str:
            yield i, ch
        i += 1


def _mask_strings(s: str) -> str:
    """Replace string contents with spaces (quotes kept), same length."""
    out = list(s)
    in_str = False
    i = 0
    while i < len(s):
        if s[i] == '"':
            if in_str and i + 1 < len(s) and s[i + 1] == '"':
                out[i] = out[i + 1] = " "
                i += 2
                continue
            in_str = not in_str
            i += 1
            continue
        if in_str:
            out[i] = " "
        i += 1
    return "".join(out)


def split_args(inner: str) -> list[str]:
    """Split a function-argument string on top-level commas."""
    if inner.strip() == "":
        return []
    args, depth, cur, in_str = [], 0, [], False
    i = 0
    while i < len(inner):
        ch = inner[i]
        if ch == '"':
            if in_str and i + 1 < len(inner) and inner[i + 1] == '"':
                cur += ['"', '"']; i += 2; continue
            in_str = not in_str
        elif not in_str:
            if ch == "(":
                depth += 1
            elif ch == ")":
                depth -= 1
            elif ch == "," and depth == 0:
                args.append("".join(cur).strip()); cur = []; i += 1; continue
        cur.append(ch); i += 1
    args.append("".join(cur).strip())
    return args


def find_calls(formula: str):
    """Return [(NAME, start_index, inner_args_string, end_index)] for NAME(...)."""
    masked = _mask_strings(formula)
    calls = []
    for m in re.finditer(r"([A-Za-z_][A-Za-z0-9_.]*)\s*\(", masked):
        name = m.group(1).upper()
        open_idx = masked.index("(", m.start())
        depth = 0
        for j in range(open_idx, len(masked)):
            if masked[j] == "(":
                depth += 1
            elif masked[j] == ")":
                depth -= 1
                if depth == 0:
                    calls.append((name, m.start(), formula[open_idx + 1:j], j))
                    break
        else:  # unbalanced: take rest as inner
            calls.append((name, m.start(), formula[open_idx + 1:], len(formula) - 1))
    return calls


def _col_to_num(col: str) -> int:
    n = 0
    for ch in col.upper():
        n = n * 26 + (ord(ch) - 64)
    return n


def range_width(range_ref: str) -> int | None:
    """Columns in A:D / A2:D50 / $A$2:$D$50 style refs, else None."""
    ref = range_ref.strip().replace("$", "")
    ref = ref.split("!")[-1]  # drop sheet name
    m = re.fullmatch(r"([A-Za-z]+)\d*\s*:\s*([A-Za-z]+)\d*", ref)
    if not m:
        return None
    return abs(_col_to_num(m.group(2)) - _col_to_num(m.group(1))) + 1


def _replace_outside_strings(s: str, old: str, new: str) -> str:
    idx = [i for i, ch in _outside_strings(s) if ch == old]
    out = list(s)
    for i in idx:
        out[i] = new
    return "".join(out)


# ---------- main diagnosis ----------

def diagnose(raw: str, cell: str | None = None) -> Diagnosis:
    formula = (raw or "").strip()
    issues: list[Issue] = []
    fixed = formula

    def add(code, severity, title, explanation, suggestion):
        if code not in {i.code for i in issues}:
            issues.append(Issue(code, severity, title, explanation, suggestion))

    if not formula:
        add("EMPTY", "error", "Formula khaali hai",
            "Kuch likha hi nahi hai, isliye Excel kuch calculate nahi karega.",
            "Example: =SUM(A1:A10) likho.")
        return Diagnosis(formula, False, issues, None)

    # 1) Missing leading =
    if not formula.startswith("="):
        add("MISSING_EQUALS", "error", "'=' missing hai",
            "Formula '=' se shuru nahi ho raha, isliye Excel isko plain text "
            "samjhega, calculation nahi karega.",
            "Shuru mein '=' lagao.")
        fixed = "=" + fixed.lstrip()

    masked = _mask_strings(fixed)

    # 2) Unbalanced quotes
    if fixed.count('"') % 2 == 1:
        add("UNBALANCED_QUOTES", "error", "Quote band nahi hua",
            "Ek double-quote (\") khula reh gaya hai. Excel ko samajh nahi "
            "aata text kahan khatm hota hai.",
            "Har khule \" ke liye band wala \" lagao, jaise \"Yes\".")

    # 3) Semicolon separator (some locales / copy-paste se aata hai)
    if ";" in masked:
        add("SEMICOLON_SEPARATOR", "error", "';' ki jagah ',' chahiye",
            "Aapke formula mein arguments ';' se alag kiye gaye hain. "
            "Indian/English Excel aur Google Sheets mein ',' (comma) chalta hai, "
            "warna formula accept hi nahi hoga.",
            "Saare ';' ko ',' se badal do (text ke andar wala ';' nahi badla gaya).")
        fixed = _replace_outside_strings(fixed, ";", ",")
        masked = _mask_strings(fixed)

    # 4) Bracket balance
    opens = masked.count("(")
    closes = masked.count(")")
    if opens > closes:
        add("MISSING_BRACKET", "error", f"{opens - closes} bracket band nahi hue",
            "Jitne '(' khule hain utne ')' band nahi hue. Excel ya to error "
            "dega ya khud guess karke galat jagah band kar dega.",
            f"Aakhir mein {opens - closes} baar ')' lagao — lekin pehle check karo "
            "bracket sahi jagah band ho raha hai.")
        fixed = fixed + ")" * (opens - closes)
    elif closes > opens:
        add("EXTRA_BRACKET", "error", f"{closes - opens} extra ')' hai",
            "Band bracket zyada hain, khule kam. Excel formula lega hi nahi.",
            "Extra ')' hatao, khaas karke aakhir wala.")
        # Safe fix only for trailing extra brackets.
        trimmed = fixed.rstrip()
        while closes > opens and trimmed.endswith(")"):
            trimmed = trimmed[:-1].rstrip(); closes -= 1
        fixed = trimmed
    masked = _mask_strings(fixed)

    # 5) Error literals already inside, e.g. pasted #REF!
    for err in ERROR_LITERALS:
        if err in fixed.upper():
            add("ERROR_LITERAL", "error", f"Formula mein {err} hai",
                "#REF! matlab jis cell/range ki taraf ishara tha wo delete ho "
                "gaya. Baaki error codes bhi formula ke andar likhe hon to "
                "result hamesha error hi aayega.",
                "Delete hue range ki jagah sahi range likho, ya formula dobara banao.")
            break

    # 6) Trailing / doubled operators, empty arguments
    body = masked[1:].strip() if masked.startswith("=") else masked.strip()
    if body and body[-1] in "+-*/^&=<>,":
        add("TRAILING_OPERATOR", "error", "Formula operator par khatm ho raha hai",
            f"Aakhir mein '{body[-1]}' hai lekin uske baad koi value nahi. "
            "Excel ko dusri value chahiye.",
            "Ya to aage value/cell likho, ya aakhri operator hatao.")
    if re.search(r"(?<![<>=!])==|,,|\(\s*,|,\s*\)", masked):
        add("EMPTY_ARGUMENT", "error", "Khaali argument / double comma",
            "Do comma ke beech kuch nahi hai, ya bracket ke turant baad comma "
            "hai. Excel isko khaali value samajhta hai aur aksar error deta hai.",
            "Khaali jagah par value likho ya extra comma hatao. "
            "IF mein khaali chhodna hai to \"\" likho.")
    if re.search(r"[+\-*/^]{2,}", masked.replace("--", "")):
        # '--' is a legit double-unary trick, already excluded above.
        add("DOUBLE_OPERATOR", "warning", "Do operator ek saath",
            "Jaise 'A1++B1' ya 'A1**B1' — Excel isko samajh nahi pata. "
            "Power ke liye sirf ek '^' use hota hai, '**' nahi.",
            "Ek operator hatao; power ke liye =A1^2 likho.")

    # 7) Text in arithmetic -> #VALUE! risk ; text joined with +
    for m in re.finditer(r'"([^"]*)"\s*([+\-*/^])|([+\-*/^])\s*"([^"]*)"', fixed):
        text = m.group(1) if m.group(1) is not None else m.group(4)
        op = m.group(2) or m.group(3)
        if text is None:
            continue
        if re.fullmatch(r"-?\d+(\.\d+)?", text.strip()):
            add("QUOTED_NUMBER", "warning", "Number quotes mein hai",
                f"\"{text}\" text hai, number nahi. Kuch jagah Excel khud "
                "badal deta hai, kuch jagah #VALUE! de deta hai.",
                f"Quotes hata kar sirf {text.strip()} likho.")
            fixed = fixed.replace(f'"{text}"', text.strip(), 1)
        elif op == "+" and not re.search(r"\d", text):
            add("TEXT_PLUS", "error", "Text jodne ke liye '+' nahi, '&' use hota hai",
                "Do text ko '+' se jodne par #VALUE! aata hai. Excel mein "
                "text jodne ka operator '&' hai.",
                "'+' ki jagah '&' lagao, jaise =\"Ram\"&\" Kumar\".")
        else:
            add("TEXT_IN_ARITHMETIC", "error", "#VALUE! ka risk: text par calculation",
                f"\"{text}\" ek text hai, is par '{op}' wala calculation nahi "
                "ho sakta — yahi #VALUE! error ki sabse common wajah hai. "
                "Agar ye value kisi cell se aa rahi hai to cell mein number "
                "ki jagah text (jaise 'Rs 500' ya space) ho sakta hai.",
                "Text hatao, ya number nikaalne ke liye VALUE() use karo. "
                "Cell wali value hai to pehle cell saaf karo (SheetSaaf jaisa tool madad karega).")
        break

    # 8) Division: literal /0, and unguarded division -> #DIV/0! risk
    if re.search(r"/\s*0(?![\d.])", masked):
        add("DIVIDE_BY_ZERO", "error", "Zero se divide ho raha hai",
            "Kisi bhi number ko 0 se divide karne par #DIV/0! aata hai. "
            "Ye pakka error hai.",
            "Denominator (neeche wali value) check karo.")
    elif "/" in masked and "IFERROR" not in masked.upper():
        # Only warn when denominator is a cell/range, not a plain number.
        if re.search(r"/\s*\(?\s*\$?[A-Za-z]{1,3}\$?\d+", masked):
            add("DIVIDE_UNGUARDED", "warning", "#DIV/0! ka risk: division bina guard ke",
                "Jis cell se divide kar rahe ho wo khaali ya 0 hua to #DIV/0! "
                "aayega. Report mein ek error poori sheet kharab dikhata hai.",
                "Formula ko IFERROR(...,0) mein lapet do, ya pehle "
                "IF(denominator=0,0,...) se check karo.")
            fixed = "=IFERROR(" + fixed[1:] + ",0)"

    # 9) Function-level checks
    for name, _start, inner, _end in find_calls(fixed):
        if name not in KNOWN_FUNCTIONS:
            close = difflib.get_close_matches(name, KNOWN_FUNCTIONS, n=1, cutoff=0.72)
            if close:
                add("FUNCTION_TYPO", "error", f"Function ka naam galat lagta hai: {name}",
                    f"'{name}' naam ka koi Excel function nahi hai, isliye "
                    f"#NAME? error aayega. Lagta hai aapka matlab {close[0]} tha.",
                    f"{name} ki jagah {close[0]} likho.")
                fixed = re.sub(rf"\b{name}\s*\(", close[0] + "(", fixed, count=1, flags=re.I)
            else:
                add("UNKNOWN_FUNCTION", "warning", f"Anjaan function: {name}",
                    f"'{name}' common Excel/Sheets functions mein nahi mila. "
                    "Spelling galat hai to #NAME? aayega. (Add-in ya naye "
                    "version ka function hai to ye warning ignore karo.)",
                    "Spelling check karo.")
            continue

        args = split_args(inner)
        if name in ARITY:
            lo, hi = ARITY[name]
            if len(args) < lo:
                add("TOO_FEW_ARGS", "error", f"{name} mein arguments kam hain",
                    f"{name} ko kam se kam {lo} arguments chahiye, mile {len(args)}. "
                    "Excel formula lega hi nahi.",
                    f"{name} ke {lo}–{hi} arguments poore karo.")
            elif len(args) > hi:
                add("TOO_MANY_ARGS", "error", f"{name} mein arguments zyada hain",
                    f"{name} zyada se zyada {hi} arguments leta hai, mile {len(args)}. "
                    "Aksar wajah: comma galat jagah, ya number mein comma "
                    "(jaise 1,000) jo Excel alag argument samajhta hai.",
                    "Extra comma/argument hatao; bade number bina comma likho (1000).")

        if name == "IF" and len(args) == 2:
            add("IF_MISSING_ELSE", "warning", "IF mein 'else' (false wala) hissa nahi hai",
                "Condition false hui to cell mein FALSE dikhega, khaali nahi. "
                "Report mein FALSE ajeeb lagta hai aur aage ke formula bhi bigad sakte hain.",
                "Teesra argument jodo — khaali chhodna hai to \"\" likho.")
            # Insert ," " before this call's closing bracket (first such IF).
            calls = find_calls(fixed)
            for n2, _s2, inner2, end2 in calls:
                if n2 == "IF" and len(split_args(inner2)) == 2:
                    fixed = fixed[:end2] + ',""' + fixed[end2:]
                    break

        if name in ("VLOOKUP", "HLOOKUP") and len(args) >= 3:
            width = range_width(args[1])
            col_raw = args[2].strip()
            if re.fullmatch(r"-?\d+", col_raw):
                col = int(col_raw)
                if col < 1:
                    add("VLOOKUP_COL_INVALID", "error", "VLOOKUP ka column number galat hai",
                        "Column number 1 se shuru hota hai (range ka pehla column = 1). "
                        f"{col} doge to #VALUE!/#REF! aayega.",
                        "1 ya usse bada column number do.")
                elif width is not None and col > width:
                    add("VLOOKUP_COL_TOO_BIG", "error",
                        f"VLOOKUP column {col} range se bahar hai",
                        f"Aapka range sirf {width} column chauda hai, lekin aap "
                        f"{col}va column maang rahe ho — isiliye #REF! aata hai. "
                        "Yaad rakho: column number range ke andar gina jata hai, "
                        "sheet ke column letter se nahi.",
                        f"Column number {width} ya kam rakho, ya range bada karo.")
                    fixed = fixed.replace(f",{col_raw}", f",{width}", 1) \
                        if f",{col_raw}" in fixed else fixed
            if len(args) == 3:
                add("VLOOKUP_APPROXIMATE", "warning",
                    "VLOOKUP mein exact-match (FALSE) nahi hai",
                    "Chautha argument na do to VLOOKUP 'lagbhag match' dhoondhta "
                    "hai aur chup-chaap galat row ki value de sakta hai — "
                    "salary/price wali sheet mein ye sabse khatarnak galti hai.",
                    "Aakhir mein ,FALSE jodo taaki exact match hi mile.")
                calls = find_calls(fixed)
                for n2, _s2, inner2, end2 in calls:
                    if n2 in ("VLOOKUP", "HLOOKUP") and len(split_args(inner2)) == 3:
                        fixed = fixed[:end2] + ",FALSE" + fixed[end2:]
                        break
            if "IFERROR" not in fixed.upper() and "IFNA" not in fixed.upper():
                add("VLOOKUP_NA_RISK", "tip", "#N/A ka risk: value na mili to?",
                    "Lookup value table mein na mili to #N/A aayega. "
                    "Ye galti nahi hai, lekin report mein saaf dikhna chahiye.",
                    "Chaaho to poore formula ko IFERROR(...,\"Not found\") mein lapet do.")

        if name == "SUM" and len(args) == 1 and re.fullmatch(
                r"\$?[A-Za-z]{1,3}\$?\d+", args[0].strip()):
            add("SUM_SINGLE_CELL", "tip", "SUM ek hi cell par laga hai",
                "Ek cell ke liye SUM ki zaroorat nahi, lekin galti bhi nahi hai. "
                "Shayad range likhna bhool gaye ho, jaise A1:A10.",
                "Range check kar lo.")

    # 10) Range problems: reversed range, dangling colon, invalid row 0
    masked = _mask_strings(fixed)
    for m in re.finditer(r"([A-Za-z]{1,3})(\d+)\s*:\s*([A-Za-z]{1,3})(\d+)", masked):
        if int(m.group(2)) > int(m.group(4)) and m.group(1).upper() == m.group(3).upper():
            add("RANGE_REVERSED", "warning", "Range ulta likha hai",
                f"{m.group(0)} mein shuru wali row aakhir wali se badi hai. "
                "Excel aksar khud theek kar deta hai, lekin padhne wale ko confuse karta hai.",
                "Chhoti row pehle likho, jaise A2:A10.")
            break
    if re.search(r"[A-Za-z]{1,3}\d+\s*:\s*(?=[,)\s]|$)", masked):
        add("RANGE_INCOMPLETE", "error", "Range adhoora hai (colon ke baad kuch nahi)",
            "'A1:' ke baad range ka dusra hissa missing hai, Excel formula nahi lega.",
            "Poora range likho, jaise A1:A10.")
    if re.search(r"\b[A-Za-z]{1,3}0\b", masked):
        add("INVALID_CELL", "error", "Cell address galat hai (row 0 nahi hoti)",
            "Excel ki rows 1 se shuru hoti hain. A0 jaisa address #REF! dega.",
            "Sahi row number likho.")

    # 11) Circular reference (only if caller tells us which cell this is in)
    if cell:
        ref = cell.strip().upper().replace("$", "")
        refs = {r.replace("$", "").upper()
                for r in re.findall(r"\$?[A-Za-z]{1,3}\$?\d+", masked)}
        # Exclude function-name-like matches is unnecessary: refs need digits.
        if ref in refs:
            add("CIRCULAR", "error", "Circular reference: formula khud ko hi use kar raha hai",
                f"Ye formula cell {ref} mein hai aur {ref} ko hi calculate "
                "karne mein use kar raha hai. Excel gol-gol ghoomta rahega "
                "aur 0 ya warning dega.",
                "Apne cell ki jagah dusra cell/range use karo.")

    ok = not any(i.severity == "error" for i in issues)
    if fixed.strip() == formula:
        fixed_out = None if ok and not issues else (fixed if fixed.strip() != formula else None)
        # If only warnings/tips and no safe fix, fixed stays None.
        fixed_out = None
    else:
        fixed_out = fixed
    return Diagnosis(formula, ok, issues, fixed_out)


def format_diagnosis(d: Diagnosis) -> str:
    lines = [f"Formula: {d.formula}"]
    if not d.issues:
        lines.append("✅ Koi galti nahi mili. Formula theek lag raha hai.")
        lines.append("(Note: cell ke andar ki values check nahi ho sakti — "
                     "ye sirf structure ki jaanch hai.)")
        return "\n".join(lines)
    icon = {"error": "❌", "warning": "⚠️", "tip": "💡"}
    for i in d.issues:
        lines.append(f"{icon.get(i.severity, '•')} [{i.code}] {i.title}")
        lines.append(f"   Kyun: {i.explanation}")
        lines.append(f"   Fix:  {i.suggestion}")
    if d.fixed_formula:
        lines.append(f"🔧 Sudhara hua formula (suggestion): {d.fixed_formula}")
        lines.append("   Paste karne se pehle ek baar apni sheet se mila lo — "
                     "auto-fix andha bharosa karne ke liye nahi hai.")
    return "\n".join(lines)
