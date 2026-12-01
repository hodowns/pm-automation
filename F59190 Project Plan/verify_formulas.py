"""Independent check: evaluate the workbook's own G/H/F formulas and compare with the Python schedule model."""
import re, sys, datetime as dt
import openpyxl
import schedule as S

wb = openpyxl.load_workbook(sys.argv[1])
ws = wb["Project Plan"]
cache = {}

def WD(d, n): return S.workday(d, n)
def NWD(a, b): return S.networkdays(a, b)
def DATE(y, m, d): return dt.date(y, m, d)
def IF(c, a, b): return a if c else b
def flat(x):
    for i in x:
        if isinstance(i, list): yield from flat(i)
        else: yield i
def MAX(*a): return max(flat(a))
def MIN(*a): return min(flat(a))

def cell(ref):
    if ref in cache: return cache[ref]
    v = ws[ref].value
    if isinstance(v, str) and v.startswith("="):
        v = ev(v[1:])
    if isinstance(v, dt.datetime): v = v.date()
    cache[ref] = v
    return v

def rng(a, b):
    col = re.match(r"[A-Z]+", a).group(); r1 = int(a[len(col):]); r2 = int(b[len(col):])
    return [cell(f"{col}{r}") for r in range(r1, r2 + 1) if ws[f"{col}{r}"].value is not None]

def ev(f):
    f = f.replace(",Holidays", "")
    f = re.sub(r"\$?([A-Z]{1,2})\$?(\d+):\$?([A-Z]{1,2})\$?(\d+)", lambda m: f'rng("{m.group(1)}{m.group(2)}","{m.group(3)}{m.group(4)}")', f)
    f = re.sub(r'(?<![A-Za-z"])([A-Z]{1,2})(\d+)(?![\d"(])', lambda m: f'cell("{m.group(1)}{m.group(2)}")', f)
    f = f.replace("WORKDAY(", "WD(").replace("NETWORKDAYS(", "NWD(")
    f = re.sub(r"=0\b", "==0", f)
    return eval(f)

model = S.build_model()
bad = 0
for i, r in enumerate(model):
    x = 6 + i
    if r["kind"] in ("T", "M", "S", "P", "G"):
        s, h = cell(f"G{x}"), cell(f"H{x}")
        if (s, h) != (r["start"], r["finish"]):
            bad += 1; print("MISMATCH", x, r["name"][:50], (s, h), (r["start"], r["finish"]))
        if r["kind"] == "T":
            # duration check = networkdays(start, finish) must equal dur
            assert S.networkdays(s, h) == r["dur"], (x, r["name"])
        for ref in (s, h):
            assert ref.weekday() < 5 and ref not in S.ALL_OFF, ("lands on non-working day", x, ref)
print("rows checked:", len(model), "mismatches:", bad)
print("project end:", cell("H" + str(6 + [r["key"] for r in model].index("m_end"))))
