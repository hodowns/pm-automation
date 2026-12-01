"""Python mirror of the workbook's WORKDAY logic - used to verify dates and feed the builder."""
import datetime as dt
import numpy as np
from plan_data import TASKS

D = dt.date

# Cisco shutdown 12/21/2026 - 1/3/2027 (weekdays) + company/US holidays observed in the plan
SHUTDOWN = [D(2026, 12, 21) + dt.timedelta(days=i) for i in range(0, 12)]
SHUTDOWN = [d for d in SHUTDOWN if d.weekday() < 5]            # Dec 21-25, Dec 28-Jan 1
HOLIDAYS = [
    (D(2027, 1, 18), "Martin Luther King Jr. Day"),
    (D(2027, 2, 15), "Presidents' Day"),
    (D(2027, 5, 31), "Memorial Day"),
    (D(2027, 6, 18), "Juneteenth (observed - 6/19 falls on Saturday)"),
    (D(2027, 7, 5), "Independence Day (observed - 7/4 falls on Sunday)"),
    (D(2027, 9, 6), "Labor Day"),
]
ALL_OFF = sorted(SHUTDOWN + [h for h, _ in HOLIDAYS])
NP_HOL = np.array(ALL_OFF, dtype="datetime64[D]")


def workday(d, n):
    return np.busday_offset(np.datetime64(d), n, roll="forward", holidays=NP_HOL).astype(object)


def networkdays(a, b):
    return int(np.busday_count(np.datetime64(a), np.datetime64(b) + 1, holidays=NP_HOL))


def parse_preds(s):
    """-> list of (key, type, lag) or ('HARD', date)"""
    s = s.strip()
    if s.startswith("HARD:"):
        return [("HARD", D.fromisoformat(s[5:]))]
    out = []
    for tok in s.split(","):
        tok = tok.strip()
        if not tok:
            continue
        if ":" in tok:
            key, rest = tok.split(":", 1)
            typ = rest[:2]
            lag = int(rest[2:]) if len(rest) > 2 else 0
        else:
            key, typ, lag = tok, "FS", 0
        out.append((key, typ, lag))
    return out


def build_model():
    """Return ordered rows with kind/key/name/etc and computed dates."""
    rows = []
    for e in TASKS:
        k = e[0]
        if k in ("P", "G"):
            rows.append(dict(kind=k, key=e[1], name=e[2]))
        elif k == "T":
            rows.append(dict(kind="T", key=e[1], name=e[2], owner=e[3], dur=e[4],
                             preds=parse_preds(e[5]), note=e[6], src=e[7]))
        elif k == "M":
            rows.append(dict(kind="M", key=e[1], name=e[2], owner=e[3], dur=0,
                             preds=parse_preds(e[4]), note=e[5], src=e[6]))
        elif k == "S":
            rows.append(dict(kind="S", key=e[1], name=e[2], owner=e[3], preds=parse_preds(e[4]),
                             end=e[5], note=e[6], src=e[7]))
    byk = {r["key"]: r for r in rows}
    memo = {}

    def calc(key):
        if key in memo:
            return memo[key]
        r = byk[key]
        if r["kind"] in ("P", "G"):
            raise RuntimeError("summary referenced as predecessor: " + key)
        terms = []
        for p in r["preds"]:
            if p[0] == "HARD":
                terms.append(p[1])
                continue
            pk, typ, lag = p
            ps, pf = calc(pk)
            if typ == "SS":
                terms.append(workday(ps, lag))
            else:
                off = 0 if r["kind"] == "M" else 1
                terms.append(workday(pf, off + lag))
        start = max(terms)
        if r["kind"] == "S":
            fin = calc(r["end"])[1]
        elif r["dur"] == 0:
            fin = start
        else:
            fin = workday(start, r["dur"] - 1)
        memo[key] = (start, fin)
        return memo[key]

    for r in rows:
        if r["kind"] in ("T", "M", "S"):
            r["start"], r["finish"] = calc(r["key"])
    # summaries: phases cover all following rows until next phase; groups until next group/phase
    for i, r in enumerate(rows):
        if r["kind"] in ("P", "G"):
            j = i + 1
            while j < len(rows) and not (rows[j]["kind"] == "P" or (r["kind"] == "G" and rows[j]["kind"] == "G")):
                j += 1
            kids = [x for x in rows[i + 1:j] if "start" in x]
            r["first"], r["last"] = i + 1, j - 1
            r["start"] = min(x["start"] for x in kids)
            r["finish"] = max(x["finish"] for x in kids)
    return rows


if __name__ == "__main__":
    rows = build_model()
    for r in rows:
        if r["kind"] == "P":
            print(f'{r["name"][:52]:52} {r["start"]} -> {r["finish"]}  ({networkdays(r["start"], r["finish"])} wd)')
    ms = [r for r in rows if r["kind"] == "M"]
    print()
    for r in ms:
        print(f'  {r["start"]}  {r["name"]}')
