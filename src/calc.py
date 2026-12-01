"""Independent Python reference implementation used to verify workbook formulas.

Deliberately written from the statute/practice, NOT from the worksheet formulas,
so that agreement is evidence rather than a tautology.
"""
from datetime import date
import spec


def param(code, as_of):
    """Resolve an effective-dated parameter independently of Excel."""
    best = None
    for p in spec.P:
        if p[0] != code:
            continue
        if p[7] <= as_of <= p[8]:
            if best is None or p[9] > best[9]:
                best = p
    return best[3] if best else None


def nosi(wage, as_of=date(2026, 11, 29)):
    lo = param("NOSI_MIN_WAGE", as_of)
    hi = param("NOSI_MAX_WAGE", as_of)
    base = min(max(wage, lo), hi)
    return {
        "base": base,
        "employee": round(base * param("NOSI_EE_RATE", as_of), 2),
        "employer": round(base * param("NOSI_ER_RATE", as_of), 2),
    }


def tax_annual(net_annual):
    """Law 91/2005 Art. 8 as replaced by Law 7/2024, including tier withdrawal."""
    tiers = [(t[0], t[1], t[2]) for t in spec.TAX_TIERS]
    tier = None
    for t, lo, hi in tiers:
        if lo <= net_annual <= hi:
            tier = t
            break
    total = 0.0
    for (tr, lo, hi, rate) in spec.TAX_BRACKETS:
        if tr != tier:
            continue
        if net_annual <= lo:
            continue
        slice_top = min(net_annual, hi)
        total += (slice_top - lo) * rate
    return round(total, 2), tier


def net_taxable(annual_gross_taxable, employee_nosi, exemption=20000, unit=10):
    base = max(0.0, annual_gross_taxable - employee_nosi - exemption)
    return int(base // unit) * unit


def ot_cost(hourly, day_h, night_h, day_prem, night_prem):
    return round(hourly * ((1 + day_prem) * day_h + (1 + night_prem) * night_h), 2)


def absence_deduction(daily, days):
    return round(daily * days, 2)


def leave_entitlement(years, age, pwd, hazard, months, p):
    if pwd:
        return p["LEAVE_DISABILITY"]
    if years >= 10 or age > 50:
        base = p["LEAVE_YEAR10"]
    elif years >= 1:
        base = p["LEAVE_YEAR2"]
    elif months >= p["LEAVE_MIN_SERVICE_MONTHS"]:
        base = int(p["LEAVE_YEAR1"] * months / 12)
    else:
        base = 0
    if hazard:
        base += p["LEAVE_HAZARD_EXTRA"]
    return base


def eosb(basic, years, months_per_year, min_years, eligible):
    if not eligible or years < min_years:
        return 0.0
    return round(basic * months_per_year * years, 2)


def training_fund(min_insurable, rate, lo, hi):
    return round(min(hi, max(lo, rate * min_insurable)), 2)


def disability_required(headcount, threshold, quota):
    import math
    if headcount < threshold:
        return 0
    return math.ceil(headcount * quota - 1e-9)
