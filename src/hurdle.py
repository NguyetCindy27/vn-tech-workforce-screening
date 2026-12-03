"""Part 2: hurdle (threshold) model per 100 participants.

Not a forecast. It asks how much incremental value each absorbed hire must create for the pilot
to pay for itself, and compares that with a value estimate built from inputs that still have to
be validated. Money: million VND. Every input is tagged:
  Data        - measured in Part 1 (job postings)
  Benchmark   - published figure
  Assumption  - judgement, to be validated with the first cohort
  Design      - a choice the programme owner controls
"""
import copy

# name: (unit, backend (low, base, high), testing (low, base, high), kind, basis)
INPUTS = {
    "participants": ("people", (100, 100, 100), (100, 100, 100), "Design", "Basis of the model (per 100 participants), not a recommended cohort size"),
    "months": ("months", (3, 3, 5), (2, 3, 4), "Design", "Corporate fresher programmes for graduates run 1-3 months, and on-the-job practice (tap nghe) is capped at 3 months (Labour Code 2019, Art. 61); full-time bootcamps from zero run 5-6 months"),
    "allowance": ("M VND / month", (3, 5, 8.4), (3, 5, 8.4), "Design", "Monthly allowance per participant; one large outsourcer advertised up to 8.4M (2021). Trainees who take part in real work are paid as agreed (Labour Code 2019, Art. 61), so zero is not modelled"),
    "partner_share": ("share of allowance", (0.0, 0.0, 0.5), (0.0, 0.0, 0.5), "Design", "Share of the allowance paid by a partner. Lowers the group's cost (company view), not the programme's cost (programme view)"),
    "mentor_ratio": ("participants / mentor", (8, 12, 15), (10, 15, 20), "Assumption", "Mentors work with groups; 1 mentor per 8-15 learners"),
    "mentor_time": ("share of mentor time", (0.2, 0.3, 0.5), (0.15, 0.25, 0.4), "Assumption", "Share of the mentor's working time spent on the cohort (opportunity cost included)"),
    "mentor_gross": ("M VND / month", (25, 35, 45), (20, 30, 40), "Assumption", "Senior engineer gross pay; above the Part 1 mid-level pay signal (17.5-25M)"),
    "tools": ("M VND / participant-month", (0.2, 0.5, 1.0), (0.1, 0.2, 0.5), "Assumption", "Cloud and LLM API credits (backend), test tooling (testing)"),
    "curriculum": ("M VND / programme", (100, 200, 300), (50, 100, 150), "Assumption", "Curriculum and assessment design, incl. AI module for backend"),
    "cohorts": ("cohorts", (1, 3, 5), (1, 3, 5), "Design", "Cohorts that reuse the curriculum; design cost is spread over them"),
    "pm_fte": ("FTE", (0.25, 0.5, 1.0), (0.25, 0.5, 1.0), "Assumption", "Programme coordinator"),
    "pm_gross": ("M VND / month", (20, 25, 30), (20, 25, 30), "Assumption", "Coordinator gross pay"),
    "on_cost": ("share", (0.215, 0.215, 0.215), (0.215, 0.215, 0.215), "Benchmark", "Mandatory employer social, health and unemployment insurance (2026)"),
    "completion": ("share", (0.65, 0.80, 0.90), (0.70, 0.85, 0.95), "Assumption", "Share of participants who finish"),
    "pass_rate": ("share", (0.50, 0.70, 0.85), (0.55, 0.75, 0.90), "Assumption", "Share of finishers who pass the final assessment"),
    "accept_rate": ("share", (0.70, 0.85, 0.95), (0.70, 0.85, 0.95), "Assumption", "Offer acceptance"),
    "junior_shock": ("share", (0.0, 0.0, 0.40), (0.0, 0.0, 0.11), "Data", "Entry-level accessibility shock: relative fall in the entry-level share of postings in one consistent source, 2022-2025 (backend 25.0%->15.1%, count 80->35; testing 28.6%->25.4%, count 20->15). The share is used because the source itself shrank 31%"),
    "absorption": ("share", (0.5, 1.0, 1.0), (0.5, 1.0, 1.0), "Design", "Share of pilot hires that fill junior openings the group would otherwise fill externally; 1.0 = cohort sized to the hiring plan"),
    "entry_salary": ("M VND / month", (12.5, 15.0, 17.5), (10.0, 12.5, 15.0), "Data", "Part 1: median advertised salary at <=1 year experience (backend n=290, testing n=90)"),
    "cph_months": ("months of salary", (0.5, 1.0, 2.6), (0.5, 1.0, 2.6), "Assumption", "External cost per hire only (job ads, recruiter and interview time; excludes lost productivity). Base 1 month is a judgement for direct hiring without an agency; high = agency fee 20% x 13-month salary"),
    "ramp_external": ("months", (3, 4, 6), (2, 3, 4), "Benchmark", "Time to full productivity for a normal external hire; engineering leaders commonly cite 3-6 months; TopDev (2023) reports that 65% of Vietnamese IT graduates need 3-6 months of in-company training"),
    "ramp_pilot": ("months", (1, 2, 3), (1, 1.5, 2.5), "Assumption", "KEY: ramp-up of a pilot graduate who already worked on the group's stack"),
    "ramp_gap": ("share", (0.4, 0.5, 0.6), (0.4, 0.5, 0.6), "Assumption", "Average productivity shortfall during ramp-up (linear ramp = 50%)"),
    "attrition_external": ("share", (0.15, 0.20, 0.25), (0.15, 0.20, 0.25), "Benchmark", "First-year attrition of external junior hires; Vietnam IT annual attrition cited at 18-24%"),
    "attrition_pilot": ("share", (0.10, 0.15, 0.20), (0.10, 0.15, 0.20), "Assumption", "KEY: first-year attrition of pilot graduates"),
    "discount_rate": ("per year", (0.08, 0.10, 0.15), (0.08, 0.10, 0.15), "Assumption", "Annual discount rate. Timing convention from programme start: costs at the programme midpoint, benefits 6 months after the programme ends"),
}
TRACKS = {"Backend & full-stack + AI module": 0, "Software testing + BA pathway": 1}
SCENARIOS = {  # stress scenarios applied on top of base values
    "Base": {},
    "Partner pays half the allowance (company view)": {"partner_share": 0.5},
    "Only half the hires fill planned openings": {"absorption": 0.5},
    "Entry-level accessibility shock (data, 2022-25)": {"junior_shock": None},   # None -> the track's high value
    "Agency hiring is the alternative": {"cph_months": 2.6},
    "Pilot ramp-up no better than external": {"ramp_pilot": None},  # None -> equal to ramp_external
}


def base(track):
    return {k: v[1 + track][1] for k, v in INPUTS.items()}


def scenario(track, name):
    x = base(track)
    for k, v in SCENARIOS[name].items():
        if v is None:
            v = x["ramp_external"] if k == "ramp_pilot" else INPUTS[k][1 + track][2]
        x[k] = v
    return x


def model(x):
    loaded = x["entry_salary"] * (1 + x["on_cost"])
    mentor = x["mentor_time"] / x["mentor_ratio"] * x["mentor_gross"] * (1 + x["on_cost"])  # per participant-month
    cost_fixed = x["curriculum"] / x["cohorts"] + x["pm_fte"] * x["pm_gross"] * (1 + x["on_cost"]) * x["months"]
    cost_var = x["months"] * (x["allowance"] + mentor + x["tools"])
    cost_pv = 1 / (1 + x["discount_rate"]) ** ((x["months"] / 2) / 12)
    cost = (cost_fixed + x["participants"] * cost_var) * cost_pv                         # programme view
    partner_cost = x["participants"] * x["months"] * x["allowance"] * x["partner_share"] * cost_pv
    company_cost = cost - partner_cost                                                  # company view

    conversion = x["completion"] * x["pass_rate"] * x["accept_rate"] * (1 - x["junior_shock"])
    hires = x["participants"] * conversion
    absorbed = hires * x["absorption"]            # only these replace external hires
    retained = absorbed * (1 - x["attrition_pilot"])

    # value per absorbed hire, each part counted once:
    v_recruit = x["cph_months"] * x["entry_salary"]                                    # external search cost avoided
    v_ramp = (x["ramp_external"] - x["ramp_pilot"]) * x["ramp_gap"] * loaded            # paid-but-unproductive time avoided
    replacement = v_recruit + x["ramp_external"] * x["ramp_gap"] * loaded               # cost of replacing an early leaver
    v_risk = (x["attrition_external"] - x["attrition_pilot"]) * replacement
    pv = 1 / (1 + x["discount_rate"]) ** ((x["months"] + 6) / 12)
    value = (v_recruit + v_ramp + v_risk) * pv

    hurdle = company_cost / absorbed                                                    # company view
    need_ramp = (hurdle / pv - v_recruit - v_risk) / (x["ramp_gap"] * loaded)          # months saved needed for BCR = 1
    max_allowance = ((value * absorbed / cost_pv - cost_fixed) / x["participants"] - (cost_var - x["months"] * x["allowance"])) / x["months"]
    min_conversion = company_cost / (x["participants"] * x["absorption"] * value)
    hires_needed = company_cost / value                                                  # absorbed hires needed to break even
    return {
        "cost_total": cost, "company_cost": company_cost, "partner_cost": partner_cost, "cost_pv_factor": cost_pv, "hires_needed": hires_needed,
        "bcr_program": value * absorbed / cost, "cost_fixed": cost_fixed, "cost_per_participant": cost_var, "mentor_per_month": mentor,
        "conversion": conversion, "hires": hires, "absorbed": absorbed, "retained": retained,
        "v_recruit": v_recruit * pv, "v_ramp": v_ramp * pv, "v_risk": v_risk * pv, "pv_factor": pv,
        "value_per_hire": value, "hurdle_per_hire": hurdle, "hurdle_months_salary": hurdle / loaded,
        "cost_per_retained": company_cost / retained, "bcr": value / hurdle,
        "max_allowance": max_allowance, "min_conversion": min_conversion, "needed_ramp_saving": need_ramp,
    }


def cashflow(x, n_cohorts=3, spacing=None):
    """Cash flow of a programme that runs n cohorts back to back (company view, million VND).

    Curriculum design is paid once at month 0. For each cohort the running cost is booked at the
    cohort midpoint and the benefit of its absorbed hires 6 months after the cohort ends, the same
    timing convention as model(). Returns the dated flows, NPV, IRR (annual) and discounted payback.
    """
    spacing = x["months"] if spacing is None else spacing
    m = model(x)
    mentor = m["mentor_per_month"]
    run_fixed = x["pm_fte"] * x["pm_gross"] * (1 + x["on_cost"]) * x["months"]
    run_var = x["months"] * (x["allowance"] + mentor + x["tools"])
    partner = x["participants"] * x["months"] * x["allowance"] * x["partner_share"]
    cohort_cost = run_fixed + x["participants"] * run_var - partner
    loaded = x["entry_salary"] * (1 + x["on_cost"])
    v_recruit = x["cph_months"] * x["entry_salary"]
    v_ramp = (x["ramp_external"] - x["ramp_pilot"]) * x["ramp_gap"] * loaded
    replacement = v_recruit + x["ramp_external"] * x["ramp_gap"] * loaded
    v_risk = (x["attrition_external"] - x["attrition_pilot"]) * replacement
    benefit = (v_recruit + v_ramp + v_risk) * m["absorbed"]
    flows = [(0.0, "curriculum", -x["curriculum"])]
    for k in range(n_cohorts):
        start = k * spacing
        flows.append((start + x["months"] / 2, f"cohort {k + 1} cost", -cohort_cost))
        flows.append((start + x["months"] + 6, f"cohort {k + 1} benefit", benefit))
    flows.sort(key=lambda f: f[0])

    def npv(rate):
        return sum(a / (1 + rate) ** (t / 12) for t, _, a in flows)

    r = x["discount_rate"]
    lo, hi = -0.99, 50.0
    irr = None
    if npv(lo) > 0 > npv(hi):
        for _ in range(200):
            mid = (lo + hi) / 2
            lo, hi = (mid, hi) if npv(mid) > 0 else (lo, mid)
        irr = (lo + hi) / 2
    cum, payback = 0.0, None
    for t, _, a in flows:
        cum += a / (1 + r) ** (t / 12)
        if payback is None and cum >= 0:
            payback = t
    quarters = {}
    for t, _, a in flows:
        q = 0 if t == 0 else int(t // 3) + 1
        quarters[q] = quarters.get(q, 0.0) + a
    return {"flows": flows, "npv": npv(r), "irr": irr, "payback_month": payback,
            "cohort_cost": cohort_cost, "cohort_benefit": benefit,
            "quarters": [(q, quarters[q]) for q in sorted(quarters)],
            "pv_cost": -sum(a / (1 + r) ** (t / 12) for t, _, a in flows if a < 0),
            "pv_benefit": sum(a / (1 + r) ** (t / 12) for t, _, a in flows if a > 0)}


def tornado(track):
    b = base(track)
    rows = []
    for k, v in INPUTS.items():
        lo, _, hi = v[1 + track]
        if lo == hi:
            continue
        r = []
        for val in (lo, hi):
            x = copy.copy(b)
            x[k] = val
            r.append(model(x)["bcr"])
        rows.append((k, lo, hi, r[0], r[1]))
    return sorted(rows, key=lambda t: -abs(t[4] - t[3]))


if __name__ == "__main__":
    for name, t in TRACKS.items():
        print(name, {k: round(v, 2) for k, v in model(base(t)).items()})
        for s in SCENARIOS:
            print("   scenario", s, round(model(scenario(t, s))["bcr"], 2))
        for row in tornado(t)[:6]:
            print("   tornado", row[0], row[1], row[2], round(row[3], 2), round(row[4], 2))
