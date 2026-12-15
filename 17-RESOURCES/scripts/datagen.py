"""Shared fictional dataset generator for the BDA academy.
All people, companies, phone numbers and emails are invented.
Phones use the 90000xxxxx pattern; emails use example.com/example.in domains.
Deterministic: same seed -> same data -> answer keys stay valid.
"""
import random
import datetime as dt

SEED = 2026
ASOF = dt.date(2026, 12, 1)  # fixed "today" so formulas and answer keys stay reproducible

FIRST = ["Aarav","Ananya","Rohan","Priya","Vikram","Neha","Karan","Sneha","Arjun","Meera","Rahul","Divya","Sanjay","Pooja","Amit","Kavita","Imran","Farah","Gurpreet","Lakshmi","Suresh","Anjali","Manish","Ritu","Deepak","Nisha","Harish","Swati","Tarun","Isha"]
LAST = ["Sharma","Iyer","Reddy","Khan","Patel","Nair","Gupta","Joshi","Singh","Menon","Das","Kapoor","Mehta","Rao","Bose","Chopra","Verma","Pillai","Shah","Kulkarni"]
PREFIX = ["Sun","Blue","Green","Metro","Prime","Apex","Nova","Royal","Swift","Urban","Lotus","Orbit","Zen","Kiran","Surya","Ganga","Delta","Pearl","Vista","Alpha","Bright","Cedar","Indus","Maple","Nimbus"]
CITIES = [("Mumbai","Maharashtra"),("Pune","Maharashtra"),("Delhi","Delhi"),("Gurugram","Haryana"),("Bengaluru","Karnataka"),("Chennai","Tamil Nadu"),("Hyderabad","Telangana"),("Kolkata","West Bengal"),("Ahmedabad","Gujarat"),("Jaipur","Rajasthan"),("Surat","Gujarat"),("Lucknow","Uttar Pradesh"),("Indore","Madhya Pradesh"),("Kochi","Kerala"),("Chandigarh","Chandigarh")]
INDUSTRIES = {
    "Education":["Academy","Institute","Coaching","Learning"],
    "IT Services":["Technologies","Systems","Solutions","Digital"],
    "Manufacturing":["Industries","Components","Fabricators","Polymers"],
    "Retail":["Mart","Retail","Stores","Traders"],
    "Healthcare":["Clinic","Diagnostics","Care","Hospital"],
    "Real Estate":["Realty","Homes","Estates","Developers"],
    "Logistics":["Logistics","Cargo","Movers","Freight"],
    "Hospitality":["Hotels","Resorts","Kitchens","Hospitality"],
    "Finance":["Capital","Finserv","Advisors","Credit"],
    "FMCG":["Foods","Beverages","Consumer","Naturals"],
}
DESIGNATIONS = ["Founder","Owner","Director","General Manager","Operations Head","HR Manager","Accounts Head","Admissions Head","Sales Head","IT Manager"]
SOURCES = ["Website","Referral","LinkedIn","Cold Call","Event","Directory","Ads"]
STATUSES = ["New","Contacted","Qualified","Demo Done","Proposal Sent","Negotiation","Won","Lost"]
STATUS_W = [20,22,16,12,9,6,9,6]
PRIORITIES = ["High","Medium","Low"]
STAGE_PROB = {"New":0.05,"Contacted":0.10,"Qualified":0.25,"Demo Done":0.40,"Proposal Sent":0.55,"Negotiation":0.75,"Won":1.0,"Lost":0.0}
BDAS = ["Neha Rao","Arjun Mehta","Priya Nair","Rohan Das","Sneha Iyer","Karan Singh"]

def rng(offset=0):
    return random.Random(SEED + offset)

def slug(s):
    return "".join(c for c in s.lower() if c.isalnum())

def make_companies(n, r):
    out, seen = [], set()
    while len(out) < n:
        ind = r.choice(list(INDUSTRIES))
        name = f"{r.choice(PREFIX)} {r.choice(INDUSTRIES[ind])}"
        if name in seen:
            continue
        seen.add(name)
        city, state = r.choice(CITIES)
        out.append((name, ind, city, state))
    return out

def make_phone(r, used):
    while True:
        p = "90000" + "".join(str(r.randint(0, 9)) for _ in range(5))
        if p not in used:
            used.add(p)
            return p

def leads(n=200):
    r = rng(1)
    used = set()
    rows = []
    for i, (company, ind, city, state) in enumerate(make_companies(n, r), start=1):
        fn, ln = r.choice(FIRST), r.choice(LAST)
        status = r.choices(STATUSES, STATUS_W)[0]
        if status == "New":
            last = None
        else:
            last = ASOF - dt.timedelta(days=r.randint(0, 45))
        if status in ("Won", "Lost"):
            nxt = None
        elif last is None:
            nxt = ASOF + dt.timedelta(days=r.randint(0, 3))
        else:
            nxt = last + dt.timedelta(days=r.randint(2, 14))
        base = {"Education":60000,"IT Services":120000,"Manufacturing":150000,"Retail":50000,"Healthcare":90000,"Real Estate":110000,"Logistics":100000,"Hospitality":70000,"Finance":130000,"FMCG":80000}[ind]
        value = int(round(base * r.uniform(0.4, 2.0) / 500.0) * 500)
        prio = "High" if value >= 150000 else ("Medium" if value >= 70000 else "Low")
        rows.append({
            "Lead ID": f"L{i:03d}", "Lead Name": f"{fn} {ln}", "Company": company,
            "Designation": r.choice(DESIGNATIONS), "City": city, "Industry": ind,
            "Phone": make_phone(r, used), "Email": f"{slug(fn)}.{slug(ln)}@{slug(company)}.example.com",
            "Source": r.choice(SOURCES), "Status": status, "Priority": prio,
            "Last Contact": last, "Next Follow-up": nxt, "Expected Value": value,
        })
    return rows

def activity(months=((2026, 9), (2026, 10), (2026, 11))):
    """Daily activity per BDA on weekdays (no holiday modelling)."""
    r = rng(2)
    deal_size = {b: s for b, s in zip(BDAS, [28000, 22000, 31000, 19000, 26000, 24000])}
    skill = {b: s for b, s in zip(BDAS, [1.10, 0.95, 1.05, 0.85, 1.00, 0.90])}
    rows = []
    for (y, m) in months:
        d = dt.date(y, m, 1)
        while d.month == m:
            if d.weekday() < 5:
                for b in BDAS:
                    calls = r.randint(45, 75)
                    conn = int(calls * r.uniform(0.28, 0.40))
                    qual = int(conn * r.uniform(0.18, 0.30) * skill[b])
                    meet = int(qual * r.uniform(0.40, 0.65))
                    conv = int(round(meet * r.uniform(0.12, 0.35) * skill[b]))
                    conv = min(conv, meet)
                    rev = conv * int(round(deal_size[b] * r.uniform(0.8, 1.2) / 500.0) * 500)
                    rows.append({"Date": d, "BDA": b, "Calls Made": calls, "Calls Connected": conn,
                                 "Qualified Leads": qual, "Meetings Booked": meet, "Conversions": conv, "Revenue": rev})
            d += dt.timedelta(days=1)
    return rows

def monthly_targets():
    t = {b: v for b, v in zip(BDAS, [450000, 380000, 500000, 320000, 420000, 400000])}
    return t

def pipeline(n=60):
    r = rng(3)
    stages = ["Qualified","Demo Done","Proposal Sent","Negotiation","Won","Lost"]
    w = [14, 14, 12, 8, 8, 4]
    rows = []
    for i, (company, ind, city, state) in enumerate(make_companies(n, rng(33)), start=1):
        stage = r.choices(stages, w)[0]
        value = int(round(r.uniform(25000, 400000) / 1000.0) * 1000)
        created = ASOF - dt.timedelta(days=r.randint(10, 120))
        rows.append({"Deal ID": f"D{i:03d}", "Company": company, "Industry": ind, "Owner": r.choice(BDAS),
                     "Stage": stage, "Deal Value": value, "Created": created,
                     "Expected Close": ASOF + dt.timedelta(days=r.randint(-10, 60))})
    return rows

def customers(n=40):
    r = rng(4)
    rows = []
    used = set()
    for i, (company, ind, city, state) in enumerate(make_companies(n, rng(44)), start=1):
        start = dt.date(2025, 1, 1) + dt.timedelta(days=r.randint(0, 600))
        plan = r.choice(["Basic","Standard","Premium"])
        mrr = {"Basic":1999,"Standard":4999,"Premium":9999}[plan]
        rows.append({"Customer ID": f"C{i:03d}", "Company": company, "Industry": ind, "City": city,
                     "Plan": plan, "Monthly Fee": mrr, "Start Date": start,
                     "Renewal Date": dt.date(start.year + 1, start.month, min(start.day, 28)) if start.year < 2027 else dt.date(2027, 12, 1),
                     "Owner": r.choice(BDAS), "Phone": make_phone(r, used), "Active": r.choices(["Yes","No"], [9, 1])[0]})
    return rows

def messy(n=40):
    r = rng(5)
    rows = []
    base = leads(60)
    for i in range(n):
        b = base[i]
        name = b["Lead Name"]
        variants = [name.upper(), name.lower(), "  " + name + "  ", name.title(), name]
        rows.append({"Raw Name": r.choice(variants), "Company": b["Company"], "City, State": f"{b['City']}, {dict(CITIES)[b['City']]}",
                     "Phone (raw)": "+91 " + b["Phone"][:5] + " " + b["Phone"][5:] if r.random() < .5 else b["Phone"],
                     "Email": b["Email"].upper() if r.random() < .3 else b["Email"]})
    # add 5 exact duplicate rows
    for _ in range(5):
        rows.append(dict(r.choice(rows)))
    r.shuffle(rows)
    return rows

# ---- Lead generation assignment: 50 fictional leads for a payroll/attendance SaaS ("TeamPayroll") ----
def leadgen_50():
    r = rng(6)
    rows = []
    used = set()
    triggers = ["Hiring HR executive","Opened new branch","Raised funding","Crossed 100 employees","Complaint about payroll delay on public review","No recent news","Announced expansion","Changed owner/CEO","No recent news","Hiring accountant"]
    for i, (company, ind, city, state) in enumerate(make_companies(50, rng(66)), start=1):
        emp = r.choice([8, 12, 18, 25, 35, 48, 60, 85, 120, 150, 190, 240, 350, 500, 900])
        fn, ln = r.choice(FIRST), r.choice(LAST)
        rows.append({"Lead ID": f"G{i:02d}", "Company": company, "Industry": ind, "City": city, "Employees": emp,
                     "Website": f"www.{slug(company)}.example.in", "Contact": f"{fn} {ln}",
                     "Designation": r.choice(DESIGNATIONS), "Trigger Event": r.choice(triggers),
                     "Uses HR Software": r.choice(["Yes","No","Unknown"]), "Source": r.choice(["LinkedIn","Directory","Referral","Event","Website"]),
                     "Phone": make_phone(r, used)})
    return rows

TIER12 = {"Mumbai","Pune","Delhi","Gurugram","Bengaluru","Chennai","Hyderabad","Kolkata","Ahmedabad"}
GOOD_IND = {"Manufacturing","Retail","Logistics","Healthcare","IT Services","Hospitality"}
GOOD_DM = {"Founder","Owner","Director","HR Manager","Operations Head","Accounts Head","General Manager"}

def icp_score(row):
    """Scoring rule given to learners (max 10): size 0-4, industry 0-2, city 0-1, decision-maker 0-1, trigger 0-2."""
    e = row["Employees"]
    size = 4 if 20 <= e <= 200 else (2 if (200 < e <= 500 or 10 <= e < 20) else 0)
    ind = 2 if row["Industry"] in GOOD_IND else 0
    city = 1 if row["City"] in TIER12 else 0
    dm = 1 if row["Designation"] in GOOD_DM else 0
    trig = 2 if row["Trigger Event"] in ("Hiring HR executive","Opened new branch","Raised funding","Crossed 100 employees","Complaint about payroll delay on public review","Announced expansion","Hiring accountant") else 0
    return size + ind + city + dm + trig
