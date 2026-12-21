"""Creates fictional applicant data for the rider onboarding tracker.

All people are invented. The mix of stages, cities and permit types is made up
to look like a busy recruiting funnel in December 2026.
Output: data/applicants.csv
"""
import csv
import random
from datetime import date, timedelta
from pathlib import Path

random.seed(21)
TODAY = date(2026, 12, 21)
OUT = Path(__file__).parent / "data" / "applicants.csv"

FIRST = ["Ravi", "Aisha", "Mehmet", "Lena", "Arjun", "Fatima", "Lucas", "Priya", "Omar", "Sofia",
         "Kwame", "Anil", "Marta", "Yusuf", "Deepa", "Jonas", "Bilal", "Ana", "Tariq", "Nina",
         "Rahul", "Leyla", "Pedro", "Sana", "Emeka", "Kiran", "Hana", "Ali", "Joao", "Meera",
         "Sami", "Elif", "Vikram", "Chloe", "Imran", "Divya", "Mateo", "Zara", "Karthik", "Ines"]
LAST = ["K.", "M.", "S.", "B.", "R.", "A.", "T.", "N.", "P.", "D.", "H.", "J.", "O.", "V.", "L."]
CITIES = [("Berlin", 0.40), ("Hamburg", 0.20), ("Munich", 0.15), ("Cologne", 0.13), ("Leipzig (new city)", 0.12)]
SOURCES = [("Job board", 0.35), ("Instagram ad", 0.20), ("Referral", 0.18), ("Indeed", 0.15), ("Walk-in at hub", 0.12)]
LANGS = [("English", 0.22), ("German", 0.15), ("Hindi", 0.12), ("Urdu", 0.08), ("Arabic", 0.10), ("Turkish", 0.09),
         ("Bengali", 0.06), ("Portuguese", 0.06), ("Tamil", 0.05), ("Malayalam", 0.04), ("Spanish", 0.03)]
PERMITS = [("EU citizen", 0.30), ("Residence permit", 0.32), ("Student permit", 0.33), ("Not provided", 0.05)]
# Last stage reached, with weights (Rejected / Withdrawn handled separately).
STAGES = ["Applied", "Screened", "Documents complete", "Contract signed",
          "Partner account active", "First shift booked", "Active"]
STAGE_W = [0.16, 0.22, 0.10, 0.10, 0.07, 0.08, 0.27]


def pick(options):
    names, weights = zip(*options)
    return random.choices(names, weights)[0]


def yes(p):
    return "Yes" if random.random() < p else "No"


rows = []
for i in range(1, 121):
    applied = TODAY - timedelta(days=random.randint(1, 45))
    exit_status = None
    r = random.random()
    if r < 0.10:
        exit_status = "Rejected"
    elif r < 0.20:
        exit_status = "Withdrawn"
    stage = random.choices(STAGES, STAGE_W)[0]
    if exit_status:
        stage = random.choice(STAGES[:4])
    idx = STAGES.index(stage)
    # Older applications are further along.
    if idx >= 5 and (TODAY - applied).days < 8:
        applied -= timedelta(days=10)
    age = (TODAY - applied).days
    stage_since = applied + timedelta(days=min(age, int(age * idx / 7) + random.randint(0, 2)))
    if stage_since > TODAY:
        stage_since = TODAY
    last_contact = stage_since + timedelta(days=random.randint(0, max(0, (TODAY - stage_since).days)))
    if random.random() < 0.55:
        last_contact = max(stage_since, TODAY - timedelta(days=random.randint(0, 3)))

    permit = pick(PERMITS)
    valid_until = ""
    if permit in ("Residence permit", "Student permit"):
        v = TODAY + timedelta(days=random.randint(-20, 700))
        if random.random() < 0.05:
            v = None  # end date not recorded
        valid_until = v.isoformat() if v else ""
    hours = 20 if permit == "Student permit" else random.choice([20, 25, 30, 40])
    if permit == "Student permit" and random.random() < 0.08:
        hours = 25  # mistake the checks should catch

    # Documents: complete more often the further along the applicant is.
    p_doc = 0.35 if idx == 0 else (0.6 if idx == 1 else 0.992)
    first_shift = ""
    bike = gear = "No"
    if idx >= 5:
        bike, gear = yes(0.85), yes(0.8)
        if idx == 5:
            first_shift = (TODAY + timedelta(days=random.randint(0, 6))).isoformat()
        else:
            first_shift = (stage_since).isoformat()
            bike = gear = "Yes"

    rows.append({
        "ID": f"R{i:04d}",
        "Name": f"{random.choice(FIRST)} {random.choice(LAST)}",
        "Email": f"applicant{i:03d}@example.com",
        "Phone": f"+49 15{random.randint(10, 99)} {random.randint(1000000, 9999999)}",
        "City": pick(CITIES),
        "Source": pick(SOURCES),
        "Language": pick(LANGS),
        "Applied on": applied.isoformat(),
        "Stage": exit_status or stage,
        "Stage since": stage_since.isoformat(),
        "Last stage": stage if exit_status else "",
        "Last contact": last_contact.isoformat(),
        "Permit type": permit,
        "Permit valid until": valid_until,
        "Contract hours/week": hours if idx >= 3 else "",
        "ID checked": yes(p_doc + 0.1 if p_doc < 0.9 else 0.99),
        "Tax ID": yes(p_doc),
        "Social security no.": yes(p_doc),
        "Health insurance": yes(p_doc + 0.05),
        "Bank details": yes(p_doc + 0.05),
        "Bike ready": bike,
        "Gear ready": gear,
        "First shift": first_shift,
    })

OUT.parent.mkdir(exist_ok=True)
with OUT.open("w", newline="") as f:
    w = csv.DictWriter(f, fieldnames=list(rows[0]))
    w.writeheader()
    w.writerows(rows)
print(f"{len(rows)} applicants -> {OUT}")
