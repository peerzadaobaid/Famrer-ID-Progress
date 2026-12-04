"""
Bandipora Farmer Enrollment Portal
==================================
Flask app for Render deployment. Reads daily AGRISTACK snapshots from
`data/YYYY-MM-DD.csv` (committed via GitHub). The baseline through
30 Sept 2026 is frozen in-code; each uploaded snapshot represents the
full state of registered farmers as of that date, so day-over-day
additions = (snapshot_D counts) minus (snapshot_(D-1) counts) per village.

See README.md for deployment steps.
"""
import csv
import glob
import json
import os
import re
import secrets as _secrets
from datetime import datetime, timedelta
from functools import wraps
from flask import Flask, Response, abort, render_template, request, jsonify, session, redirect, url_for, flash

# v38 — Bandipora bucket-claimed data from the Buckets Un-Claimed Report xlsx.
# {norm_key: {t: target, c: claimed, p: percentage achieved, u: unclaimed/pending}}
try:
    from bucket_claimed import BUCKET_CLAIMED
except Exception:
    BUCKET_CLAIMED = {}

# =========================================================================
# BAKED-IN DATA — targets, camp directors, first-bucket, tehsils
# These are frozen in code; edit here (and commit) to change them.
#
# v37 — Historical baselines are NO LONGER hardcoded. They live on disk at
# data/baselines/YYYY-MM.csv (one file per completed month) and are managed
# from the "Monthly Baselines" admin page. Each file is month-only (that
# month's new enrollments, as AGRISTACK exports it). The total baseline
# count = sum of all uploaded monthly baseline CSVs. The "effective baseline
# date" = last day of the latest uploaded month (daily snapshots must be
# dated after this).
# =========================================================================

# Safe fallback when NO monthly baselines exist yet (first run or everything
# deleted). Anything dated after this is treated as a daily snapshot.
_BASELINE_FALLBACK_DATE  = "2026-07-31"
_BASELINE_FALLBACK_LABEL = "no baseline uploaded yet"

DEFAULT_TARGETS = [
    ("Ajas", "Ajas", 2912),
    ("Ajas", "S.K. Payeen", 718),
    ("Aloosa", "Ashtangoo", 1472),
    ("Aloosa", "Mangnipora", 1918),
    ("Bandipora", "Ahemshreif", 444),
    ("Bandipora", "Aragam", 1358),
    ("Bandipora", "Athwatoo", 645),
    ("Bandipora", "Ayatmulla", 821),
    ("Bandipora", "Bhutto", 362),
    ("Bandipora", "Brar", 640),
    ("Bandipora", "Chak Arsala Khan", 482),
    ("Bandipora", "Chak Reshipora", 195),
    ("Bandipora", "Chandaji", 186),
    ("Bandipora", "Chuntimulla", 1051),
    ("Bandipora", "Dachigam", 295),
    ("Bandipora", "Gamroo", 660),
    ("Bandipora", "Garoora", 1388),
    ("Bandipora", "Gund Dachina", 699),
    ("Bandipora", "Gundi Qasier", 465),
    ("Bandipora", "Gundipora Rampora", 1082),
    ("Bandipora", "Kharpora", 531),
    ("Bandipora", "Khayar", 899),
    ("Bandipora", "Kudara", 986),
    ("Bandipora", "Labkachal", 136),
    ("Bandipora", "Lawaypora", 1118),
    ("Bandipora", "Lowdara", 540),
    ("Bandipora", "Nadihal", 1230),
    ("Bandipora", "Nass", 514),
    ("Bandipora", "Onagam", 1857),
    ("Bandipora", "Panjigam", 992),
    ("Bandipora", "Papachan", 515),
    ("Bandipora", "Shamthan", 196),
    ("Bandipora", "Soner Wani", 1058),
    ("Bandipora", "Takiya Ahmad Shah", 355),
    ("Bandipora", "Watapora", 1209),
    ("Bandipora", "Weven", 377),
    ("Gurez", "Badwan", 1213),
    ("Gurez", "Dawar", 670),
    ("Gurez", "Gulshanpora", 847),
    ("Gurez", "Kanzalwan Nail", 571),
    ("Gurez", "Khandiyal", 632),
    ("Gurez", "Koragbal", 111),
    ("Gurez", "Markoot", 586),
    ("Gurez", "Mastan Khopri", 421),
    ("Gurez", "Shah Pora - Achoora (Churwan)", 1114),
    ("Hajin", "Gulabwari", 28),
    ("Hajin", "Gulshanpora", 821),
    ("Hajin", "Gund i Prang", 785),
    ("Hajin", "Gund-i-Balkh", 322),
    ("Hajin", "Gund-i-Ramzan", 11),
    ("Hajin", "Gundi Boon", 754),
    ("Hajin", "Gundi Jahangir", 1017),
    ("Hajin", "Gundi Saderkote", 2139),
    ("Hajin", "Kani Pora", 427),
    ("Hajin", "Kosumbagh", 0),
    ("Hajin", "Madwan", 777),
    ("Hajin", "Poshwari", 1176),
    ("Hajin", "Rakh i Hajin", 1107),
    ("Hajin", "Sari Hari Karan Gund", 529),
    ("Hajin", "Tangpora", 220),
    ("Hajin", "Vijipara", 1269),
    ("Hajin", "Zoonipora", 465),
    ("Sumbal", "Asham", 1296),
    ("Sumbal", "Chewa", 1116),
    ("Sumbal", "Gaad Khud", 674),
    ("Sumbal", "Ganastan", 1560),
    ("Sumbal", "Gund i Khalil", 1308),
    ("Sumbal", "Gund i Nowgam", 587),
    ("Sumbal", "Hilalabad", 1164),
    ("Sumbal", "Malik Pora", 347),
    ("Sumbal", "Najin", 404),
    ("Sumbal", "Nowgam", 941),
    ("Sumbal", "Odina", 1006),
    ("Sumbal", "Rakh Shilvat", 2692),
    ("Sumbal", "Rakh Sultan Pora", 1973),
    ("Sumbal", "Sarai Dangarpora", 2149),
    ("Sumbal", "Shadi Pora", 781),
    ("Sumbal", "Shilvat", 767),
    ("Sumbal", "Sumbal Inderkote", 849),
    ("Sumbal", "Trigam", 1399),
    ("Sumbal", "Wahid pora", 884),
    ("Sumbal", "Zal Pora", 602),
    ("Tulail", "Abdullian", 213),
    ("Tulail", "Baduaab", 502),
    ("Tulail", "Barnaie", 234),
    ("Tulail", "Budugam", 648),
    ("Tulail", "Buglinder", 397),
    ("Tulail", "Dengithal", 187),
    ("Tulail", "Gujran", 450),
    ("Tulail", "Gund Gul Sheikh", 157),
    ("Tulail", "Hussangam", 265),
    ("Tulail", "Jurnial", 446),
    ("Tulail", "Kilshay Payeen", 205),
    ("Tulail", "Malangam", 208),
    ("Tulail", "Manz Gund", 181),
    ("Tulail", "Neeru", 443),
    ("Tulail", "Puranatulail", 208),
    ("Tulail", "Saradaab", 459),
    ("Tulail", "Wazirthal", 116),
    ("Tulail", "Zedgey", 132),
    # v24 — 24 additional villages to complete district coverage (124 total).
    # Target set to 0 as placeholder; set real values via the Set Targets admin page.
    ("Ajas",       "Noorabad Ajas",         0),
    ("Aloosa",     "Aloosa",                0),
    ("Aloosa",     "Kehnoosa",              0),
    ("Aloosa",     "Malangam",              0),
    ("Aloosa",     "Quil Muqam",            0),
    ("Bandipora",  "Ajar",                  0),
    ("Bandipora",  "Arindardpora",          0),
    ("Bandipora",  "Bandipora",             0),
    ("Bandipora",  "Bonakoot",              0),
    ("Bandipora",  "Chittibanday",          0),
    ("Bandipora",  "Kaloosa Nathpora",      0),
    ("Bandipora",  "Konan Babagund",        0),
    ("Bandipora",  "Madder",                0),
    ("Bandipora",  "Mantrigam",             0),
    ("Bandipora",  "Qazipora Putushai",     0),
    ("Bandipora",  "Sumlarshokbaba",        0),
    ("Hajin",      "Baharabad",             0),
    ("Hajin",      "Chandergeern",          0),
    ("Hajin",      "Hajin",                 0),
    ("Hajin",      "Naidkhai",              0),
    ("Hajin",      "Rakh-I-Malgam",         0),
    ("Hajin",      "Sadunara",              0),
    ("Hajin",      "Shah Gund",             0),
    ("Sumbal",     "Rkhi Asham",            0),
]

TEHSIL_REFERENCE = {
    "BANDIPORA": {"totalVillages": 43, "totalSurveyNos": 72131},
    "SUMBAL":    {"totalVillages": 21, "totalSurveyNos": 33624},
    "HAJIN":     {"totalVillages": 24, "totalSurveyNos": 39356},
    "ALOOSA":    {"totalVillages": 6,  "totalSurveyNos": 22421},
    "GUREZ":     {"totalVillages": 9,  "totalSurveyNos": 10808},
    "TULAIL":    {"totalVillages": 18, "totalSurveyNos": 8036},
    "AJAS":      {"totalVillages": 3,  "totalSurveyNos": 6853},
}

TEHSIL_ALIAS = {"SONAWARI": "SUMBAL"}

# Alternative spellings that map to the same village. Keys are normalized
# alternative spellings (uppercase, no punctuation); values are the canonical
# normalized village name used in CAMP_DIRECTORS_59.  Resolves cases like
# AGRISTACK CSV saying "Wahid pora" when the camp-director list says "WAHIDPORA".
VILLAGE_ALIAS = {
    # Sumbal (CSV ← CD canonical)
    "WAHID PORA":           "WAHIDPORA",
    "GUND I KHALIL":        "GUNDIKHALIL",
    "GNDI KHALIL":          "GUNDIKHALIL",
    "RAKH SHILVAT":         "RAKHI SHILVAT",
    "RAKH SULTAN PORA":     "RAKHI SULTANPORA",
    "SARAI DANGARPORA":     "SARIE DANGERPORA",
    "SUMBAL INDERKOT":      "SUMBAL INDERKOTE",
    # Hajin
    "RAKH I HAJIN":         "RAKHI HAJIN",
    "GUNDI JAHANGIR":       "GUND JAHENGEER",
    "GUNDI SADERKOTE":      "GUND SADERKOOT",
    "VIJIPARA":             "VIJPARA",
    "SARI HARI KARAN GUND": "SRI HARI KARANGUND",
    "KANI PORA":            "KANIPORA",
    # Bandipora
    "GUNDIPORA RAMPORA":    "GUNDPORA RAMPORA",
    "NASS":                 "NASSU",
    "SONER WANI":           "SONERWANI",
    # Gurez
    "BADWAN":               "BADWAN WANPORA",
    "SHAH PORA ACHOORA CHURWAN": "SHAHPORA ACHOORA CHURWAN",
    # Tulail
    "SARADAAB":             "SARDAAB",
    "BUDUGAM":              "BADUGAM",
    "JURNIAL":              "JURNIYAL",
    "DENGITHAL":            "DANGITHAL",
    "ZEDGEY":               "ZEDGAY",
    "BARNAIE":              "BARNAYEE",
    # v24 — spelling mismatches between the district landholder list and the portal.
    # Keys = normalized incoming spelling; values = portal's canonical spelling.
    "CHECK RESHIPORA":           "CHAK RESHIPORA",
    "CHECKI ARSALAKHAN":         "CHAK ARSALA KHAN",
    "GAMAROO":                   "GAMROO",
    "GUND QASIER":               "GUNDI QASIER",
    "GUNDI RAMZAN":              "GUND I RAMZAN",
    "GUNDI SADERKOTE SADUNARA":  "GUND SADERKOOT",
    "MALIKPORA":                 "MALIK PORA",
    "RAKH I SULTANPORA":         "RAKHI SULTANPORA",
    "SARAI DANGERPORA":          "SARIE DANGERPORA",
    "SHADIPORA":                 "SHADI PORA",
    "ZALPORA":                   "ZAL PORA",
    "MANZGUND":                  "MANZ GUND",
    "PURANA TULAIL":             "PURANATULAIL",
    # v35 — new CSV spellings that appeared in the end-of-Oct AGRISTACK export
    # and were causing duplicate rows on the dashboard. Baking them here means
    # no admin reconciliation is needed — they merge into the portal canonical
    # names automatically on the next page load.
    "ARIN DARD PORA":            "ARINDARDPORA",
    "RAKH I ASHAM":              "RKHI ASHAM",
    "KONAN BABA GUND":           "KONAN BABAGUND",
    "RAKH I HAJIN":              "RAKHI HAJIN",
    "SHAH PORA ACHOORA CHURWAN": "SHAHPORA ACHOORA CHURWAN",
}

# v24 — 24 villages added to complete district coverage (124 total). These are
# starting enrollment on 20 Oct 2026 (previously untracked). The dashboard
# shows them with a "Started 20 Oct" badge instead of raw figures until data
# starts flowing in. Keys are normalized village names (via norm_name).
NEW_BATCH_START_LABEL = "Started 20 Oct"
NEW_BATCH_VILLAGE_KEYS = {
    # AJAS
    "AJAS||NOORABAD AJAS",
    # ALOOSA
    "ALOOSA||ALOOSA", "ALOOSA||KEHNOOSA", "ALOOSA||MALANGAM", "ALOOSA||QUIL MUQAM",
    # BANDIPORA
    "BANDIPORA||AJAR", "BANDIPORA||ARINDARDPORA", "BANDIPORA||BANDIPORA",
    "BANDIPORA||BONAKOOT", "BANDIPORA||CHITTIBANDAY", "BANDIPORA||KALOOSA NATHPORA",
    "BANDIPORA||KONAN BABAGUND", "BANDIPORA||MADDER", "BANDIPORA||MANTRIGAM",
    "BANDIPORA||QAZIPORA PUTUSHAI", "BANDIPORA||SUMLARSHOKBABA",
    # HAJIN
    "HAJIN||BAHARABAD", "HAJIN||CHANDERGEERN", "HAJIN||HAJIN", "HAJIN||NAIDKHAI",
    "HAJIN||RAKH I MALGAM", "HAJIN||SADUNARA", "HAJIN||SHAH GUND",
    # SUMBAL
    "SUMBAL||RKHI ASHAM",
}

FIRST_BUCKET_VILLAGE_KEYS = {
    "ABDULLIAN", "ASHTANGOO", "BRAR", "CHAK ARSALA KHAN", "CHAK RESHIPORA",
    "CHANDAJI", "CHEWA", "CHUNTIMULLA", "DACHIGAM", "GAAD KHUD", "GULABWARI",
    "GUND GUL SHEIKH", "GUND I BALKH", "GUND I NOWGAM", "GUND I RAMZAN",
    "GUNDI QASIER", "HUSSANGAM", "KHANDIYAL", "KHARPORA", "KILSHAY PAYEEN",
    "KORAGBAL", "LABKACHAL", "MADWAN", "MALANGAM", "MALIK PORA", "MANZ GUND",
    "MASTAN KHOPRI", "NAJIN", "PAPACHAN", "PURANATULAIL", "S K PAYEEN",
    "SHADI PORA", "SHAMTHAN", "SHILVAT", "TAKIYA AHMAD SHAH", "TANGPORA",
    "WAZIRTHAL", "WEVEN", "ZAL PORA", "ZOONIPORA"
}

# Camp directors for the 59 non-first-bucket villages
CAMP_DIRECTORS_59 = {"SUMBAL||SUMBAL INDERKOTE": {"n": "Dr Syed Mubarak Hussain Shah", "p": "9858332300", "t": "SUMBAL", "v": "SUMBAL INDERKOTE"}, "SUMBAL||WAHIDPORA": {"n": "Dr Syed Mubarak Hussain Shah", "p": "9858332300", "t": "SUMBAL", "v": "WAHIDPORA"}, "SUMBAL||GANASTAN": {"n": "Jameel Farooq", "p": "7006912553", "t": "SUMBAL", "v": "Ganastan"}, "SUMBAL||RAKHI SULTANPORA": {"n": "Jameel Farooq", "p": "7006912553", "t": "SUMBAL", "v": "Rakhi Sultanpora"}, "SUMBAL||TRIGAM": {"n": "Dr Suhail Ahmad", "p": "9797756269", "t": "SUMBAL", "v": "Trigam"}, "SUMBAL||HILALABAD": {"n": "Dr Suhail Ahmad", "p": "9797756269", "t": "SUMBAL", "v": "HILALABAD"}, "SUMBAL||RAKHI SHILVAT": {"n": "Jameel Farooq", "p": "7006912553", "t": "SUMBAL", "v": "RAKHI SHILVAT"}, "SUMBAL||ASHAM": {"n": "Jameel Farooq", "p": "7006912553", "t": "SUMBAL", "v": "Asham"}, "SUMBAL||SARIE DANGERPORA": {"n": "Dr Aasima Zehra", "p": "9149687674", "t": "SUMBAL", "v": "SARIE DANGERPORA"}, "SUMBAL||ODINA": {"n": "Dr Shaista Naz", "p": "7780935280", "t": "SUMBAL", "v": "ODINA"}, "SUMBAL||GUNDIKHALIL": {"n": "Dr Mudasir Ahmad Shah", "p": "9906580671", "t": "SUMBAL", "v": "GUNDIKHALIL"}, "SUMBAL||NOWGAM": {"n": "Dr Mudasir Ahmad Shah", "p": "9906580671", "t": "SUMBAL", "v": "NOWGAM"}, "HAJIN||RAKHI HAJIN": {"n": "Ghulam Rasool Hajam", "p": "9797826874", "t": "HAJIN", "v": "RAKHI HAJIN"}, "HAJIN||GUND JAHENGEER": {"n": "Ghulam Rasool Hajam", "p": "9797826874", "t": "HAJIN", "v": "Gund Jahengeer"}, "HAJIN||GUND SADERKOOT": {"n": "Dr Arif Mohd Khan", "p": "7889818735", "t": "HAJIN", "v": "Gund saderkoot"}, "HAJIN||VIJPARA": {"n": "Dr Arif Mohd Khan", "p": "7889818735", "t": "HAJIN", "v": "Vijpara"}, "HAJIN||GUND I PRANG": {"n": "Dr Ateeqa", "p": "9596657419", "t": "HAJIN", "v": "GUND- I- PRANG"}, "HAJIN||SRI HARI KARANGUND": {"n": "Dr Ateeqa", "p": "9596657419", "t": "HAJIN", "v": "SRI HARI KARANGUND"}, "HAJIN||GUNDI BOON": {"n": "Dr Arif Mohd Khan", "p": "7889818735", "t": "HAJIN", "v": "GUNDI BOON"}, "HAJIN||KANIPORA": {"n": "Dr Syed Imran", "p": "7006409066", "t": "HAJIN", "v": "KANIPORA"}, "HAJIN||POSHWARI": {"n": "Dr Abdul Rashid Teli", "p": "8493011248", "t": "HAJIN", "v": "POSHWARI,"}, "HAJIN||GULSHANPORA": {"n": "Dr Abdul Rashid Teli", "p": "8493011248", "t": "HAJIN", "v": "GULSHANPORA"}, "BANDIPORA||WATAPORA": {"n": "Aarif Hussain Rather", "p": "7006515845", "t": "BANDIPORA", "v": "WATAPORA"}, "BANDIPORA||ARAGAM": {"n": "Dr Tariq Ahmad", "p": "9596184321", "t": "BANDIPORA", "v": "Aragam"}, "BANDIPORA||GUNDPORA RAMPORA": {"n": "Dr Tariq Ahmad", "p": "9596184321", "t": "BANDIPORA", "v": "Gundpora Rampora"}, "BANDIPORA||NADIHAL": {"n": "Javid Ahmad Dar (SMS SDL)", "p": "9697876747", "t": "BANDIPORA", "v": "Nadihal"}, "BANDIPORA||ONAGAM": {"n": "Javid Ahmad Dar (SMS SDL)", "p": "9697876747", "t": "BANDIPORA", "v": "Onagam"}, "BANDIPORA||SONERWANI": {"n": "Mohd Abbas Mir (HDO)", "p": "7006051991", "t": "BANDIPORA", "v": "Sonerwani"}, "BANDIPORA||KHAYAR": {"n": "Mohd Abbas Mir (HDO)", "p": "7006051991", "t": "BANDIPORA", "v": "KHAYAR"}, "BANDIPORA||LAWAYPORA": {"n": "Mohd Abbas Mir (HDO)", "p": "7006051991", "t": "BANDIPORA", "v": "LAWAYPORA"}, "BANDIPORA||KUDARA": {"n": "Dr Tariq Ahmad", "p": "9596184321", "t": "BANDIPORA", "v": "KUDARA."}, "BANDIPORA||GAMROO": {"n": "Gulzar Ahmad Khan", "p": "7889808614", "t": "BANDIPORA", "v": "GAMROO"}, "BANDIPORA||LOWDARA": {"n": "Aasif Jameel", "p": "7006414605", "t": "BANDIPORA", "v": "LOWDARA"}, "BANDIPORA||GAROORA": {"n": "Javid Ahmad Dar (SMS SDL)", "p": "9697876747", "t": "BANDIPORA", "v": "GAROORA"}, "BANDIPORA||PANJIGAM": {"n": "Dr Aijaz Ahmad", "p": "9149986467", "t": "BANDIPORA", "v": "PANJIGAM"}, "BANDIPORA||AHEMSHREIF": {"n": "Dr Reyaz Ahmad", "p": "7889374549", "t": "BANDIPORA", "v": "AHEMSHREIF"}, "BANDIPORA||AYATMULLA": {"n": "Dr Reyaz Ahmad", "p": "7889374549", "t": "BANDIPORA", "v": "AYATMULLA"}, "BANDIPORA||BHUTTO": {"n": "Dr Ishtiyaq Mughal", "p": "7780861724", "t": "BANDIPORA", "v": "BHUTTO"}, "BANDIPORA||NASSU": {"n": "Manzoor Ahmad Malla", "p": "7006114318", "t": "BANDIPORA", "v": "NASSU"}, "BANDIPORA||ATHWATOO": {"n": "Dr Sheeraz Ahmad", "p": "8491007147", "t": "BANDIPORA", "v": "ATHWATOO"}, "BANDIPORA||GUND DACHINA": {"n": "Dr Adil Majeed", "p": "7788932598", "t": "BANDIPORA", "v": "GUND DACHINA"}, "ALOOSA||MANGNIPORA": {"n": "Dr Aijaz Ahmad", "p": "9149986467", "t": "ALOOSA", "v": "Mangnipora"}, "AJAS||AJAS": {"n": "Leteef Ahmad Shah SMS III", "p": "", "t": "AJAS", "v": "Ajas"}, "GUREZ||BADWAN WANPORA": {"n": "Dr.Sameer Ahmad Lone, VAS", "p": "70066028181", "t": "GUREZ", "v": "Badwan-Wanpora"}, "GUREZ||GULSHANPORA": {"n": "Dr.Ishfaq Ahamd, VAS", "p": "7051260966", "t": "GUREZ", "v": "Gulshanpora"}, "GUREZ||KANZALWAN NAIL": {"n": "Dr.Ishfaq Ahamd, VAS", "p": "7051260966", "t": "GUREZ", "v": "Kanzalwan-Nail"}, "GUREZ||DAWAR": {"n": "Dr.Naseer Shanum, SDO Gurez", "p": "6005498991", "t": "GUREZ", "v": "Dawar"}, "GUREZ||MARKOOT": {"n": "Dr.Naseer Shanum, SDO Gurez", "p": "6005498991", "t": "GUREZ", "v": "Markoot"}, "GUREZ||SHAHPORA ACHOORA CHURWAN": {"n": "Dr.Sameer Ahmad Lone, VAS", "p": "70066028181", "t": "GUREZ", "v": "Shahpora (Achoora -Churwan)"}, "TULAIL||GUJRAN": {"n": "Dr.Nazir Ahmad", "p": "9419418166", "t": "TULAIL", "v": "Gujran"}, "TULAIL||BADUAAB": {"n": "Dr.Nazir Ahmad", "p": "9419418166", "t": "TULAIL", "v": "Baduaab"}, "TULAIL||BUGLINDER": {"n": "Mr.Abdullah", "p": "7006868262", "t": "TULAIL", "v": "Buglinder"}, "TULAIL||SARDAAB": {"n": "Mr.Abdullah", "p": "7006868262", "t": "TULAIL", "v": "Sardaab"}, "TULAIL||BADUGAM": {"n": "Dr.Aabid VAS", "p": "9149696927", "t": "TULAIL", "v": "Badugam"}, "TULAIL||NEERU": {"n": "Dr.Aabid VAS", "p": "9149696927", "t": "TULAIL", "v": "Neeru"}, "TULAIL||JURNIYAL": {"n": "Dr.Aabid VAS", "p": "9149696927", "t": "TULAIL", "v": "Jurniyal"}, "TULAIL||DANGITHAL": {"n": "Dr.Ab Rehman, VAS", "p": "7780815224", "t": "TULAIL", "v": "Dangithal"}, "TULAIL||ZEDGAY": {"n": "Dr.Ab Rehman, VAS", "p": "7780815224", "t": "TULAIL", "v": "Zedgay"}, "TULAIL||BARNAYEE": {"n": "Dr.Ab Rehman, VAS", "p": "7780815224", "t": "TULAIL", "v": "Barnayee"}}


# =========================================================================
# Normalizers
# =========================================================================

def norm_name(s):
    """UPPER, strip non-alphanumeric, collapse whitespace."""
    s = (s or "").upper()
    s = re.sub(r"[^A-Z0-9\s]", " ", s)
    return re.sub(r"\s+", " ", s).strip()

def canonical_tehsil(tehsil):
    n = norm_name(tehsil)
    if n in TEHSIL_ALIAS:
        return TEHSIL_ALIAS[n]
    return n if n in TEHSIL_REFERENCE else None

def norm_key(tehsil, village):
    canon_t = canonical_tehsil(tehsil) or norm_name(tehsil)
    canon_v = norm_name(village)
    canon_v = VILLAGE_ALIAS.get(canon_v, canon_v)
    # v32 — admin-approved CSV-side spelling aliases. These merge e.g.
    # "RAKH I ASHAM" (as it appears in some uploaded AGRISTACK CSVs) into
    # the portal's canonical "RKHI ASHAM" so the dashboard shows one row,
    # not two. Edited from Admin → CSV Village Reconciliation.
    csv_aliases = _load_csv_village_aliases()
    merge_key = canon_t + "||" + canon_v
    if merge_key in csv_aliases:
        canon_v = csv_aliases[merge_key]
    return canon_t + "||" + canon_v

def is_first_bucket(village):
    return norm_name(village) in FIRST_BUCKET_VILLAGE_KEYS

def pretty_tehsil(tehsil):
    """Title-case tehsil for display."""
    return tehsil.title() if tehsil else tehsil


# =========================================================================
# CSV loading — read all data/YYYY-MM-DD.csv snapshots and aggregate
# =========================================================================

DATA_DIR = os.environ.get("DATA_DIR", os.path.join(os.path.dirname(__file__), "data"))
MIRROR_DIR    = os.path.join(os.path.dirname(os.path.abspath(__file__)), "docs")
MIRROR_FILE   = os.path.join(MIRROR_DIR, "index.html")
NOJEKYLL_FILE = os.path.join(MIRROR_DIR, ".nojekyll")

# Column aliases (match AGRISTACK's various export schemas)
TEHSIL_HEADERS  = ["subDistrictName", "Sub District Name", "Sub-District Name", "subdistrictname", "tehsilName", "Tehsil"]
VILLAGE_HEADERS = ["villageName", "reports.VillageName", "Village Name", "villagename", "Village"]
STATUS_HEADERS  = ["approvalStatus", "Farmer Account Created?", "Farmer Account Created", "accountCreated", "Status"]

def _norm_header(s):
    return re.sub(r"[?_\-\s]", "", (s or "")).lower()

def find_header_idx(header_row, candidates):
    normed = [_norm_header(h) for h in header_row]
    for c in candidates:
        n = _norm_header(c)
        if n in normed:
            return normed.index(n)
    return -1

def normalize_status(raw):
    s = (raw or "").strip().upper()
    if s in ("APPROVED", "YES", "Y", "TRUE"):
        return "APPROVED"
    return s

DATE_FILENAME_RE = re.compile(r"(\d{4})[-._](\d{2})[-._](\d{2})|(\d{2})[-._](\d{2})[-._](\d{4})")

def parse_date_from_filename(fname):
    """Accept 2026-10-04.csv, 04-10-2026.csv, 04.10.2026.csv, etc."""
    base = os.path.basename(fname)
    m = DATE_FILENAME_RE.search(base)
    if not m:
        return None
    g = m.groups()
    if g[0]:  # YYYY-MM-DD
        return "{}-{}-{}".format(g[0], g[1], g[2])
    # DD-MM-YYYY
    return "{}-{}-{}".format(g[5], g[4], g[3])

def parse_snapshot_csv(path):
    """Parse one daily snapshot CSV. Returns {village_key: {issued, approved}} aggregated by village."""
    counts = {}
    with open(path, "r", encoding="utf-8", newline="") as f:
        reader = csv.reader(f)
        try:
            header = next(reader)
        except StopIteration:
            return counts
        t_idx = find_header_idx(header, TEHSIL_HEADERS)
        v_idx = find_header_idx(header, VILLAGE_HEADERS)
        s_idx = find_header_idx(header, STATUS_HEADERS)
        if t_idx < 0 or v_idx < 0 or s_idx < 0:
            raise ValueError(
                "{}: header must have tehsil, village and status columns".format(os.path.basename(path))
            )
        for row in reader:
            if not row or len(row) <= max(t_idx, v_idx, s_idx):
                continue
            tehsil = (row[t_idx] or "").strip()
            village = (row[v_idx] or "").strip()
            if not tehsil or not village:
                continue
            key = norm_key(tehsil, village)
            rec = counts.setdefault(key, {
                "tehsil": tehsil, "village": village,
                "issued": 0, "approved": 0,
            })
            rec["issued"] += 1
            if normalize_status(row[s_idx]) == "APPROVED":
                rec["approved"] += 1
    return counts

def discover_snapshots():
    """Scan data/ for CSV files, group by inferred date, return sorted
    [(YYYY-MM-DD, path)]. v37 — filter by effective_baseline_date() (not the
    old static BASELINE_DATE) so the cutoff moves forward as new monthly
    baselines get uploaded."""
    snaps = []
    if not os.path.isdir(DATA_DIR):
        return snaps
    cutoff = effective_baseline_date()
    for path in sorted(glob.glob(os.path.join(DATA_DIR, "*.csv"))):
        d = parse_date_from_filename(path)
        if d and d > cutoff:
            snaps.append((d, path))
    snaps.sort(key=lambda x: x[0])
    return snaps

# =========================================================================
# v37 — Monthly baselines on disk at data/baselines/YYYY-MM.csv
# Each file is month-only enrollments for that month. Dashboard baseline =
# sum of all uploaded monthly baselines, per village.
# =========================================================================

MONTH_BASELINES_DIR = os.path.join(DATA_DIR, "baselines")
_MONTH_FILE_RE = re.compile(r"^(\d{4})-(\d{2})\.csv$")

def _month_end_date(ym):
    """ym is 'YYYY-MM'. Return 'YYYY-MM-DD' for the last day of that month."""
    y, m = ym.split("-"); y = int(y); m = int(m)
    if m == 12:
        nxt = datetime(y+1, 1, 1)
    else:
        nxt = datetime(y, m+1, 1)
    last = nxt - timedelta(days=1)
    return last.strftime("%Y-%m-%d")

def _month_label(ym):
    """'2026-10' -> 'October 2026'."""
    try:
        return datetime.strptime(ym + "-01", "%Y-%m-%d").strftime("%B %Y")
    except Exception:
        return ym

def list_month_baseline_files():
    """Return sorted [(ym, path)] of baseline files that look like YYYY-MM.csv."""
    out = []
    if not os.path.isdir(MONTH_BASELINES_DIR):
        return out
    for path in sorted(glob.glob(os.path.join(MONTH_BASELINES_DIR, "*.csv"))):
        m = _MONTH_FILE_RE.match(os.path.basename(path))
        if m:
            out.append(("{}-{}".format(m.group(1), m.group(2)), path))
    out.sort(key=lambda x: x[0])
    return out

def load_month_baselines():
    """Parse every monthly baseline CSV and SUM per-village counts.
    Returns (sum_counts, months_meta):
      sum_counts  = {village_key: {tehsil, village, issued, approved}}
      months_meta = [{"month": "2026-08", "label": "August 2026", "end": "2026-08-31",
                      "issued": N, "approved": M, "villages": V, "path": "..."}]
    """
    sum_counts = {}
    months_meta = []
    for ym, path in list_month_baseline_files():
        try:
            mt = os.path.getmtime(path)
            cached = _snapshot_parse_cache.get(path)
            if cached and cached[0] == mt:
                snap = cached[1]
            else:
                snap = parse_snapshot_csv(path)
                _snapshot_parse_cache[path] = (mt, snap)
        except Exception as e:
            months_meta.append({
                "month": ym, "label": _month_label(ym), "end": _month_end_date(ym),
                "issued": 0, "approved": 0, "villages": 0, "path": path,
                "error": str(e),
            })
            continue
        m_iss = m_app = 0
        for k, v in snap.items():
            prev = sum_counts.get(k, {})
            sum_counts[k] = {
                "tehsil":  prev.get("tehsil", v["tehsil"]),
                "village": prev.get("village", v["village"]),
                "issued":   prev.get("issued", 0)   + v["issued"],
                "approved": prev.get("approved", 0) + v["approved"],
            }
            m_iss += v["issued"]
            m_app += v["approved"]
        months_meta.append({
            "month": ym, "label": _month_label(ym), "end": _month_end_date(ym),
            "issued": m_iss, "approved": m_app, "villages": len(snap), "path": path,
        })
    return sum_counts, months_meta

def effective_baseline_date():
    """Last day of the latest uploaded monthly baseline, or safe fallback."""
    files = list_month_baseline_files()
    if not files:
        return _BASELINE_FALLBACK_DATE
    latest_ym = files[-1][0]
    return _month_end_date(latest_ym)

def effective_baseline_label():
    files = list_month_baseline_files()
    if not files:
        return _BASELINE_FALLBACK_LABEL
    latest_ym = files[-1][0]
    return "through {}".format(datetime.strptime(effective_baseline_date(), "%Y-%m-%d").strftime("%d %b %Y"))

def baseline_counts():
    """v37 — Return {village_key: {issued, approved, tehsil, village}} from
    the SUM of all uploaded monthly baseline CSVs."""
    sum_counts, _ = load_month_baselines()
    out = {}
    for k, v in sum_counts.items():
        out[k] = {
            "tehsil": v["tehsil"], "village": v["village"],
            "issued": v["issued"], "approved": v["approved"],
        }
    return out

def _merge(dst, src):
    """Overlay src counts onto dst for the same village key. AGRISTACK snapshots
    are cumulative — counts only grow — so if src shows fewer records than dst
    (e.g. a partial file was uploaded by mistake), we keep the higher count. This
    keeps per-day additions non-negative under all upload conditions.
    Keys only in dst are kept (so baseline persists for villages not in snapshot).
    """
    for k, v in src.items():
        prev = dst.get(k, {})
        dst[k] = {
            "tehsil": prev.get("tehsil", v["tehsil"]),
            "village": prev.get("village", v["village"]),
            "issued": max(v["issued"], prev.get("issued", 0)),
            "approved": max(v["approved"], prev.get("approved", 0)),
        }

# v37 — the additive upload mode (v36) has been removed. Monthly baselines
# now carry the historical totals; daily CSVs within the current month are
# standard cumulative-growing AGRISTACK exports, merged via max().

def build_state():
    """Load baseline + all snapshots. Returns:
      - current_counts: {key: {issued, approved, ...}} -> latest total per village
      - per_date_counts: {YYYY-MM-DD: {key: {issued,approved}}} -> cumulative at that date
      - sorted_dates: [YYYY-MM-DD] -> baseline date first, then snapshot dates

    v37.1 — Monthly baselines are month-only enrollments (user's Option A).
    AGRISTACK daily CSVs are ALSO month-only (they reset at month start and
    grow through the month). So the correct math is:

        cumulative_per_village = sum(monthly_baselines) + max(daily_snapshots)

    Across daily snapshots within one month, snapshots are max-merged (they
    grow monotonically as the month progresses). The running max is then
    SUMMED onto the baseline — not max-merged — so newly-added daily rows
    actually show up on the dashboard.
    """
    base = baseline_counts()
    baseline_date = effective_baseline_date()
    per_date = {baseline_date: {k: dict(v) for k, v in base.items()}}
    sorted_dates = [baseline_date]
    errors = []
    current_month_max = {}  # running max across daily snapshots (month-only)
    for date, path in discover_snapshots():
        try:
            mt = os.path.getmtime(path)
            cached = _snapshot_parse_cache.get(path)
            if cached and cached[0] == mt:
                snap = cached[1]
            else:
                snap = parse_snapshot_csv(path)
                _snapshot_parse_cache[path] = (mt, snap)
        except Exception as e:
            errors.append(str(e))
            continue
        # Daily snapshots within the current month are cumulative-within-month
        # and grow day over day, so running max keeps them non-decreasing.
        _merge(current_month_max, snap)
        # Day N cumulative = baseline + running-max of current-month daily snaps.
        day_cum = {}
        for k, v in base.items():
            day_cum[k] = {
                "tehsil":   v["tehsil"],
                "village":  v["village"],
                "issued":   v["issued"],
                "approved": v["approved"],
            }
        for k, v in current_month_max.items():
            prev = day_cum.get(k, {})
            day_cum[k] = {
                "tehsil":   prev.get("tehsil", v["tehsil"]),
                "village":  prev.get("village", v["village"]),
                "issued":   prev.get("issued", 0)   + v["issued"],
                "approved": prev.get("approved", 0) + v["approved"],
            }
        per_date[date] = day_cum
        sorted_dates.append(date)
    cumulative = per_date[sorted_dates[-1]] if sorted_dates else {k: dict(v) for k, v in base.items()}
    return cumulative, per_date, sorted_dates, errors


# =========================================================================
# Daily additions — differences between consecutive dated snapshots
# =========================================================================

def per_day_additions(per_date, sorted_dates):
    """Return {YYYY-MM-DD: {district_total_issued_added, by_tehsil, by_village_key}}.
    For the baseline date it's the baseline totals themselves (no previous).
    """
    out = {}
    for i, d in enumerate(sorted_dates):
        current = per_date[d]
        if i == 0:
            # Baseline — "additions" is the baseline itself.
            tot = sum(v["issued"] for v in current.values())
            by_t = {}
            by_v = {}
            for k, v in current.items():
                t = canonical_tehsil(v["tehsil"]) or norm_name(v["tehsil"])
                by_t[t] = by_t.get(t, 0) + v["issued"]
                by_v[k] = v["issued"]
            out[d] = {"total": tot, "by_tehsil": by_t, "by_village": by_v}
            continue
        prev = per_date[sorted_dates[i-1]]
        tot = 0
        by_t = {}
        by_v = {}
        all_keys = set(current.keys()) | set(prev.keys())
        for k in all_keys:
            c = current.get(k, {}).get("issued", 0)
            p = prev.get(k, {}).get("issued", 0)
            delta = c - p
            if delta == 0:
                continue
            tehsil_name = (current.get(k) or prev.get(k))["tehsil"]
            t = canonical_tehsil(tehsil_name) or norm_name(tehsil_name)
            by_t[t] = by_t.get(t, 0) + delta
            by_v[k] = delta
            tot += delta
        out[d] = {"total": tot, "by_tehsil": by_t, "by_village": by_v}
    return out


# =========================================================================
# Nested view structure — same shape today's dashboard expects
# =========================================================================

# ---- Overrides persisted in data/ (and committed to GitHub) -----------
TARGETS_OVERRIDE_FILE = os.path.join(DATA_DIR, "targets.json")
CD_OVERRIDE_FILE      = os.path.join(DATA_DIR, "camp_directors.json")
VILLAGE_MAPPING_FILE  = os.path.join(DATA_DIR, "village_mappings.json")
CSV_ALIAS_FILE        = os.path.join(DATA_DIR, "csv_village_aliases.json")

# v32 — CSV-side village aliases, cached in memory. Called from every norm_key()
# invocation (runs ~50k times per CSV), so we avoid per-call file stats:
# "loaded" is a flag flipped true the first time we read the file, and only
# cleared by _save_csv_village_aliases + _invalidate_snapshot_parse_cache.
_csv_alias_cache = {"loaded": False, "data": {}}

def _load_csv_village_aliases():
    """Return {"TEHSIL_NORM||CSV_VILLAGE_NORM": "PORTAL_VILLAGE_NORM"}.
    Admin-approved via CSV Village Reconciliation; merges a CSV-side spelling
    into the portal's canonical village so uploaded data lands on the right row
    instead of creating a duplicate."""
    if _csv_alias_cache["loaded"]:
        return _csv_alias_cache["data"]
    try:
        if os.path.exists(CSV_ALIAS_FILE):
            with open(CSV_ALIAS_FILE, "r", encoding="utf-8") as f:
                _csv_alias_cache["data"] = json.load(f) or {}
    except Exception:
        _csv_alias_cache["data"] = {}
    _csv_alias_cache["loaded"] = True
    return _csv_alias_cache["data"]

def _save_csv_village_aliases(aliases):
    os.makedirs(DATA_DIR, exist_ok=True)
    with open(CSV_ALIAS_FILE, "w", encoding="utf-8") as f:
        json.dump(aliases, f, indent=2, sort_keys=True)
    # Bust both caches so next page load re-parses CSVs with new aliases.
    _csv_alias_cache["loaded"] = False
    _csv_alias_cache["data"] = {}
    _invalidate_snapshot_parse_cache()


# v33 — cache parsed CSV snapshots in memory, keyed by (path, mtime). On a
# cold start with many large daily snapshots this is the dominant cost of
# the first page load; after this cache warms once, repeat parses are free.
# Cleared whenever CSV village aliases change (parse embeds norm_key output).
_snapshot_parse_cache = {}  # {path: (mtime, parsed_dict)}

def _invalidate_snapshot_parse_cache():
    _snapshot_parse_cache.clear()

def load_targets_overrides():
    """Return {norm_key: int}. Overrides merge on top of DEFAULT_TARGETS."""
    if not os.path.exists(TARGETS_OVERRIDE_FILE):
        return {}
    try:
        with open(TARGETS_OVERRIDE_FILE, "r", encoding="utf-8") as f:
            raw = json.load(f)
        return {k: int(v) for k, v in raw.items() if v is not None}
    except Exception:
        return {}

def load_cd_overrides():
    """Return {norm_key: {n, p, t, v}} overrides, merged on top of CAMP_DIRECTORS_59."""
    if not os.path.exists(CD_OVERRIDE_FILE):
        return {}
    try:
        with open(CD_OVERRIDE_FILE, "r", encoding="utf-8") as f:
            return json.load(f)
    except Exception:
        return {}

def load_village_mappings():
    """Return admin-set portal→sheet mappings used when reconciling the
    Google Sheet's village names with the portal's. Shape:
      { "TEHSIL_NORM||PORTAL_VILLAGE_NORM":  "SHEET_VILLAGE_NORM_or_special" }

    Portal villages are the authoritative, fixed set — one row per portal
    village. The value is which sheet row (within the same tehsil) feeds
    that portal village:
      - absent / empty         → auto-match (exact norm, then VILLAGE_ALIAS)
      - "__NONE__"             → no sheet row (don't pull any data)
      - any other string       → the sheet-village norm to pull from

    This lets admins deduplicate when the sheet has the same portal village
    under two spellings — only the chosen sheet row contributes.
    """
    if not os.path.exists(VILLAGE_MAPPING_FILE):
        return {}
    try:
        with open(VILLAGE_MAPPING_FILE, "r", encoding="utf-8") as f:
            return json.load(f) or {}
    except Exception:
        return {}

def save_village_mappings(mappings):
    os.makedirs(DATA_DIR, exist_ok=True)
    with open(VILLAGE_MAPPING_FILE, "w", encoding="utf-8") as f:
        json.dump(mappings, f, indent=2, sort_keys=True)

def effective_targets():
    """DEFAULT_TARGETS as a list of (tehsil, village, target) with overrides applied."""
    overrides = load_targets_overrides()
    seen = set()
    out = []
    for t, v, tg in DEFAULT_TARGETS:
        k = norm_key(t, v)
        seen.add(k)
        out.append((t, v, overrides.get(k, tg)))
    # Any override for a village not in defaults → add as a new target row
    for k, tg in overrides.items():
        if k in seen:
            continue
        parts = k.split("||", 1)
        if len(parts) == 2:
            out.append((parts[0].title(), parts[1].title(), tg))
    return out

def villages_seen_in_uploads():
    """Scan every daily snapshot CSV in data/ and return a dict keyed by
    norm_key -> {tehsil, village} for villages that have ever appeared in a
    snapshot. Used by admin pages to surface villages that showed up in a CSV
    but aren't yet in DEFAULT_TARGETS or CAMP_DIRECTORS_59, so an admin can
    quickly assign targets / directors to them.
    """
    seen = {}
    for date, path in discover_snapshots():
        try:
            counts = parse_snapshot_csv(path)
        except Exception:
            continue
        for key, rec in counts.items():
            # Keep first-seen display spelling
            if key not in seen:
                seen[key] = {"tehsil": rec["tehsil"], "village": rec["village"]}
    return seen

# =========================================================================
# Pending Entries — pulled from the published Google Sheet
# =========================================================================

# ---------------------------------------------------------------------------
# KILL SWITCH — Google Sheet integration
# ---------------------------------------------------------------------------
# Flip to True to re-enable the live Pending Entries column pulled from the
# published Google Sheet. When False (default now), the portal makes ZERO
# network calls to Google — no cold-start blocking, no cache logic, no
# 15-second timeouts on the first page load. The Pending column is force-
# hidden on the dashboard regardless of the saved admin toggle, and the
# Reconciliation Data admin page shows a disabled notice.
# To bring it back: set PENDING_SHEET_ENABLED = True, push, done.
PENDING_SHEET_ENABLED = False
# ---------------------------------------------------------------------------

# The sheet is "Published to web → CSV" so this URL returns raw CSV with no auth.
# Override by setting PENDING_SHEET_URL env var on Render if the URL changes.
DEFAULT_PENDING_SHEET_URL = (
    "https://docs.google.com/spreadsheets/d/e/"
    "2PACX-1vQ8OtxiJ6k3O37CNEbOgMW_XxOlXvdvKFc22-o0f7cnEBdQF_aBJ8EKjAtkRcnv9PM4jLV0PZ8fCKtq/"
    "pub?output=csv"
)
PENDING_SHEET_URL = os.environ.get("PENDING_SHEET_URL", DEFAULT_PENDING_SHEET_URL)
PENDING_CACHE_SECONDS = int(os.environ.get("PENDING_CACHE_SECONDS", "300"))  # 5 min

# Portal-wide settings persisted to disk + GitHub. Currently just one flag:
# show_pending_entries — admin toggles whether the Pending Entries column is
# visible to all viewers on the dashboard.
SETTINGS_FILE = os.path.join(DATA_DIR, "portal_settings.json")

def load_settings():
    defaults = {
        "show_pending_entries": False,         # master toggle — governs CD views
        "show_pending_entries_tehsil": False,  # extra flag — tehsil & village views only show pending when both this and the master are on
        "show_new_batch_villages": False,      # v27 — hide the 24 "Started 20 Oct" villages everywhere until enrollment data starts
        "new_batch_start_label": "20 Oct",     # v28 — label shown in the "Started …" badge for new-batch villages; admin can edit
        "show_claimed_pct": False,             # v38 — bucket claimed % column (sourced from Buckets Un-Claimed Report xlsx); off until admin verifies
    }
    if not os.path.exists(SETTINGS_FILE):
        return defaults
    try:
        with open(SETTINGS_FILE, "r", encoding="utf-8") as f:
            s = json.load(f)
        for k, v in defaults.items():
            s.setdefault(k, v)
        return s
    except Exception:
        return defaults

def save_settings(settings):
    os.makedirs(DATA_DIR, exist_ok=True)
    with open(SETTINGS_FILE, "w", encoding="utf-8") as f:
        json.dump(settings, f, indent=2, sort_keys=True)

# Column-name aliases (checked after norm_header normalization — lowercase, no spaces/punctuation).
PENDING_VILLAGE_HEADERS = ["village", "villagename", "village name", "reports.villagename", "villagescope", "name of village"]
PENDING_TEHSIL_HEADERS  = ["tehsil", "subdistrictname", "sub district name", "subdistrict", "name of tehsil"]

# Three columns that go into the Pending formula:
#   Pending = max(0, Total Buckets − Generated − Not Generated)
PENDING_TOTAL_HEADERS   = ["totalbuckets", "total buckets", "totalbucket", "total bucket",
                           "buckets", "totalfarmerids", "total farmer ids", "total"]
PENDING_GEN_HEADERS     = ["generated", "generatedfarmerids", "generated farmer ids",
                           "farmeridsgenerated", "farmer ids generated", "issued", "done"]
PENDING_NOTGEN_HEADERS  = ["notgenerated", "not generated", "notgeneratedfarmerids",
                           "not generated farmer ids", "rejected", "excluded",
                           "cannotbegenerated", "cannot be generated"]

# Fallback: direct "Pending" column (used only if the three columns above can't all be found).
PENDING_DIRECT_HEADERS  = ["pendingentries", "pending entries",
                           "notyetsubmitted", "not yet submitted",
                           "pendingentriesonsubmissionportal", "pending entries on submission portal",
                           "notsubmitted", "not submitted",
                           "pending", "balance"]

# In-process cache
_pending_cache = {"ts": 0, "map": {}, "sheet_rows": [],
                  "sheet_by_tehsil": {}, "error": None,
                  "columns_seen": [], "rows_matched": 0, "formula": None}

def _norm_header_cmp(s):
    return re.sub(r"[^a-z0-9]", "", (s or "").lower())

def _find_col(normed_header, candidates):
    for i, h in enumerate(normed_header):
        if any(h == _norm_header_cmp(cand) for cand in candidates):
            return i
    return -1

def _all_portal_keys_with_display():
    """Every village the portal knows about, keyed by norm_key. Value is
    {tehsil_display, village_display, canon_tehsil, portal_village_norm}.
    Union of DEFAULT_TARGETS (+ overrides) and CAMP_DIRECTORS_59 (+ overrides).
    """
    out = {}
    def _add(t_disp, v_disp):
        canon_t = canonical_tehsil(t_disp) or norm_name(t_disp)
        v_norm  = norm_name(v_disp)
        v_norm  = VILLAGE_ALIAS.get(v_norm, v_norm)
        k = canon_t + "||" + v_norm
        if k not in out:
            out[k] = {
                "tehsil_display": t_disp,
                "village_display": v_disp,
                "canon_tehsil": canon_t,
                "portal_village_norm": v_norm,
            }
    for t, v, _tg in effective_targets():
        _add(t, v)
    for k, cd in effective_camp_directors().items():
        _add(cd.get("t", ""), cd.get("v", ""))
    return out

def fetch_pending_entries(force=False):
    """Fetch the published Google Sheet and return
        {portal_norm_key: {"generated": int, "notgen": int, "total": int,
                           "has_direct": bool, "direct_pending": int,
                           "sheet_tehsil": str, "sheet_village": str,
                           "source": "manual" | "exact" | "alias"}}

    Two-pass flow:
      1. Scan every sheet row, group by (canon_tehsil, sheet_village_norm_raw).
      2. For each portal village (DEFAULT_TARGETS + overrides + CAMP_DIRECTORS_59),
         pull the matching sheet row:
            - admin mapping (portal_key → sheet_village_norm) wins;
              '__NONE__' means "no sheet row"
            - else exact match of portal_village_norm in that tehsil's sheet rows
            - else VILLAGE_ALIAS lookup (sheet_village_norm after alias == portal_village_norm)

    The dashboard then computes
        pending = max(0, portal_target − generated − notgen)
    using the per-village target already in the portal.

    If the sheet has a direct Pending column but no Total/Generated/NotGen,
    the dict carries 'has_direct': True and the dashboard uses direct_pending as-is.

    Also populates _pending_cache['sheet_rows'] (flat list of all sheet rows)
    and _pending_cache['sheet_by_tehsil'] = {canon_tehsil: {sheet_v_norm: row_data}}
    for the admin Reconciliation page.
    Fails silently so the dashboard still renders.
    """
    # Kill switch — never make a network call when disabled.
    if not PENDING_SHEET_ENABLED:
        _pending_cache.update({"ts": 0, "map": {}, "sheet_rows": [], "sheet_by_tehsil": {},
                               "error": "disabled", "formula": None})
        return {}
    import time, urllib.request
    now = time.time()
    if not force and (now - _pending_cache["ts"]) < PENDING_CACHE_SECONDS and _pending_cache["map"]:
        return _pending_cache["map"]
    if not PENDING_SHEET_URL:
        _pending_cache.update({"ts": now, "map": {}, "sheet_rows": [], "sheet_by_tehsil": {},
                               "error": "PENDING_SHEET_URL not set"})
        return {}
    try:
        req = urllib.request.Request(PENDING_SHEET_URL, headers={
            "User-Agent": "farmer-id-portal/1.0 (+https://github.com/)",
        })
        with urllib.request.urlopen(req, timeout=15) as resp:
            raw = resp.read().decode("utf-8", errors="replace")
    except Exception as e:
        _pending_cache.update({"ts": now, "map": {}, "sheet_rows": [], "sheet_by_tehsil": {},
                               "error": "fetch failed: {}".format(e)})
        return {}

    import io
    try:
        reader = csv.reader(io.StringIO(raw))
        rows = list(reader)
    except Exception as e:
        _pending_cache.update({"ts": now, "map": {}, "sheet_rows": [], "sheet_by_tehsil": {},
                               "error": "CSV parse failed: {}".format(e)})
        return {}
    if not rows or len(rows) < 2:
        _pending_cache.update({"ts": now, "map": {}, "sheet_rows": [], "sheet_by_tehsil": {},
                               "error": "sheet has no data rows"})
        return {}

    # Find header row — accept any row within the first 5 where village + either
    # (total+generated+notGenerated) OR a direct pending column is present.
    header_row_idx = None
    v_idx = t_idx = -1
    tot_idx = gen_idx = ng_idx = direct_idx = -1
    formula = None
    for ri in range(min(5, len(rows))):
        header = rows[ri]
        normed = [_norm_header_cmp(h) for h in header]
        try_v   = _find_col(normed, PENDING_VILLAGE_HEADERS)
        try_t   = _find_col(normed, PENDING_TEHSIL_HEADERS)
        try_tot = _find_col(normed, PENDING_TOTAL_HEADERS)
        try_gen = _find_col(normed, PENDING_GEN_HEADERS)
        try_ng  = _find_col(normed, PENDING_NOTGEN_HEADERS)
        try_dir = _find_col(normed, PENDING_DIRECT_HEADERS)
        if try_v < 0:
            continue
        # Prefer the three-column formula
        if try_tot >= 0 and try_gen >= 0 and try_ng >= 0:
            header_row_idx, v_idx, t_idx = ri, try_v, try_t
            tot_idx, gen_idx, ng_idx = try_tot, try_gen, try_ng
            formula = "total - generated - not_generated"
            break
        # Fallback to direct pending column
        if try_dir >= 0:
            header_row_idx, v_idx, t_idx, direct_idx = ri, try_v, try_t, try_dir
            formula = "direct"
            break

    if header_row_idx is None:
        header_show = rows[0] if rows else []
        _pending_cache.update({
            "ts": now, "map": {}, "sheet_rows": [], "sheet_by_tehsil": {},
            "error": ("couldn't find Village column with either (Total Buckets + Generated + Not Generated) "
                      "or a direct Pending column. Headers seen: {}").format(header_show),
            "columns_seen": header_show,
            "formula": None,
        })
        return {}

    def to_int(s):
        s = str(s or "").strip().replace(",", "")
        if not s:
            return 0
        try:
            return int(float(s))
        except ValueError:
            return 0

    # ---- Pass 1: build sheet row index ----------------------------------
    sheet_rows = []
    sheet_by_tehsil = {}  # {canon_t: {sheet_v_norm_raw: aggregated row}}
    for row in rows[header_row_idx + 1:]:
        if len(row) <= v_idx:
            continue
        village = (row[v_idx] or "").strip()
        if not village:
            continue
        tehsil = (row[t_idx] or "").strip() if t_idx >= 0 and t_idx < len(row) else ""

        if formula == "total - generated - not_generated":
            total  = to_int(row[tot_idx]) if tot_idx < len(row) else 0
            genn   = to_int(row[gen_idx]) if gen_idx < len(row) else 0
            notgen = to_int(row[ng_idx])  if ng_idx  < len(row) else 0
            direct_val = None
        else:
            total = genn = notgen = 0
            direct_val = to_int(row[direct_idx]) if direct_idx < len(row) else 0

        inferred_tehsil = False
        if not tehsil:
            matched_tehsil = _find_tehsil_for_village(village)
            if matched_tehsil:
                tehsil = matched_tehsil
                inferred_tehsil = True

        canon_t = canonical_tehsil(tehsil) or norm_name(tehsil) if tehsil else ""
        v_norm_raw = norm_name(village)

        row_data = {
            "sheet_tehsil": tehsil,
            "sheet_village": village,
            "canon_tehsil": canon_t,
            "sheet_village_norm": v_norm_raw,
            "generated": genn, "notgen": notgen,
            "total": total, "direct_pending": direct_val,
            "inferred_tehsil": inferred_tehsil,
        }
        sheet_rows.append(row_data)

        # Index into sheet_by_tehsil; collide-sum if same (tehsil, village_norm) appears twice
        if canon_t:
            bucket = sheet_by_tehsil.setdefault(canon_t, {})
            if v_norm_raw in bucket:
                prev = bucket[v_norm_raw]
                prev["generated"] += genn
                prev["notgen"]    += notgen
                prev["total"]     += total
                if direct_val is not None:
                    prev["direct_pending"] = (prev.get("direct_pending") or 0) + direct_val
                prev["dup_count"] = prev.get("dup_count", 1) + 1
            else:
                bucket[v_norm_raw] = {
                    "sheet_tehsil": tehsil, "sheet_village": village,
                    "generated": genn, "notgen": notgen,
                    "total": total, "direct_pending": direct_val,
                    "dup_count": 1,
                }

    # ---- Pass 2: resolve each portal village to a sheet row -------------
    mappings = load_village_mappings()
    portal_keys = _all_portal_keys_with_display()
    out = {}
    matched = 0

    for portal_key, pinfo in portal_keys.items():
        canon_t = pinfo["canon_tehsil"]
        portal_v_norm = pinfo["portal_village_norm"]
        tehsil_sheets = sheet_by_tehsil.get(canon_t, {})

        mapping = mappings.get(portal_key)
        chosen = None
        source = None

        if mapping == "__NONE__":
            # Admin explicitly chose "no sheet row"
            continue
        if mapping:
            chosen = tehsil_sheets.get(mapping)
            source = "manual"
        if chosen is None:
            # Auto-match: 1) exact norm match
            if portal_v_norm in tehsil_sheets:
                chosen = tehsil_sheets[portal_v_norm]
                source = "exact"
            else:
                # 2) VILLAGE_ALIAS lookup — find any sheet row whose aliased norm == portal norm
                for sv_norm, srow in tehsil_sheets.items():
                    if VILLAGE_ALIAS.get(sv_norm, sv_norm) == portal_v_norm:
                        chosen = srow
                        source = "alias"
                        break

        if chosen is None:
            continue

        out[portal_key] = {
            "generated": chosen["generated"],
            "notgen":    chosen["notgen"],
            "total":     chosen["total"],
            "direct_pending": chosen.get("direct_pending") or 0,
            "has_direct": chosen.get("direct_pending") is not None,
            "sheet_tehsil":  chosen["sheet_tehsil"],
            "sheet_village": chosen["sheet_village"],
            "source": source,
        }
        matched += 1

    _pending_cache.update({
        "ts": now, "map": out,
        "sheet_rows": sheet_rows,
        "sheet_by_tehsil": sheet_by_tehsil,
        "error": None,
        "columns_seen": rows[header_row_idx],
        "formula": formula,
        "rows_matched": matched,
    })
    return out

def _find_tehsil_for_village(village):
    """When the sheet lacks a tehsil column, look up which tehsil the village
    belongs to by scanning DEFAULT_TARGETS + CAMP_DIRECTORS_59. Returns tehsil
    string or None.
    """
    v_norm = norm_name(village)
    v_norm = VILLAGE_ALIAS.get(v_norm, v_norm)
    for t, v, _tg in DEFAULT_TARGETS:
        if norm_name(v) == v_norm or VILLAGE_ALIAS.get(norm_name(v), norm_name(v)) == v_norm:
            return t
    for k, cd in CAMP_DIRECTORS_59.items():
        if k.split("||", 1)[1] == v_norm:
            return cd["t"]
    return None


def effective_camp_directors():
    """Return merged camp-director map keyed by norm_key -> {n,p,t,v}.
    Entries whose name is 'NA' / 'N/A' (any case) are treated as 'no director'
    and dropped — the user uses NA as a placeholder for 'not yet assigned'.
    """
    merged = {k: dict(v) for k, v in CAMP_DIRECTORS_59.items()}
    for k, v in load_cd_overrides().items():
        merged[k] = v
    # Filter out NA placeholders — those villages won't appear in CD views.
    out = {}
    for k, v in merged.items():
        name = (v.get("n") or "").strip().upper()
        if name and name not in ("NA", "N/A", "NOT AVAILABLE"):
            out[k] = v
    return out

def camp_director_for(tehsil, village):
    """Overridden version — reads live overrides, not just baked-in."""
    return effective_camp_directors().get(norm_key(tehsil, village))


# v29 — in-memory cache for build_nested_structure so concurrent dashboard
# loads don't re-parse every CSV / recompute every tehsil roll-up on each hit.
# Keyed by skip_pending (True for mirror build, False for live dashboard). On
# any admin write that changes dashboard content, we call
# _invalidate_dashboard_cache() so the next visitor gets fresh numbers.
_dashboard_cache = {}           # {skip_pending: (ts, state_dict)}
DASHBOARD_CACHE_SECONDS = 30

def _invalidate_dashboard_cache():
    _dashboard_cache.clear()

def build_nested_structure(skip_pending=False):
    import time
    now = time.time()
    hit = _dashboard_cache.get(skip_pending)
    if hit and (now - hit[0]) < DASHBOARD_CACHE_SECONDS:
        return hit[1]
    state = _build_nested_structure_fresh(skip_pending=skip_pending)
    _dashboard_cache[skip_pending] = (now, state)
    return state


def _build_nested_structure_fresh(skip_pending=False):
    cumulative, per_date, sorted_dates, errors = build_state()

    # Pending Entries pulled from the published Google Sheet (cached).
    # The mirror build sets skip_pending=True so the static publish never
    # waits on Google — the mirror has the Pending column hidden anyway.
    pending_map = {} if skip_pending else fetch_pending_entries()

    # Target map — DEFAULT_TARGETS + any overrides from data/targets.json.
    # Keep display spellings alongside targets.
    targets = {}  # norm_key -> target
    display = {}  # norm_key -> (display_tehsil, display_village)
    for t, v, tg in effective_targets():
        k = norm_key(t, v)
        targets[k] = tg
        display[k] = (t, v)

    # v37 — baseline per village = sum of all uploaded monthly baseline CSVs.
    # Dict shape: {norm_key: {issued, approved}}
    baseline_by_key = baseline_counts()

    def _bl(key):
        rec = baseline_by_key.get(key)
        if rec:
            return rec["issued"], rec["approved"]
        return 0, 0

    # Build village rows: union of (targets ∪ cumulative)
    villages = {}
    for key, tgt in targets.items():
        rec = cumulative.get(key)
        iss_b, app_b = _bl(key)
        if rec:
            portal_disp = display.get(key)
            disp_t = portal_disp[0] if portal_disp else rec["tehsil"]
            disp_v = portal_disp[1] if portal_disp else rec["village"]
            villages[key] = {
                "tehsil": disp_t, "village": disp_v, "target": tgt,
                "issued": rec["issued"], "approved": rec["approved"],
                "issuedBaseline": iss_b,
                "approvedBaseline": app_b,
                "firstBucket": is_first_bucket(disp_v),
                "campDirector": camp_director_for(disp_t, disp_v),
            }
        else:
            disp_t, disp_v = display.get(key, (key.split("||")[0], key.split("||")[1] if "||" in key else ""))
            villages[key] = {
                "tehsil": disp_t, "village": disp_v, "target": tgt,
                "issued": iss_b, "approved": app_b,
                "issuedBaseline": iss_b, "approvedBaseline": app_b,
                "firstBucket": is_first_bucket(disp_v),
                "campDirector": camp_director_for(disp_t, disp_v),
            }

    for key, rec in cumulative.items():
        if key in villages:
            continue
        iss_b, app_b = _bl(key)
        villages[key] = {
            "tehsil": rec["tehsil"], "village": rec["village"], "target": 0,
            "issued": rec["issued"], "approved": rec["approved"],
            "issuedBaseline": iss_b, "approvedBaseline": app_b,
            "firstBucket": is_first_bucket(rec["village"]),
            "campDirector": camp_director_for(rec["tehsil"], rec["village"]),
        }

    # v24 — flag the 24 new-batch villages (starting 20 Oct) so the dashboard
    # shows a "Started 20 Oct" badge instead of their 0/0 figures.
    for key, v in villages.items():
        v["newBatch"] = (key in NEW_BATCH_VILLAGE_KEYS)

    # v38 — attach bucket-claimed % per village from BUCKET_CLAIMED lookup.
    # Each entry carries: bucketTotal, bucketClaimed, claimedPct (0 if unknown).
    for key, v in villages.items():
        bc = BUCKET_CLAIMED.get(key)
        if bc:
            v["bucketTotal"]   = bc.get("t", 0)
            v["bucketClaimed"] = bc.get("c", 0)
            v["claimedPct"]    = bc.get("p", 0.0)
        else:
            v["bucketTotal"] = 0; v["bucketClaimed"] = 0; v["claimedPct"] = 0.0

    # v27 — if the admin has not yet released the new-batch villages for
    # viewing, drop them from the state entirely. They disappear from every
    # dashboard view (tehsil, village, camp director) and from the mirror.
    _settings_for_filter = load_settings()
    if not _settings_for_filter.get("show_new_batch_villages", False):
        villages = {k: v for k, v in villages.items() if not v.get("newBatch")}

    # Attach pending-entries count. Formula is
    #     Pending = max(0, PortalTarget − Generated − NotGenerated)
    # where Generated + NotGenerated come from the Google Sheet (0 if the
    # village isn't in the sheet or the sheet couldn't be fetched) and
    # PortalTarget is the per-village target already in this portal.
    # If the sheet only has a direct Pending column (no Total/Gen/NotGen),
    # we fall back to that figure as-is.
    #
    # First-bucket villages are special: they are the 40 villages with no
    # camp director (buckets already done). The sheet-pending column doesn't
    # apply to them, so we flag them and keep their numeric pending at 0 so
    # they don't inflate tehsil totals. The dashboard renders them as "1st Bucket".
    for key, v in villages.items():
        if v.get("firstBucket"):
            v["pending"] = 0
            v["pendingGenerated"] = 0
            v["pendingNotGenerated"] = 0
            v["pendingIsFirstBucket"] = True
            continue
        pd = pending_map.get(key, {})
        if isinstance(pd, dict):
            gen_sh    = pd.get("generated", 0)
            notgen_sh = pd.get("notgen", 0)
            if pd.get("has_direct"):
                v["pending"] = pd.get("direct_pending", 0)
            elif v["target"] > 0:
                v["pending"] = max(0, v["target"] - gen_sh - notgen_sh)
            else:
                v["pending"] = 0
            v["pendingGenerated"]    = gen_sh
            v["pendingNotGenerated"] = notgen_sh
        else:
            # Legacy shape — just a flat integer. Keep as-is.
            v["pending"] = int(pd or 0)
            v["pendingGenerated"] = 0
            v["pendingNotGenerated"] = 0
        v["pendingIsFirstBucket"] = False

    # Attach per-village datedCounts (incremental daily deltas, each positive int)
    daily = per_day_additions(per_date, sorted_dates)
    for d, data in daily.items():
        for vk, delta in data["by_village"].items():
            if vk in villages and delta > 0:
                villages[vk].setdefault("datedCounts", {})
                villages[vk]["datedCounts"][d] = {"issued": delta, "approved": 0}
    # Approvals per date — compute analogously
    for i, d in enumerate(sorted_dates):
        current = per_date[d]
        for key, rec in current.items():
            if key not in villages:
                continue
            if i == 0:
                a_delta = rec["approved"]
            else:
                prev = per_date[sorted_dates[i-1]]
                a_delta = rec["approved"] - prev.get(key, {}).get("approved", 0)
            if a_delta > 0:
                villages[key].setdefault("datedCounts", {})
                villages[key]["datedCounts"].setdefault(d, {"issued": 0, "approved": 0})
                villages[key]["datedCounts"][d]["approved"] = a_delta

    for v in villages.values():
        v.setdefault("datedCounts", {})

    # Group by canonical tehsil
    tehsils = {}
    for canon in TEHSIL_REFERENCE:
        tehsils[canon] = {
            "tehsil": canon, "target": 0, "issued": 0, "approved": 0,
            "issuedBaseline": 0, "approvedBaseline": 0, "pending": 0,
            "bucketTotal": 0, "bucketClaimed": 0,   # v38
            "villagesBucketed": 0, "bucketed": 0,
            "totalVillages": TEHSIL_REFERENCE[canon]["totalVillages"],
            "totalSurveyNos": TEHSIL_REFERENCE[canon]["totalSurveyNos"],
            "villages": [],
        }
    for key, v in villages.items():
        canon = canonical_tehsil(v["tehsil"]) or norm_name(v["tehsil"])
        if canon not in tehsils:
            tehsils[canon] = {
                "tehsil": v["tehsil"], "target": 0, "issued": 0, "approved": 0,
                "issuedBaseline": 0, "approvedBaseline": 0, "pending": 0,
                "bucketTotal": 0, "bucketClaimed": 0,
                "villagesBucketed": 0, "bucketed": 0,
                "totalVillages": 0, "totalSurveyNos": 0, "villages": [],
            }
        t = tehsils[canon]
        t["target"] += v["target"]
        t["issued"] += v["issued"]
        t["approved"] += v["approved"]
        t["issuedBaseline"] += v["issuedBaseline"]
        t["approvedBaseline"] += v["approvedBaseline"]
        t["pending"] += v.get("pending", 0)
        t["bucketTotal"]   += v.get("bucketTotal", 0)
        t["bucketClaimed"] += v.get("bucketClaimed", 0)
        if v["issued"] > 0:
            t["villagesBucketed"] += 1
        t["villages"].append(v)
    # v38 — tehsil-level claimed % (avoid div-by-zero)
    for t in tehsils.values():
        t["claimedPct"] = round(t["bucketClaimed"]/t["bucketTotal"]*100, 2) if t["bucketTotal"] > 0 else 0.0
    # Sort villages inside each tehsil by issue % desc
    for t in tehsils.values():
        t["villages"].sort(key=lambda v: (
            -1 * (v["issued"] / v["target"]) if v["target"] > 0 else -2
        ))
    tehsil_list = sorted(tehsils.values(), key=lambda t: -t["issued"])

    # Last 5 days district additions — most recent dates after baseline
    _baseline_date = effective_baseline_date()
    _baseline_label = effective_baseline_label()
    recent_dates = [d for d in sorted_dates if d > _baseline_date][-5:]
    last5 = [{"date": d, "total": daily[d]["total"]} for d in recent_dates]

    # Dates for range picker
    min_date = sorted_dates[0] if sorted_dates else _baseline_date
    max_date = sorted_dates[-1] if sorted_dates else _baseline_date

    return {
        "tehsils": tehsil_list,
        "last5": last5,
        "minDate": min_date,
        "maxDate": max_date,
        "baselineDate": _baseline_date,
        "baselineLabel": _baseline_label,
        "generated": datetime.utcnow().isoformat() + "Z",
        "snapshotDates": [d for d in sorted_dates if d > _baseline_date],
        "errors": errors,
        "pendingMeta": {
            "ok": bool(pending_map) and not _pending_cache.get("error"),
            "error": _pending_cache.get("error"),
            "rowsMatched": _pending_cache.get("rows_matched", 0),
            "columnsSeen": _pending_cache.get("columns_seen", []),
            "formula": _pending_cache.get("formula"),  # "total - generated - not_generated" or "direct"
            "totalDistrict": sum(t.get("pending", 0) for t in tehsil_list),
        },
        "settings": _effective_settings(),
        "pendingDisabled": not PENDING_SHEET_ENABLED,
        "newBatchStartLabel": _settings_for_filter.get("new_batch_start_label", NEW_BATCH_START_LABEL),
    }


def _effective_settings():
    """Return settings with pending-column flags force-off when the Google Sheet
    integration is disabled. Keeps saved admin preferences in the file untouched
    so flipping PENDING_SHEET_ENABLED back on restores whatever the admin had
    chosen before."""
    s = dict(load_settings())
    if not PENDING_SHEET_ENABLED:
        s["show_pending_entries"] = False
        s["show_pending_entries_tehsil"] = False
    return s


# =========================================================================
# Flask routes
# =========================================================================

app = Flask(__name__)
app.secret_key = os.environ.get("SECRET_KEY") or _secrets.token_hex(32)


# ---- Login / admin session ----------------------------------------------

def is_admin():
    return bool(session.get("admin"))

def admin_required(fn):
    @wraps(fn)
    def wrapper(*args, **kwargs):
        if not is_admin():
            return redirect(url_for("login", next=request.path))
        return fn(*args, **kwargs)
    return wrapper

@app.context_processor
def inject_admin_flag():
    return {"is_admin": is_admin()}

@app.route("/login", methods=["GET", "POST"])
def login():
    error = None
    pw = os.environ.get("ADMIN_PASSWORD", "")
    if request.method == "POST":
        if not pw:
            error = "ADMIN_PASSWORD is not set on the server. Set it in Render → Environment, then try again."
        elif request.form.get("password") == pw:
            session["admin"] = True
            session.permanent = False
            dest = request.args.get("next") or url_for("admin_home")
            return redirect(dest)
        else:
            error = "Incorrect password."
    return render_template("login.html", error=error)

@app.route("/logout")
def logout():
    session.pop("admin", None)
    return redirect(url_for("dashboard"))

@app.route("/admin")
@admin_required
def admin_home():
    _s = load_settings()
    return render_template("admin.html", settings=_s,
                           mirror_url=_mirror_pages_url(),
                           pending_disabled=not PENDING_SHEET_ENABLED,
                           new_batch_count=len(NEW_BATCH_VILLAGE_KEYS),
                           new_batch_label=_s.get("new_batch_start_label", NEW_BATCH_START_LABEL))


@app.route("/admin/toggle-pending", methods=["POST"])
@admin_required
def toggle_pending():
    s = load_settings()
    s["show_pending_entries"] = (request.form.get("show") == "yes")
    save_settings(s)
    if os.environ.get("GH_TOKEN") and os.environ.get("GH_REPO"):
        try:
            commit_to_github(SETTINGS_FILE, "data/portal_settings.json",
                             "admin: {} pending entries column (master)".format(
                                 "show" if s["show_pending_entries"] else "hide"))
        except Exception:
            pass
    _invalidate_dashboard_cache()
    return redirect(url_for("admin_home"))


@app.route("/admin/toggle-claimed-pct", methods=["POST"])
@admin_required
def toggle_claimed_pct():
    """v38 — show/hide the 'Claimed %' column (bucket claimed figures from the
    Buckets Un-Claimed Report xlsx). Kept off by default so admin can verify
    the data before exposing it to all viewers."""
    s = load_settings()
    s["show_claimed_pct"] = (request.form.get("show") == "yes")
    save_settings(s)
    if os.environ.get("GH_TOKEN") and os.environ.get("GH_REPO"):
        try:
            commit_to_github(SETTINGS_FILE, "data/portal_settings.json",
                             "admin: {} claimed %% column".format(
                                 "show" if s["show_claimed_pct"] else "hide"))
        except Exception:
            pass
    _publish_mirror_quietly()
    return redirect(url_for("admin_home"))


@app.route("/admin/publish-mirror", methods=["POST"])
@admin_required
def publish_mirror_route():
    """Manually (re)publish the static GitHub Pages mirror."""
    result = publish_mirror()
    # Stash a one-shot flash via query string so admin page can show feedback.
    flash_tag = "ok" if result["ok"] else "err"
    flash_msg = "mirror refreshed ({} bytes)".format(result["bytes"]) if result["ok"] \
                else "mirror build failed: {}".format(result["error"])
    return redirect(url_for("admin_home") + "?mirror=" + flash_tag + "&msg=" + flash_msg[:200])


def _publish_mirror_quietly():
    """Called after each admin write-path. Clears the dashboard in-memory
    cache first (so the next visitor gets fresh numbers) and then regenerates
    the mirror. Swallows failures — the write that triggered it has already
    succeeded; the mirror catches up next time."""
    _invalidate_dashboard_cache()
    try:
        publish_mirror()
    except Exception:
        pass


@app.route("/admin/toggle-new-batch", methods=["POST"])
@admin_required
def toggle_new_batch():
    """Show / hide the 24 new-batch villages on all dashboards.
    When hidden, they're removed from the state entirely — same as if they
    weren't in the portal yet."""
    s = load_settings()
    s["show_new_batch_villages"] = (request.form.get("show") == "yes")
    save_settings(s)
    if os.environ.get("GH_TOKEN") and os.environ.get("GH_REPO"):
        try:
            commit_to_github(SETTINGS_FILE, "data/portal_settings.json",
                             "admin: {} new-batch villages".format(
                                 "show" if s["show_new_batch_villages"] else "hide"))
        except Exception:
            pass
    # Mirror reflects the dashboard content, so refresh it on this change.
    _publish_mirror_quietly()
    return redirect(url_for("admin_home"))


@app.route("/admin/new-batch-date", methods=["POST"])
@admin_required
def set_new_batch_date():
    """Update the 'Started <date>' label shown on the new-batch villages' badge.
    Admin types a short label (dd-mm-yyyy, '20 Oct', '20 Oct 2026', etc.) —
    whatever they enter is used as-is in the badge."""
    raw = (request.form.get("label") or "").strip()
    # Accept any short free-text label; cap length to prevent silly values.
    if not raw:
        return redirect(url_for("admin_home"))
    label = raw[:40]
    # If it looks like YYYY-MM-DD or dd-mm-yyyy, pretty-print it as "20 Oct 2026".
    import re as _re
    m = _re.match(r"^(\d{4})-(\d{2})-(\d{2})$", label)
    if m:
        y, mo, d = int(m.group(1)), int(m.group(2)), int(m.group(3))
    else:
        m = _re.match(r"^(\d{1,2})[./-](\d{1,2})[./-](\d{4})$", label)
        if m:
            d, mo, y = int(m.group(1)), int(m.group(2)), int(m.group(3))
        else:
            d = mo = y = None
    if d and mo and y and 1 <= mo <= 12 and 1 <= d <= 31:
        months = ["Jan","Feb","Mar","Apr","May","Jun","Jul","Aug","Sep","Oct","Nov","Dec"]
        label = "{} {} {}".format(d, months[mo-1], y)
    s = load_settings()
    s["new_batch_start_label"] = label
    save_settings(s)
    if os.environ.get("GH_TOKEN") and os.environ.get("GH_REPO"):
        try:
            commit_to_github(SETTINGS_FILE, "data/portal_settings.json",
                             "admin: new-batch start label = {}".format(label))
        except Exception:
            pass
    _publish_mirror_quietly()
    return redirect(url_for("admin_home"))


@app.route("/admin/toggle-pending-tehsil", methods=["POST"])
@admin_required
def toggle_pending_tehsil():
    s = load_settings()
    s["show_pending_entries_tehsil"] = (request.form.get("show") == "yes")
    save_settings(s)
    if os.environ.get("GH_TOKEN") and os.environ.get("GH_REPO"):
        try:
            commit_to_github(SETTINGS_FILE, "data/portal_settings.json",
                             "admin: {} pending column on tehsil views".format(
                                 "show" if s["show_pending_entries_tehsil"] else "hide"))
        except Exception:
            pass
    _invalidate_dashboard_cache()
    return redirect(url_for("admin_home"))


# ---- Reconciliation (admin) ---------------------------------------------
# One row per PORTAL VILLAGE (the authoritative set), grouped by tehsil, with
# a dropdown of SHEET-SIDE village names (within that tehsil) picking which
# sheet row feeds this portal village. Handles sheets where the same portal
# village appears under two different spellings.

@app.route("/admin/reconciliation", methods=["GET", "POST"])
@admin_required
def reconciliation():
    # If the Google Sheet integration is turned off entirely, there's nothing
    # to reconcile — render a disabled notice instead of hitting the sheet.
    if not PENDING_SHEET_ENABLED:
        return render_template("reconciliation.html",
                               tehsil_rows=[], unused_sheet_rows=[],
                               fetch_error=None, formula=None,
                               columns_seen=[], rows_matched=0,
                               sheet_row_total=0, error=None, saved=False,
                               pending_disabled=True)

    error = None
    saved = False

    if request.method == "POST":
        # Each portal village posts "map::<portal_norm_key>" = "<sheet_village_norm>"
        # Blank value → no override (fall back to exact / alias auto-match).
        # Special "__NONE__" → explicitly no sheet row (don't pull data).
        new_mappings = {}
        for key, val in request.form.items():
            if not key.startswith("map::"):
                continue
            portal_key = key[len("map::"):]
            val = (val or "").strip()
            if val == "":
                continue
            new_mappings[portal_key] = val
        save_village_mappings(new_mappings)
        if os.environ.get("GH_TOKEN") and os.environ.get("GH_REPO"):
            try:
                commit_to_github(VILLAGE_MAPPING_FILE, "data/village_mappings.json",
                                 "admin: update portal→sheet village mappings")
                saved = True
            except Exception as e:
                error = "Saved locally but GitHub push failed: {}".format(e)
        else:
            saved = True
        # Blow the pending cache so the next fetch re-resolves with the new overrides.
        _pending_cache.update({"ts": 0, "map": {}, "sheet_rows": [], "sheet_by_tehsil": {}})
        _invalidate_dashboard_cache()

    # Force a fresh fetch so admin always sees the latest sheet.
    pending_map = fetch_pending_entries(force=True)
    sheet_by_tehsil = _pending_cache.get("sheet_by_tehsil") or {}
    sheet_rows      = _pending_cache.get("sheet_rows") or []
    fetch_error     = _pending_cache.get("error")
    formula         = _pending_cache.get("formula")

    # Per-portal-village target lookup (from Set Targets).
    targets = {norm_key(t, v): tg for t, v, tg in effective_targets()}

    overrides = load_village_mappings()
    portal_keys = _all_portal_keys_with_display()
    canon_tehsils = sorted(set(TEHSIL_REFERENCE.keys()) | set(p["canon_tehsil"] for p in portal_keys.values()))

    # Sheet-village options available for each tehsil (dropdown values)
    options_by_tehsil = {}
    for t, bucket in sheet_by_tehsil.items():
        opts = []
        for sv_norm, data in bucket.items():
            label = data["sheet_village"]
            if data.get("dup_count", 1) > 1:
                label += " ({}x)".format(data["dup_count"])
            opts.append({"norm": sv_norm, "display": label,
                         "generated": data["generated"], "notgen": data["notgen"],
                         "total": data["total"]})
        opts.sort(key=lambda o: o["display"].upper())
        options_by_tehsil[t] = opts

    # Group portal villages by tehsil
    groups = {t: [] for t in canon_tehsils}
    for pkey, pinfo in portal_keys.items():
        canon_t = pinfo["canon_tehsil"]
        portal_v_norm = pinfo["portal_village_norm"]
        target = targets.get(pkey, 0)
        pdata  = pending_map.get(pkey)

        # What's currently selected in the dropdown?
        override = overrides.get(pkey)
        if override == "__NONE__":
            current_sel = "__NONE__"
        elif override:
            current_sel = override
        elif pdata is not None:
            current_sel = norm_name(pdata.get("sheet_village", ""))
        else:
            current_sel = ""  # auto, nothing matched

        # Compute figures
        gen    = pdata["generated"] if pdata else 0
        notgen = pdata["notgen"]    if pdata else 0
        if pdata and pdata.get("has_direct"):
            pending = pdata.get("direct_pending", 0)
        elif target > 0:
            pending = max(0, target - gen - notgen)
        else:
            pending = 0

        source = pdata.get("source") if pdata else None  # 'manual' / 'exact' / 'alias' / None

        row = {
            "portal_key": pkey,
            "canon_tehsil": canon_t,
            "tehsil_display": pretty_tehsil(canon_t),
            "portal_village": pinfo["village_display"],
            "portal_village_norm": portal_v_norm,
            "sheet_village": pdata.get("sheet_village", "") if pdata else "",
            "target": target,
            "generated": gen,
            "notgen": notgen,
            "pending": pending,
            "has_sheet_row": pdata is not None,
            "source": source,
            "has_override": pkey in overrides,
            "current_sel": current_sel,
            "options": options_by_tehsil.get(canon_t, []),
        }
        groups.setdefault(canon_t, []).append(row)

    # Sort each tehsil's villages alphabetically by portal spelling
    for t in groups:
        groups[t].sort(key=lambda r: (r["portal_village"] or "").upper())

    # Tehsil-level totals
    tehsil_rows = []
    for t in canon_tehsils:
        rows_in_t = groups.get(t, [])
        if not rows_in_t:
            continue
        tehsil_rows.append({
            "tehsil": t,
            "display": pretty_tehsil(t),
            "rows": rows_in_t,
            "total_target":  sum(r["target"]    for r in rows_in_t),
            "total_gen":     sum(r["generated"] for r in rows_in_t),
            "total_notgen":  sum(r["notgen"]    for r in rows_in_t),
            "total_pending": sum(r["pending"]   for r in rows_in_t),
            "row_count": len(rows_in_t),
            "no_sheet_count": sum(1 for r in rows_in_t if not r["has_sheet_row"]),
        })

    # Sheet rows NOT consumed by any portal village (orphans the admin can't currently see)
    consumed_sheet_tuples = set()
    for pkey, pdata in pending_map.items():
        sv = pdata.get("sheet_village", "")
        canon_t = pkey.split("||", 1)[0] if "||" in pkey else ""
        consumed_sheet_tuples.add((canon_t, norm_name(sv)))

    unused_sheet_rows = []
    for r in sheet_rows:
        canon_t = r.get("canon_tehsil", "")
        sv_norm = r.get("sheet_village_norm", "")
        if (canon_t, sv_norm) in consumed_sheet_tuples:
            continue
        unused_sheet_rows.append({
            "sheet_tehsil": r.get("sheet_tehsil", ""),
            "canon_tehsil": canon_t,
            "sheet_village": r.get("sheet_village", ""),
            "generated": r.get("generated", 0),
            "notgen": r.get("notgen", 0),
            "total": r.get("total", 0),
        })
    unused_sheet_rows.sort(key=lambda r: (r["sheet_tehsil"].upper(), r["sheet_village"].upper()))

    return render_template("reconciliation.html",
                           tehsil_rows=tehsil_rows,
                           unused_sheet_rows=unused_sheet_rows,
                           fetch_error=fetch_error,
                           formula=formula,
                           columns_seen=_pending_cache.get("columns_seen", []),
                           rows_matched=_pending_cache.get("rows_matched", 0),
                           sheet_row_total=len(sheet_rows),
                           error=error, saved=saved)


# ---- CSV Village Reconciliation (admin) ---------------------------------
# Surfaces every village that showed up in an uploaded AGRISTACK CSV but
# didn't resolve to a known portal village (built-in or admin-added). Admin
# picks the matching portal village from a dropdown; mapping persists to
# data/csv_village_aliases.json and future uploads merge into the right row.

def _portal_villages_in_tehsil(canon_t):
    """Return a sorted list of {norm, display} for the portal's known
    villages inside this tehsil (DEFAULT_TARGETS + overrides + CAMP_DIRECTORS_59)."""
    seen = {}
    def _add(disp):
        n = norm_name(disp)
        n = VILLAGE_ALIAS.get(n, n)
        seen.setdefault(n, disp)
    for t, v, _tg in effective_targets():
        if (canonical_tehsil(t) or norm_name(t)) == canon_t:
            _add(v)
    for k, cd in effective_camp_directors().items():
        if k.split("||", 1)[0] == canon_t:
            _add(cd.get("v", ""))
    rows = [{"norm": vn, "display": disp} for vn, disp in seen.items()]
    rows.sort(key=lambda r: r["display"].upper())
    return rows


@app.route("/admin/csv-reconciliation", methods=["GET", "POST"])
@admin_required
def csv_reconciliation():
    error = None
    saved = False

    if request.method == "POST":
        # v34.3 — START from the existing aliases, not from empty. The
        # reconciliation page only lists UNMATCHED villages, so previously
        # merged ones aren't posted back in the form. If we built the dict
        # from scratch each time, every save after the first would wipe out
        # all older merges. We now overlay only the currently-displayed rows.
        new_aliases = dict(_load_csv_village_aliases())
        for key, val in request.form.items():
            if not key.startswith("map::"):
                continue
            merge_key = key[len("map::"):]  # "TEHSIL||CSV_VILLAGE_NORM"
            val = (val or "").strip()
            if val:
                new_aliases[merge_key] = val
            else:
                # Explicit "leave unmatched" on a currently-displayed row —
                # if an alias happened to exist for it (shouldn't, since merged
                # rows don't appear), drop it.
                new_aliases.pop(merge_key, None)
        _save_csv_village_aliases(new_aliases)
        if os.environ.get("GH_TOKEN") and os.environ.get("GH_REPO"):
            try:
                commit_to_github(CSV_ALIAS_FILE, "data/csv_village_aliases.json",
                                 "admin: update CSV village aliases ({} merges)".format(len(new_aliases)))
                saved = True
            except Exception as e:
                error = "Saved locally but GitHub push failed: {}".format(e)
        else:
            saved = True
        _invalidate_dashboard_cache()
        _publish_mirror_quietly()

    # Build the set of CSV villages that currently don't map to a portal village.
    # We need to look at the RAW CSV names, so we re-parse snapshots and index
    # by (canon_tehsil, raw_norm_village) — then check whether that raw name
    # (after existing aliases) resolves to a known portal norm_key.
    portal_known = set()
    for t, v, _tg in effective_targets():
        portal_known.add(norm_key(t, v))
    for k in effective_camp_directors().keys():
        portal_known.add(k)
    # Also treat NEW_BATCH_VILLAGE_KEYS as portal-known
    portal_known |= set(NEW_BATCH_VILLAGE_KEYS)

    existing_aliases = _load_csv_village_aliases()

    # Collect raw (tehsil, village_display, village_norm_raw) tuples from each snapshot,
    # along with aggregate totals so admin can see what's at stake.
    raw_rows = {}  # merge_key -> {canon_t, csv_village, issued, approved}
    for date, path in discover_snapshots():
        try:
            counts = parse_snapshot_csv(path)
        except Exception:
            continue
        for key, rec in counts.items():
            # key already has aliases applied; we need to reconstruct the raw key
            # as the CSV spelled it, so re-normalize here.
            canon_t = canonical_tehsil(rec["tehsil"]) or norm_name(rec["tehsil"])
            raw_v_norm = norm_name(rec["village"])
            raw_v_norm = VILLAGE_ALIAS.get(raw_v_norm, raw_v_norm)
            merge_key = canon_t + "||" + raw_v_norm
            portal_key = key  # norm_key already applied, including CSV aliases

            # If this CSV spelling already resolves to a known portal village
            # (either via VILLAGE_ALIAS, admin alias, or because it IS one of them),
            # skip — nothing to reconcile.
            if portal_key in portal_known:
                continue

            # Collect it (may appear in multiple snapshots — take the max to avoid
            # double-counting as snapshots are cumulative)
            prev = raw_rows.get(merge_key)
            if prev is None or rec["issued"] > prev["issued"]:
                raw_rows[merge_key] = {
                    "canon_tehsil": canon_t,
                    "csv_village": rec["village"],
                    "csv_village_norm": raw_v_norm,
                    "issued": rec["issued"],
                    "approved": rec["approved"],
                }

    # Group by tehsil for display
    canon_tehsils = sorted(TEHSIL_REFERENCE.keys())
    groups = {t: [] for t in canon_tehsils}
    orphans = []
    for merge_key, info in raw_rows.items():
        canon_t = info["canon_tehsil"]
        current_sel = existing_aliases.get(merge_key, "")
        options = _portal_villages_in_tehsil(canon_t)
        row = {
            "merge_key":    merge_key,
            "canon_tehsil": canon_t,
            "csv_village":  info["csv_village"],
            "csv_village_norm": info["csv_village_norm"],
            "issued":       info["issued"],
            "approved":     info["approved"],
            "current_sel":  current_sel,
            "options":      options,
            "has_alias":    merge_key in existing_aliases,
        }
        if canon_t in groups:
            groups[canon_t].append(row)
        else:
            orphans.append(row)
    for t in groups:
        groups[t].sort(key=lambda r: r["csv_village"].upper())
    orphans.sort(key=lambda r: r["csv_village"].upper())

    tehsil_rows = []
    for t in canon_tehsils:
        rows_in_t = groups.get(t, [])
        if not rows_in_t:
            continue
        tehsil_rows.append({
            "tehsil": t,
            "display": pretty_tehsil(t),
            "rows": rows_in_t,
            "row_count": len(rows_in_t),
            "total_issued": sum(r["issued"] for r in rows_in_t),
        })

    return render_template("csv_reconciliation.html",
                           tehsil_rows=tehsil_rows,
                           orphans=orphans,
                           total_unmatched=sum(len(groups[t]) for t in groups) + len(orphans),
                           existing_count=len(existing_aliases),
                           error=error, saved=saved)


# ---- Camp Director Reconciliation (admin) -------------------------------
# Reshuffle-oriented view of all camp-director assignments. Each village has
# a dropdown of the current CD roster (which prefills name + phone), plus an
# "+ Add new director" option for brand new names. Mostly used when the
# district reshuffles who manages which villages.

def _cd_norm_name(name):
    """Case-insensitive, punctuation-stripped identity for a camp director.
    Multiple villages sharing one director must have the same normalized name
    so the group key for the dashboard CD-view matches up."""
    s = (name or "").upper()
    s = re.sub(r"[^A-Z0-9\s]", " ", s)
    return re.sub(r"\s+", " ", s).strip()

def _current_cd_roster():
    """Return the unique list of camp directors currently assigned anywhere,
    deduped by normalized name. Each entry: {norm, name, phone, village_count}.
    Includes NA-placeholders so admin can see which villages still have no CD."""
    merged = {k: dict(v) for k, v in CAMP_DIRECTORS_59.items()}
    for k, v in load_cd_overrides().items():
        merged[k] = v
    roster = {}
    for k, cd in merged.items():
        name = (cd.get("n") or "").strip()
        if not name or name.upper() in ("NA", "N/A", "NOT AVAILABLE"):
            continue
        norm = _cd_norm_name(name)
        if norm not in roster:
            roster[norm] = {"norm": norm, "name": name, "phone": cd.get("p", ""), "village_count": 0, "villages": []}
        roster[norm]["village_count"] += 1
        roster[norm]["villages"].append({"tehsil": cd.get("t",""), "village": cd.get("v",""), "key": k})
    rows = sorted(roster.values(), key=lambda r: r["name"].upper())
    # Prefer a filled phone over an empty one when the same director was logged
    # with and without a number across villages
    for r in rows:
        phones = [v.get("phone") for k, v in roster.items() if k == r["norm"]]
        if not r["phone"]:
            for mk, mv in merged.items():
                if _cd_norm_name(mv.get("n","")) == r["norm"] and mv.get("p"):
                    r["phone"] = mv["p"]
                    break
    return rows


@app.route("/admin/cd-reconciliation", methods=["GET", "POST"])
@admin_required
def cd_reconciliation():
    error = None
    saved = False

    if request.method == "POST":
        # Build the new overrides from the form.
        # Each village posts:
        #   assign::<norm_key>  = norm of chosen existing CD  OR  "__NEW__"  OR  "__UNASSIGN__"  OR  ""
        #   newname::<norm_key> + newphone::<norm_key>        (when "__NEW__")
        roster = _current_cd_roster()
        roster_by_norm = {r["norm"]: r for r in roster}

        new_overrides = {}
        current_overrides = load_cd_overrides()

        # Walk every village that has a village key in the form
        for form_key, val in request.form.items():
            if not form_key.startswith("assign::"):
                continue
            vk = form_key[len("assign::"):]
            choice = (val or "").strip()
            # Determine the display tehsil/village — prefer baked-in / existing override; fall back to key parts
            tehsil = village = ""
            if vk in CAMP_DIRECTORS_59:
                tehsil = CAMP_DIRECTORS_59[vk].get("t","")
                village = CAMP_DIRECTORS_59[vk].get("v","")
            elif vk in current_overrides:
                tehsil = current_overrides[vk].get("t","")
                village = current_overrides[vk].get("v","")
            else:
                parts = vk.split("||", 1)
                if len(parts) == 2:
                    tehsil, village = parts[0], parts[1].title()
            if choice == "" or choice == "__NOCHANGE__":
                # Keep whatever is already in place: if an override exists, carry it over;
                # otherwise the baked-in default stays effective (no override needed).
                if vk in current_overrides:
                    new_overrides[vk] = current_overrides[vk]
                continue
            if choice == "__UNASSIGN__":
                new_overrides[vk] = {"n": "NA", "p": "", "t": tehsil, "v": village}
                continue
            if choice == "__NEW__":
                name = (request.form.get("newname::" + vk) or "").strip()
                phone = (request.form.get("newphone::" + vk) or "").strip()
                if not name:
                    continue
                new_overrides[vk] = {"n": name, "p": phone, "t": tehsil, "v": village}
                continue
            # Existing CD selected by their normalized name
            picked = roster_by_norm.get(choice)
            if picked:
                new_overrides[vk] = {"n": picked["name"], "p": picked["phone"], "t": tehsil, "v": village}

        os.makedirs(DATA_DIR, exist_ok=True)
        with open(CD_OVERRIDE_FILE, "w", encoding="utf-8") as f:
            json.dump(new_overrides, f, indent=2, sort_keys=True)
        if os.environ.get("GH_TOKEN") and os.environ.get("GH_REPO"):
            try:
                commit_to_github(CD_OVERRIDE_FILE, "data/camp_directors.json",
                                 "admin: reshuffle camp directors ({} assignments)".format(len(new_overrides)))
                saved = True
            except Exception as e:
                error = "Saved locally but GitHub push failed: {}".format(e)
        else:
            saved = True
        _invalidate_dashboard_cache()
        _publish_mirror_quietly()

    # Build the display: EVERY non-first-bucket village the portal knows about,
    # whether it currently has a camp director or not. First-bucket villages
    # (the 40 "already-done" ones) don't need CDs so they're excluded.
    merged = {k: dict(v) for k, v in CAMP_DIRECTORS_59.items()}
    for k, v in load_cd_overrides().items():
        merged[k] = v
    roster = _current_cd_roster()

    # Universe of villages that COULD have a camp director — ALL 124 portal
    # villages, including first-bucket ones. Dashboard CD views automatically
    # pick up any village with a CD assignment, so assigning a director here
    # moves that village into CD views; leaving it unassigned keeps it only
    # on the tehsil view.
    universe = {}  # norm_key -> (display_tehsil, display_village, is_first_bucket)
    for t, v, _tg in effective_targets():
        universe[norm_key(t, v)] = (t, v, is_first_bucket(v))
    for vk, cd in merged.items():
        if vk not in universe:
            universe[vk] = (cd.get("t",""), cd.get("v",""), is_first_bucket(cd.get("v","")))

    canon_tehsils = sorted(TEHSIL_REFERENCE.keys())
    groups = {t: [] for t in canon_tehsils}
    for vk, (disp_t, disp_v, is_fb) in universe.items():
        canon_t = (canonical_tehsil(disp_t) or norm_name(disp_t)).upper()
        cd = merged.get(vk, {})
        name = (cd.get("n") or "").strip()
        is_unassigned = (not name) or name.upper() in ("NA", "N/A", "NOT AVAILABLE")
        row = {
            "key": vk,
            "tehsil": disp_t,
            "village": disp_v,
            "current_name": "" if is_unassigned else name,
            "current_phone": "" if is_unassigned else cd.get("p",""),
            "current_norm": "" if is_unassigned else _cd_norm_name(name),
            "is_unassigned": is_unassigned,
            "is_first_bucket": is_fb,
        }
        groups.setdefault(canon_t, []).append(row)
    # Within each tehsil: unassigned villages at TOP so admin notices them first,
    # then alphabetical by village name.
    for t in groups:
        groups[t].sort(key=lambda r: (0 if r["is_unassigned"] else 1, (r["village"] or "").upper()))

    tehsil_rows = []
    for t in canon_tehsils:
        rows_in_t = groups.get(t, [])
        if not rows_in_t:
            continue
        tehsil_rows.append({
            "tehsil": t,
            "display": pretty_tehsil(t),
            "rows": rows_in_t,
            "row_count": len(rows_in_t),
            "unassigned_count": sum(1 for r in rows_in_t if r["is_unassigned"]),
        })

    return render_template("cd_reconciliation.html",
                           tehsil_rows=tehsil_rows,
                           roster=roster,
                           total_villages=sum(g["row_count"] for g in tehsil_rows),
                           total_unassigned=sum(g["unassigned_count"] for g in tehsil_rows),
                           total_directors=len(roster),
                           error=error, saved=saved)


# ---- Dashboard (public) --------------------------------------------------

@app.route("/")
def dashboard():
    state = build_nested_structure()
    return render_template("dashboard.html", state=state)

@app.route("/health")
def health():
    return jsonify({"ok": True, "ts": datetime.utcnow().isoformat() + "Z"})


# ---- Upload (admin) ------------------------------------------------------

def _parse_date_input(raw):
    """Accept 04-10-2026, 04.10.2026, 04/10/2026, 2026-10-04. Returns YYYY-MM-DD or None."""
    raw = (raw or "").strip()
    m = re.match(r"^(\d{4})-(\d{2})-(\d{2})$", raw)
    if m:
        return raw
    m = re.match(r"^(\d{2})[./-](\d{2})[./-](\d{4})$", raw)
    if m:
        return "{}-{}-{}".format(m.group(3), m.group(2), m.group(1))
    return None

@app.route("/upload", methods=["GET", "POST"])
@admin_required
def upload():
    error = None
    saved = None
    replaced_date = None
    baseline_date = effective_baseline_date()
    if request.method == "POST":
        date = _parse_date_input(request.form.get("date", ""))
        if not date or date <= baseline_date:
            error = ("Date must be in dd-mm-yyyy and after {} (the latest closed-month "
                     "baseline). Pre-baseline months go through the Monthly Baselines "
                     "admin page, not here.").format(baseline_date)
        else:
            out_path = os.path.join(DATA_DIR, date + ".csv")
            already_exists = os.path.exists(out_path)
            if already_exists and request.form.get("confirm_overwrite") != "yes":
                error = ("A snapshot for {} already exists. Tick 'Yes, replace it' and "
                         "resubmit to confirm the overwrite.").format(date)
            else:
                f = request.files.get("csv")
                if not f or not f.filename:
                    error = "Pick a CSV file."
                else:
                    os.makedirs(DATA_DIR, exist_ok=True)
                    f.save(out_path)
                    try:
                        parse_snapshot_csv(out_path)
                    except Exception as e:
                        os.remove(out_path)
                        error = "That CSV didn't parse: {}".format(e)
                    else:
                        saved = date + ".csv"
                        if already_exists:
                            replaced_date = date
                        if os.environ.get("GH_TOKEN") and os.environ.get("GH_REPO"):
                            try:
                                verb = "replace" if already_exists else "add"
                                commit_to_github(out_path, "data/" + date + ".csv",
                                                 "data: {} snapshot for {}".format(verb, date))
                                saved += " (committed to GitHub)"
                            except Exception as e:
                                error = "Saved locally but GitHub push failed: {}".format(e)
                        try:
                            _snapshot_parse_cache.pop(out_path, None)
                        except Exception:
                            pass
                        _invalidate_dashboard_cache()
                        _publish_mirror_quietly()
    existing = [d for d, _ in discover_snapshots()]
    return render_template("upload.html",
                           baseline_date=baseline_date,
                           baseline_label=effective_baseline_label(),
                           existing_dates=existing,
                           replaced_date=replaced_date,
                           error=error, saved=saved)


# ---- Monthly Baselines (admin) ------------------------------------------
# v37 — admin page to upload one CSV per completed month, and to close the
# current month (freezing the latest daily snapshot into the next baseline).

def _slots_to_show():
    """Build the list of month slots to show in the admin UI. Starts at Aug
    2026 and runs through the month BEFORE the current month (the current
    month is managed via daily snapshots, not a baseline, until it's closed).
    Adds extra rows automatically once baselines exist for later months, so
    nothing needs a code change each month."""
    base_start = datetime(2026, 8, 1)
    now = datetime.utcnow()
    end = datetime(now.year, now.month, 1)  # exclusive — don't show current month
    # also extend to cover any existing baseline files, in case we're late
    files = list_month_baseline_files()
    if files:
        latest_ym = files[-1][0]
        y, m = latest_ym.split("-"); y = int(y); m = int(m)
        if m == 12: tail = datetime(y+1, 1, 1)
        else:       tail = datetime(y, m+1, 1)
        if tail > end:
            end = tail
    slots = []
    cur = base_start
    while cur < end:
        slots.append(cur.strftime("%Y-%m"))
        if cur.month == 12:
            cur = datetime(cur.year+1, 1, 1)
        else:
            cur = datetime(cur.year, cur.month+1, 1)
    return slots

@app.route("/admin/month-baselines", methods=["GET", "POST"])
@admin_required
def admin_month_baselines():
    error = None
    saved = None
    os.makedirs(MONTH_BASELINES_DIR, exist_ok=True)

    if request.method == "POST":
        action = request.form.get("action", "")

        if action == "upload":
            ym = (request.form.get("month") or "").strip()
            if not re.match(r"^\d{4}-\d{2}$", ym):
                error = "Pick a month."
            else:
                f = request.files.get("csv")
                if not f or not f.filename:
                    error = "Pick a CSV file for {}.".format(ym)
                else:
                    out_path = os.path.join(MONTH_BASELINES_DIR, ym + ".csv")
                    f.save(out_path)
                    try:
                        parse_snapshot_csv(out_path)
                    except Exception as e:
                        os.remove(out_path)
                        error = "That CSV didn't parse: {}".format(e)
                    else:
                        saved = "Saved {} baseline ({}).".format(_month_label(ym), ym + ".csv")
                        if os.environ.get("GH_TOKEN") and os.environ.get("GH_REPO"):
                            try:
                                commit_to_github(out_path,
                                                 "data/baselines/" + ym + ".csv",
                                                 "data: set month baseline for {}".format(ym))
                                saved += " Committed to GitHub."
                            except Exception as e:
                                error = "Saved locally but GitHub push failed: {}".format(e)
                        try: _snapshot_parse_cache.pop(out_path, None)
                        except Exception: pass
                        _invalidate_dashboard_cache()
                        _publish_mirror_quietly()

        elif action == "delete":
            ym = (request.form.get("month") or "").strip()
            if not re.match(r"^\d{4}-\d{2}$", ym):
                error = "Bad month."
            else:
                out_path = os.path.join(MONTH_BASELINES_DIR, ym + ".csv")
                if os.path.exists(out_path):
                    try: os.remove(out_path)
                    except OSError as e: error = "Could not delete: {}".format(e)
                if not error:
                    if os.environ.get("GH_TOKEN") and os.environ.get("GH_REPO"):
                        # GitHub simple PUT can't DELETE — write an empty placeholder,
                        # then the file is ignored by _MONTH_FILE_RE on next load
                        # (actually it still matches; we overwrite with a header
                        # row only so parse yields nothing and sums contribute 0).
                        try:
                            tmp = out_path + ".empty"
                            with open(tmp, "w", encoding="utf-8") as tf:
                                tf.write("districtName,subDistrictName,villageName,approvalStatus\n")
                            commit_to_github(tmp, "data/baselines/" + ym + ".csv",
                                             "data: clear month baseline for {}".format(ym))
                            os.remove(tmp)
                        except Exception as e:
                            error = "Deleted locally but GitHub clear failed: {}".format(e)
                    saved = "Cleared {} baseline.".format(_month_label(ym))
                    try: _snapshot_parse_cache.pop(out_path, None)
                    except Exception: pass
                    _invalidate_dashboard_cache()
                    _publish_mirror_quietly()

        elif action == "close_month":
            # Take the latest daily snapshot and promote it into the next
            # baseline slot. Uses CURRENT MONTH's last snapshot.
            snaps = discover_snapshots()
            if not snaps:
                error = ("No daily snapshots to close. Upload at least one daily CSV "
                         "for the current month first.")
            else:
                latest_date, latest_path = snaps[-1]
                # latest_date is YYYY-MM-DD; month slug = YYYY-MM
                ym = latest_date[:7]
                out_path = os.path.join(MONTH_BASELINES_DIR, ym + ".csv")
                try:
                    with open(latest_path, "rb") as src:
                        with open(out_path, "wb") as dst:
                            dst.write(src.read())
                    parse_snapshot_csv(out_path)
                except Exception as e:
                    try: os.remove(out_path)
                    except OSError: pass
                    error = "Could not promote snapshot: {}".format(e)
                else:
                    saved = ("Closed {}. Latest daily snapshot ({}) is now the baseline "
                             "for that month.").format(_month_label(ym), latest_date)
                    if os.environ.get("GH_TOKEN") and os.environ.get("GH_REPO"):
                        try:
                            commit_to_github(out_path,
                                             "data/baselines/" + ym + ".csv",
                                             "data: close month {} (baseline from {})".format(ym, latest_date))
                            saved += " Committed to GitHub."
                        except Exception as e:
                            error = "Saved locally but GitHub push failed: {}".format(e)
                    try: _snapshot_parse_cache.pop(out_path, None)
                    except Exception: pass
                    _invalidate_dashboard_cache()
                    _publish_mirror_quietly()

    # Build display state
    _, months_meta = load_month_baselines()
    uploaded = {m["month"]: m for m in months_meta}
    rows = []
    for ym in _slots_to_show():
        if ym in uploaded:
            m = uploaded[ym]
            rows.append({
                "month":    ym,
                "label":    m["label"],
                "end":      m["end"],
                "uploaded": True,
                "issued":   m["issued"],
                "approved": m["approved"],
                "villages": m["villages"],
                "error":    m.get("error"),
            })
        else:
            rows.append({
                "month":    ym,
                "label":    _month_label(ym),
                "end":      _month_end_date(ym),
                "uploaded": False,
                "issued":   0, "approved": 0, "villages": 0, "error": None,
            })
    # Any baselines beyond the generated slots (e.g. future months) — show them too
    for m in months_meta:
        if m["month"] not in [r["month"] for r in rows]:
            rows.append({
                "month": m["month"], "label": m["label"], "end": m["end"],
                "uploaded": True, "issued": m["issued"], "approved": m["approved"],
                "villages": m["villages"], "error": m.get("error"),
            })

    # Totals
    totals = {
        "issued":   sum(r["issued"]   for r in rows if r["uploaded"]),
        "approved": sum(r["approved"] for r in rows if r["uploaded"]),
        "months":   sum(1 for r in rows if r["uploaded"]),
    }

    # Current-month info (for the "close month" section)
    snaps = discover_snapshots()
    current_month_info = None
    if snaps:
        latest_date, _ = snaps[-1]
        current_month_info = {
            "latest_date": latest_date,
            "ym": latest_date[:7],
            "label": _month_label(latest_date[:7]),
            "count": len(snaps),
        }

    return render_template("month_baselines.html",
                           rows=rows,
                           totals=totals,
                           current_month=current_month_info,
                           baseline_date=effective_baseline_date(),
                           baseline_label=effective_baseline_label(),
                           error=error, saved=saved)


# ---- Edit targets (admin) ------------------------------------------------

@app.route("/admin/targets", methods=["GET", "POST"])
@admin_required
def edit_targets():
    error = None
    saved = False
    if request.method == "POST":
        new_overrides = {}
        # 1) Existing-row edits: fields named "target::<norm_key>"
        for key, val in request.form.items():
            if not key.startswith("target::"):
                continue
            vk = key[len("target::"):]
            try:
                n = int(val or 0)
            except ValueError:
                continue
            if n < 0:
                continue
            new_overrides[vk] = n
        # 2) "Unknown" villages (from CSVs) that admin assigned targets to.
        for key, val in request.form.items():
            if not key.startswith("unknown_target::"):
                continue
            vk = key[len("unknown_target::"):]
            v = (val or "").strip()
            if not v:
                continue
            try:
                n = int(v)
                if n >= 0:
                    new_overrides[vk] = n
            except ValueError:
                continue
        # 3) Blank "add new village" row at the very bottom.
        nt = (request.form.get("new_tehsil") or "").strip()
        nv = (request.form.get("new_village") or "").strip()
        nvt = (request.form.get("new_target") or "").strip()
        if nt and nv:
            try:
                ntg = int(nvt or 0)
                if ntg >= 0:
                    new_overrides[norm_key(nt, nv)] = ntg
            except ValueError:
                error = "New village target must be a number."
        # Write to disk + commit
        os.makedirs(DATA_DIR, exist_ok=True)
        with open(TARGETS_OVERRIDE_FILE, "w", encoding="utf-8") as f:
            json.dump(new_overrides, f, indent=2, sort_keys=True)
        if os.environ.get("GH_TOKEN") and os.environ.get("GH_REPO"):
            try:
                commit_to_github(TARGETS_OVERRIDE_FILE, "data/targets.json",
                                 "admin: update village targets")
                saved = True
            except Exception as e:
                error = "Saved locally but GitHub push failed: {}".format(e)
        else:
            saved = True
        if saved:
            _publish_mirror_quietly()
    # Build row list for display: defaults + any override-only (added) villages
    overrides = load_targets_overrides()
    rows = []
    seen = set()
    for t, v, tg in DEFAULT_TARGETS:
        k = norm_key(t, v)
        seen.add(k)
        rows.append({
            "key": k, "tehsil": t, "village": v,
            "default": tg,
            "current": overrides.get(k, tg),
            "overridden": k in overrides and overrides[k] != tg,
            "added": False,
        })
    # Admin-added villages (keys only in overrides)
    for k, cur in overrides.items():
        if k in seen:
            continue
        parts = k.split("||", 1)
        t = parts[0].title() if len(parts) == 2 else k
        v = parts[1].title() if len(parts) == 2 else ""
        rows.append({
            "key": k, "tehsil": t, "village": v,
            "default": "—",
            "current": cur,
            "overridden": True,
            "added": True,
        })
    rows.sort(key=lambda r: (r["tehsil"], r["village"]))
    # Villages seen in uploaded CSVs but not yet in any target row.
    all_known = seen | set(overrides.keys())
    unknown = []
    for k, info in villages_seen_in_uploads().items():
        if k in all_known:
            continue
        unknown.append({"key": k, "tehsil": info["tehsil"], "village": info["village"]})
    unknown.sort(key=lambda r: (r["tehsil"], r["village"]))
    return render_template("edit_targets.html",
                           rows=rows, unknown=unknown,
                           error=error, saved=saved)


# ---- Edit camp directors (admin) -----------------------------------------

@app.route("/admin/camp-directors", methods=["GET", "POST"])
@admin_required
def edit_camp_directors():
    error = None
    saved = False
    existing_overrides = load_cd_overrides()
    # Keys we know about (baked-in + already-added overrides)
    known_keys = set(CAMP_DIRECTORS_59.keys()) | set(existing_overrides.keys())
    if request.method == "POST":
        new_overrides = {}
        # 1) Edits to existing rows (baked-in or previously added)
        for k in known_keys:
            n_key = "cdname::" + k
            p_key = "cdphone::" + k
            if n_key not in request.form:
                continue
            name = request.form.get(n_key, "").strip()
            phone = request.form.get(p_key, "").strip()
            if not name:
                # blank name = revert to default (if baked-in) or drop (if added)
                continue
            # Determine the display tehsil/village for this key
            default = CAMP_DIRECTORS_59.get(k) or existing_overrides.get(k, {})
            tehsil = default.get("t", k.split("||")[0] if "||" in k else "")
            village = default.get("v", k.split("||")[1] if "||" in k else "")
            # For baked-in: skip writing if unchanged from default
            if k in CAMP_DIRECTORS_59:
                d = CAMP_DIRECTORS_59[k]
                if name == d["n"] and phone == d.get("p", ""):
                    continue
            new_overrides[k] = {"n": name, "p": phone, "t": tehsil, "v": village}
        # 2) "Unknown" villages (from CSVs) that admin assigned directors to.
        posted_unknown_keys = set()
        for key in request.form.keys():
            if key.startswith("unknown_cdname::"):
                posted_unknown_keys.add(key[len("unknown_cdname::"):])
        for vk in posted_unknown_keys:
            name = (request.form.get("unknown_cdname::" + vk) or "").strip()
            phone = (request.form.get("unknown_cdphone::" + vk) or "").strip()
            disp_t = (request.form.get("unknown_tehsil::" + vk) or "").strip()
            disp_v = (request.form.get("unknown_village::" + vk) or "").strip()
            if not name:
                continue
            new_overrides[vk] = {"n": name, "p": phone,
                                 "t": canonical_tehsil(disp_t) or disp_t.upper(),
                                 "v": disp_v}
        # 3) Blank "add new village" row at the very bottom.
        nt = (request.form.get("new_tehsil") or "").strip()
        nv = (request.form.get("new_village") or "").strip()
        nn = (request.form.get("new_cdname") or "").strip()
        np_ = (request.form.get("new_cdphone") or "").strip()
        if nt and nv and nn:
            nk = norm_key(nt, nv)
            new_overrides[nk] = {"n": nn, "p": np_, "t": canonical_tehsil(nt) or nt.upper(), "v": nv}
        os.makedirs(DATA_DIR, exist_ok=True)
        with open(CD_OVERRIDE_FILE, "w", encoding="utf-8") as f:
            json.dump(new_overrides, f, indent=2, sort_keys=True)
        if os.environ.get("GH_TOKEN") and os.environ.get("GH_REPO"):
            try:
                commit_to_github(CD_OVERRIDE_FILE, "data/camp_directors.json",
                                 "admin: update camp directors")
                saved = True
            except Exception as e:
                error = "Saved locally but GitHub push failed: {}".format(e)
        else:
            saved = True
        if saved:
            _publish_mirror_quietly()
        existing_overrides = load_cd_overrides()
        known_keys = set(CAMP_DIRECTORS_59.keys()) | set(existing_overrides.keys())
    # Build row list: baked-in first (sorted), then admin-added villages
    rows = []
    for k, default in sorted(CAMP_DIRECTORS_59.items()):
        cur = existing_overrides.get(k, default)
        rows.append({
            "key": k, "tehsil": default["t"], "village": default["v"],
            "name": cur["n"], "phone": cur.get("p", ""),
            "overridden": k in existing_overrides, "added": False,
        })
    for k, cur in sorted(existing_overrides.items()):
        if k in CAMP_DIRECTORS_59:
            continue
        rows.append({
            "key": k, "tehsil": cur.get("t", k.split("||")[0]),
            "village": cur.get("v", k.split("||")[1] if "||" in k else ""),
            "name": cur.get("n", ""), "phone": cur.get("p", ""),
            "overridden": True, "added": True,
        })
    # Villages that appeared in uploaded CSVs but have no director entry yet.
    all_known_cd = set(CAMP_DIRECTORS_59.keys()) | set(existing_overrides.keys())
    unknown = []
    for k, info in villages_seen_in_uploads().items():
        if k in all_known_cd:
            continue
        unknown.append({"key": k, "tehsil": info["tehsil"], "village": info["village"]})
    unknown.sort(key=lambda r: (r["tehsil"], r["village"]))
    return render_template("edit_camp_directors.html",
                           rows=rows, unknown=unknown,
                           error=error, saved=saved)


# =========================================================================
# Analysis page + CSV / XLSX downloads (public)
# =========================================================================

def _pct(num, den):
    return round((num / den * 100), 1) if den > 0 else 0.0

def analysis_data():
    """Build metrics for the analysis page. Returns a dict with two sections:
    'all' (every village with a target or any issuance) and 'cd' (just the
    camp-director villages). Each section has summary, top, bottom, etc.
    """
    state = build_nested_structure()

    # Flatten all villages
    all_villages = []
    cd_villages = []
    for t in state["tehsils"]:
        for v in t["villages"]:
            row = {
                "tehsil": t["tehsil"],
                "village": v["village"],
                "target": v["target"],
                "issued": v["issued"],
                "approved": v["approved"],
                "issuedBaseline": v["issuedBaseline"],
                "approvedBaseline": v["approvedBaseline"],
                "sinceOct1": v["issued"] - v["issuedBaseline"],
                "issuePct": _pct(v["issued"], v["target"]),
                "approvalPct": _pct(v["approved"], v["issued"]),
                "firstBucket": v["firstBucket"],
                "director": (v["campDirector"] or {}).get("n", "") if v["campDirector"] else "",
                "directorPhone": (v["campDirector"] or {}).get("p", "") if v["campDirector"] else "",
            }
            if row["target"] > 0 or row["issued"] > 0:
                all_villages.append(row)
            if row["director"]:
                cd_villages.append(row)

    def section(rows, label):
        with_target = [r for r in rows if r["target"] > 0]
        no_progress = [r for r in rows if r["sinceOct1"] == 0 and r["target"] > 0]
        overachievers = [r for r in rows if r["issuePct"] >= 100]
        at_risk = sorted([r for r in with_target if r["issuePct"] < 30],
                         key=lambda r: r["issuePct"])
        top10 = sorted(with_target, key=lambda r: -r["issuePct"])[:10]
        bottom10 = sorted(with_target, key=lambda r: r["issuePct"])[:10]
        total_tgt = sum(r["target"] for r in rows)
        total_iss = sum(r["issued"] for r in rows)
        total_apr = sum(r["approved"] for r in rows)
        total_since = sum(r["sinceOct1"] for r in rows)
        return {
            "label": label,
            "count": len(rows),
            "total_target": total_tgt,
            "total_issued": total_iss,
            "total_approved": total_apr,
            "total_since_oct1": total_since,
            "overall_issue_pct": _pct(total_iss, total_tgt),
            "overall_approval_pct": _pct(total_apr, total_iss),
            "top10": top10,
            "bottom10": bottom10,
            "no_progress": no_progress,
            "overachievers": overachievers,
            "at_risk": at_risk,
        }

    # Camp director leaderboard — aggregate per unique director (within a tehsil)
    cd_groups = {}
    for r in cd_villages:
        key = (r["tehsil"], " ".join(r["director"].upper().split()))
        if key not in cd_groups:
            cd_groups[key] = {
                "tehsil": r["tehsil"],
                "director": r["director"],
                "phone": r["directorPhone"],
                "villages": [],
            }
        cd_groups[key]["villages"].append(r)
    director_rows = []
    for g in cd_groups.values():
        total_tgt = sum(v["target"] for v in g["villages"])
        total_iss = sum(v["issued"] for v in g["villages"])
        total_apr = sum(v["approved"] for v in g["villages"])
        total_since = sum(v["sinceOct1"] for v in g["villages"])
        director_rows.append({
            "tehsil": g["tehsil"],
            "director": g["director"],
            "phone": g["phone"],
            "village_count": len(g["villages"]),
            "village_names": ", ".join(v["village"] for v in g["villages"]),
            "target": total_tgt,
            "issued": total_iss,
            "approved": total_apr,
            "sinceOct1": total_since,
            "issuePct": _pct(total_iss, total_tgt),
            "approvalPct": _pct(total_apr, total_iss),
        })
    director_rows_by_pct = sorted(director_rows, key=lambda r: -r["issuePct"])

    # Tehsil ranking
    tehsil_ranking = []
    for t in state["tehsils"]:
        tgt = t["target"]
        iss = t["issued"]
        apr = t["approved"]
        tehsil_ranking.append({
            "tehsil": t["tehsil"],
            "villages": len(t["villages"]),
            "target": tgt,
            "issued": iss,
            "approved": apr,
            "sinceOct1": iss - (t.get("issuedBaseline") or 0),
            "issuePct": _pct(iss, tgt),
            "approvalPct": _pct(apr, iss),
        })
    tehsil_ranking.sort(key=lambda r: -r["issuePct"])

    return {
        "all": section(all_villages, "All villages"),
        "cd":  section(cd_villages, "Camp Director villages (59)"),
        "director_leaderboard": director_rows_by_pct,
        "tehsil_ranking": tehsil_ranking,
        "state_meta": {
            "baselineDate": state["baselineDate"],
            "snapshotDates": state["snapshotDates"],
            "generated": state["generated"],
        },
    }


@app.route("/analysis")
def analysis():
    return render_template("analysis.html", data=analysis_data())


# ---- CSV download: village-level, flat --------------------------------

# ---- Date-range helpers for downloads ---------------------------------
#
# The dashboard's "Additions between" date picker sends ?from=YYYY-MM-DD
# &to=YYYY-MM-DD on download. These helpers sum per-village datedCounts
# across the window. If no window is supplied, falls back to the server's
# "this month" view (issued - baseline).

def _parse_download_range(state):
    """Return (from_date, to_date, label, filename_tag). Falls back to
    (None, None, 'this month', '') when the request has no date params."""
    f = (request.args.get("from") or "").strip()
    t = (request.args.get("to") or "").strip()
    valid = re.compile(r"^\d{4}-\d{2}-\d{2}$")
    if valid.match(f) and valid.match(t):
        if f > t: f, t = t, f
        def short(d):
            try: return datetime.strptime(d, "%Y-%m-%d").strftime("%d %b '%y")
            except: return d
        lbl = short(f) + " – " + short(t)
        tag = "_{}_to_{}".format(f, t)
        return f, t, lbl, tag
    return None, None, "this month", ""

def _additions_in_range(v, from_date, to_date, field="issued"):
    """Sum per-day deltas for this village in [from_date, to_date], inclusive.
    When no range is given, return the legacy value (issued - baseline)."""
    if not from_date or not to_date:
        return v.get(field, 0) - v.get(field + "Baseline", 0)
    total = 0
    for d, slot in (v.get("datedCounts") or {}).items():
        if from_date <= d <= to_date:
            total += slot.get(field, 0) or 0
    return total


@app.route("/download/csv")
@admin_required
def download_csv():
    import io
    state = build_nested_structure()
    frm, to, lbl, tag = _parse_download_range(state)
    buf = io.StringIO()
    w = csv.writer(buf)
    additions_hdr = "Additions ({})".format(lbl)
    w.writerow(["Tehsil", "Village", "Target", "Total Issued", "Approved",
                "Issued (baseline)", "Approved (baseline)",
                additions_hdr, "Issue %", "Approval %",
                "First Bucket", "Camp Director", "Director Phone"])
    for t in state["tehsils"]:
        for v in t["villages"]:
            cd = v["campDirector"] or {}
            adds = _additions_in_range(v, frm, to, "issued")
            issue_pct  = round(v["issued"]/v["target"]*100, 1) if v["target"] > 0 else ""
            appr_pct   = round(v["approved"]/v["issued"]*100, 1) if v["issued"] > 0 else ""
            w.writerow([t["tehsil"], v["village"], v["target"], v["issued"], v["approved"],
                        v["issuedBaseline"], v["approvedBaseline"],
                        adds, issue_pct, appr_pct,
                        "Yes" if v["firstBucket"] else "No",
                        cd.get("n", ""), cd.get("p", "")])
    today = datetime.utcnow().strftime("%Y-%m-%d")
    name = "farmer_id_progress{}_{}.csv".format(tag, today)
    return Response(buf.getvalue(),
                    mimetype="text/csv",
                    headers={"Content-Disposition": "attachment; filename=" + name})


# ---- XLSX download: multi-sheet workbook ------------------------------

@app.route("/download/xlsx")
@admin_required
def download_xlsx():
    import io
    from openpyxl import Workbook
    from openpyxl.styles import Font, PatternFill, Alignment
    from openpyxl.utils import get_column_letter

    state = build_nested_structure()
    data  = analysis_data()
    frm, to, lbl, tag = _parse_download_range(state)
    additions_hdr = "Additions ({})".format(lbl)
    wb = Workbook()

    header_font = Font(bold=True, color="FFFFFF")
    header_fill = PatternFill("solid", fgColor="1A3A5C")
    totals_font = Font(bold=True)
    totals_fill = PatternFill("solid", fgColor="EEF2F7")

    def write_sheet(ws, headers, rows, totals_row=None):
        for i, h in enumerate(headers, 1):
            c = ws.cell(row=1, column=i, value=h)
            c.font = header_font; c.fill = header_fill
            c.alignment = Alignment(horizontal="left", vertical="center")
        for r_idx, row in enumerate(rows, 2):
            for c_idx, val in enumerate(row, 1):
                ws.cell(row=r_idx, column=c_idx, value=val)
        if totals_row:
            r = len(rows) + 2
            for c_idx, val in enumerate(totals_row, 1):
                cell = ws.cell(row=r, column=c_idx, value=val)
                cell.font = totals_font; cell.fill = totals_fill
        for c_idx in range(1, len(headers) + 1):
            max_len = max([len(str(headers[c_idx-1]))] + [len(str(r[c_idx-1])) for r in rows if c_idx-1 < len(r)])
            ws.column_dimensions[get_column_letter(c_idx)].width = min(max_len + 2, 42)
        ws.freeze_panes = "A2"

    # --- Sheet 0: Summary / cover sheet ---
    ws = wb.active
    ws.title = "Summary"
    total_target   = sum(t["target"]   for t in state["tehsils"])
    total_issued   = sum(t["issued"]   for t in state["tehsils"])
    total_approved = sum(t["approved"] for t in state["tehsils"])
    total_adds = 0
    for t in state["tehsils"]:
        for v in t["villages"]:
            total_adds += _additions_in_range(v, frm, to, "issued")
    kv = [
        ("Bandipora District — Farmer Enrollment Progress", ""),
        ("Generated", datetime.utcnow().strftime("%Y-%m-%d %H:%M UTC")),
        ("Baseline", state["baselineLabel"]),
        ("Latest snapshot", state["snapshotDates"][-1] if state["snapshotDates"] else state["baselineDate"]),
        ("Additions window", lbl),
        ("", ""),
        ("Total Target",   total_target),
        ("Total Issued",   total_issued),
        ("Total Approved", total_approved),
        ("Additions in window", total_adds),
        ("Issue %",    _pct(total_issued, total_target)),
        ("Approval %", _pct(total_approved, total_issued)),
    ]
    for i, (label, val) in enumerate(kv, 1):
        c1 = ws.cell(row=i, column=1, value=label); c2 = ws.cell(row=i, column=2, value=val)
        if i == 1: c1.font = Font(bold=True, size=14, color="1A3A5C")
        if label and ":" not in label and label.lower() not in ("generated","baseline","latest snapshot","additions window","bandipora district — farmer enrollment progress"):
            c1.font = Font(bold=True)
    ws.column_dimensions["A"].width = 32
    ws.column_dimensions["B"].width = 38

    # --- Sheet 1: Tehsil Summary ---
    ws = wb.create_sheet("Tehsil Summary")
    headers = ["#", "Tehsil", "Villages", "Target", "Total Issued", additions_hdr,
               "Issue %", "Approved", "Approval %"]
    rows = []
    gT = gI = gA = gS = 0
    for i, t in enumerate(data["tehsil_ranking"], 1):
        t_adds = 0
        for v in next((x["villages"] for x in state["tehsils"] if x["tehsil"] == t["tehsil"]), []):
            t_adds += _additions_in_range(v, frm, to, "issued")
        rows.append([i, t["tehsil"], t["villages"], t["target"], t["issued"],
                     t_adds, t["issuePct"], t["approved"], t["approvalPct"]])
        gT += t["target"]; gI += t["issued"]; gA += t["approved"]; gS += t_adds
    totals = ["", "TOTAL", "", gT, gI, gS, _pct(gI, gT), gA, _pct(gA, gI)]
    write_sheet(ws, headers, rows, totals)

    # --- Sheet 2: Village Details ---
    ws = wb.create_sheet("Village Details")
    headers = ["#", "Tehsil", "Village", "Target", "Total Issued", "Approved",
               "Issued (baseline)", "Approved (baseline)", additions_hdr,
               "Issue %", "Approval %", "First Bucket", "Camp Director", "Phone"]
    rows = []
    n = 1
    for t in state["tehsils"]:
        for v in t["villages"]:
            cd = v["campDirector"] or {}
            adds = _additions_in_range(v, frm, to, "issued")
            rows.append([n, t["tehsil"], v["village"], v["target"], v["issued"], v["approved"],
                         v["issuedBaseline"], v["approvedBaseline"], adds,
                         _pct(v["issued"], v["target"]), _pct(v["approved"], v["issued"]),
                         "Yes" if v["firstBucket"] else "No",
                         cd.get("n", ""), cd.get("p", "")])
            n += 1
    write_sheet(ws, headers, rows)

    # --- Sheet 3: Camp Director Villages ---
    ws = wb.create_sheet("Camp Director Villages")
    headers = ["#", "Tehsil", "Village", "Target", "Total Issued", additions_hdr,
               "Issue %", "Approved", "Approval %", "Camp Director", "Phone"]
    rows = []
    n = 1
    for t in state["tehsils"]:
        for v in t["villages"]:
            if not v.get("campDirector"):
                continue
            cd = v["campDirector"]
            adds = _additions_in_range(v, frm, to, "issued")
            rows.append([n, t["tehsil"], v["village"], v["target"], v["issued"], adds,
                         _pct(v["issued"], v["target"]), v["approved"],
                         _pct(v["approved"], v["issued"]), cd["n"], cd.get("p", "")])
            n += 1
    write_sheet(ws, headers, rows)

    # --- Sheet 4: Camp Director Leaderboard ---
    ws = wb.create_sheet("Camp Director Leaderboard")
    headers = ["#", "Director", "Phone", "Tehsil", "Villages Managed", "Village Names",
               "Target", "Total Issued", additions_hdr, "Issue %", "Approved", "Approval %"]
    rows = []
    # Compute per-director additions in the window using state (not analysis_data,
    # which is based on since-baseline)
    from collections import defaultdict
    dir_adds = defaultdict(int)
    for t in state["tehsils"]:
        for v in t["villages"]:
            cd = v.get("campDirector") or {}
            if not cd.get("n"): continue
            dir_adds[(t["tehsil"], cd["n"])] += _additions_in_range(v, frm, to, "issued")
    for i, d in enumerate(data["director_leaderboard"], 1):
        rows.append([i, d["director"], d["phone"], d["tehsil"], d["village_count"],
                     d["village_names"], d["target"], d["issued"],
                     dir_adds.get((d["tehsil"], d["director"]), 0),
                     d["issuePct"], d["approved"], d["approvalPct"]])
    write_sheet(ws, headers, rows)

    # --- Sheet 5: Daily Additions (filtered to window if provided) ---
    ws = wb.create_sheet("Daily Additions")
    headers = ["Date", "Tehsil", "Village", "Issued (that day)", "Approved (that day)"]
    rows = []
    for t in state["tehsils"]:
        for v in t["villages"]:
            dc = v.get("datedCounts") or {}
            for d in sorted(dc.keys()):
                if d <= state["baselineDate"]: continue
                if frm and to and not (frm <= d <= to): continue
                e = dc[d]
                if (e.get("issued", 0) or e.get("approved", 0)):
                    rows.append([d, t["tehsil"], v["village"],
                                 e.get("issued", 0), e.get("approved", 0)])
    rows.sort(key=lambda r: (r[0], r[1], r[2]))
    write_sheet(ws, headers, rows)

    bio = io.BytesIO()
    wb.save(bio); bio.seek(0)
    today = datetime.utcnow().strftime("%Y-%m-%d")
    name = "farmer_id_progress{}_{}.xlsx".format(tag, today)
    return Response(bio.getvalue(),
                    mimetype="application/vnd.openxmlformats-officedocument.spreadsheetml.sheet",
                    headers={"Content-Disposition": "attachment; filename=" + name})


# =========================================================================
# Public Mirror — writes a static HTML snapshot of the dashboard to docs/
# in the repo. GitHub Pages serves it from https://<user>.github.io/<repo>/
# with no Render round-trip, so public viewing scales without limit.
# =========================================================================

def _mirror_pages_url():
    """Return the expected GitHub Pages URL for this repo, or None if GH_REPO
    isn't configured. Shape: https://<owner>.github.io/<repo>/.
    """
    repo = os.environ.get("GH_REPO", "")
    if "/" not in repo:
        return None
    owner, name = repo.split("/", 1)
    return "https://{}.github.io/{}/".format(owner, name)


def build_mirror_html():
    """Render dashboard.html with Pending column forced off, no Google Sheet
    fetch, and admin nav hidden. Returns the HTML as a string."""
    state = build_nested_structure(skip_pending=True)
    # Force pending column off everywhere on the public mirror.
    state["settings"] = dict(state.get("settings", {}))
    state["settings"]["show_pending_entries"] = False
    state["settings"]["show_pending_entries_tehsil"] = False
    # v34.3 — date-only timestamps on the mirror. The dashboard build attaches
    # a full ISO timestamp to state["generated"] which changes every call;
    # without flattening it, mirror HTML would differ byte-for-byte on every
    # admin save and commit_to_github's content-hash dedup wouldn't help. By
    # pinning both to a date-only string, same-day saves produce identical
    # mirror HTML when the underlying data didn't change → no commit, no
    # Render deploy loop.
    today = datetime.utcnow().strftime("%Y-%m-%d")
    state["mirrorGeneratedAt"] = today
    state["generated"] = today

    with app.test_request_context("/"):
        return render_template("dashboard.html",
                               state=state,
                               mirror_mode=True,
                               is_admin=False)


def publish_mirror():
    """Build + write + commit the mirror. Returns {ok, url, error, bytes}.
    Non-fatal: if commit fails, local file still written."""
    try:
        html = build_mirror_html()
    except Exception as e:
        return {"ok": False, "url": None, "error": "mirror render failed: {}".format(e), "bytes": 0}

    os.makedirs(MIRROR_DIR, exist_ok=True)
    with open(MIRROR_FILE, "w", encoding="utf-8") as f:
        f.write(html)
    # .nojekyll stops GitHub Pages from trying to run the file through Jekyll
    # (which would strip leading underscores etc.). Idempotent write.
    with open(NOJEKYLL_FILE, "w", encoding="utf-8") as f:
        f.write("")

    nbytes = len(html.encode("utf-8"))
    commit_error = None
    if os.environ.get("GH_TOKEN") and os.environ.get("GH_REPO"):
        try:
            commit_to_github(MIRROR_FILE, "docs/index.html",
                             "mirror: refresh dashboard snapshot ({} bytes)".format(nbytes))
            # Nojekyll only needs to exist once; still cheap to re-push.
            try:
                commit_to_github(NOJEKYLL_FILE, "docs/.nojekyll", "mirror: ensure Pages serves raw files")
            except Exception:
                pass
        except Exception as e:
            commit_error = str(e)
    return {"ok": commit_error is None, "url": _mirror_pages_url(),
            "error": commit_error, "bytes": nbytes}


def commit_to_github(local_path, repo_path, message):
    """Push a file to GitHub via API. Requires GH_TOKEN + GH_REPO env vars.
    local_path: path on this server; repo_path: path inside the repo (e.g. 'data/2026-10-04.csv').

    v34.3 — skip the PUT entirely if the file on GitHub already has identical
    content. GitHub tags each blob with a SHA (sha1 over "blob <len>\\0<bytes>");
    we recompute that locally and compare. This stops the "deploy loop" where
    identical content (e.g. docs/.nojekyll) was being re-committed on every
    admin save, triggering a Render redeploy each time.
    """
    import base64, hashlib, urllib.request, urllib.error
    token = os.environ["GH_TOKEN"]
    repo = os.environ["GH_REPO"]
    branch = os.environ.get("GH_BRANCH", "main")
    url = "https://api.github.com/repos/{}/contents/{}".format(repo, repo_path)
    with open(local_path, "rb") as f:
        local_bytes = f.read()
    content_b64 = base64.b64encode(local_bytes).decode("ascii")
    sha = None
    try:
        req = urllib.request.Request(url + "?ref=" + branch,
                                      headers={"Authorization": "Bearer " + token,
                                               "Accept": "application/vnd.github+json"})
        resp = urllib.request.urlopen(req, timeout=15)
        sha = json.loads(resp.read())["sha"]
        # Git blob SHA = sha1("blob <len>\0" + bytes). If equal, content is identical
        # and we skip the write — no commit, no deploy.
        header = ("blob %d\0" % len(local_bytes)).encode("latin-1")
        local_blob_sha = hashlib.sha1(header + local_bytes).hexdigest()
        if local_blob_sha == sha:
            return  # no-op; GitHub already has this exact content
    except urllib.error.HTTPError as e:
        if e.code != 404:
            raise
    body = {"message": message, "content": content_b64, "branch": branch}
    if sha:
        body["sha"] = sha
    req = urllib.request.Request(url, data=json.dumps(body).encode("utf-8"),
                                  headers={"Authorization": "Bearer " + token,
                                           "Accept": "application/vnd.github+json",
                                           "Content-Type": "application/json"},
                                  method="PUT")
    urllib.request.urlopen(req, timeout=20)


# Jinja filter so templates can format YYYY-MM-DD as "4 Oct '26"
MONTHS = ["Jan","Feb","Mar","Apr","May","Jun","Jul","Aug","Sep","Oct","Nov","Dec"]
@app.template_filter("short_date")
def short_date(ymd):
    if not ymd or len(ymd) < 10:
        return ymd or ""
    y, m, d = ymd[:4], ymd[5:7], ymd[8:10]
    try:
        return "{} {} '{}".format(int(d), MONTHS[int(m)-1], y[2:])
    except Exception:
        return ymd


if __name__ == "__main__":
    app.run(host="0.0.0.0", port=int(os.environ.get("PORT", 5000)), debug=False)
