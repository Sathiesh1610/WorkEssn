from datetime import datetime, timedelta

# =========================
# INPUT DATA
# =========================

dates = [
    "1-May","2-May","3-May","4-May","5-May","6-May","7-May","8-May",
    "9-May","10-May","11-May","12-May","13-May","14-May","15-May","16-May",
    "17-May","18-May","19-May","20-May","21-May","22-May","23-May","24-May",
    "25-May","26-May","27-May","28-May","29-May","30-May","31-May"
]

names = [
    "Lakshmi Prasanna","Abishek Selvaraj","Sathiesh M","Tamanna Tyagi",
    "Lalit Kumar","Shashi Patil","Mitali Jha","Poojitha Sankrana",
    "Chamundi P","Diksha","Supreetha","Adhila P",
    "Snehal Sukundari","Nirmalraj C","Hansika S"
]

shifts = {

    "Lakshmi Prasanna": [
        "PH","S2","S2","S2","S2","OFF","OFF","OFF","S1","S1","S1","S1","S1","OFF","OFF",
        "S3","S3","S3","S3","S3","OFF","OFF","S2","S2","S2","S2","OFF","OFF","S1","S1","S1"
    ],

    "Abishek Selvaraj": [
        "PH","S3","S3","S3","S3","S3","OFF","OFF","S2","S2","S2","S2","S2","OFF","OFF",
        "S1","S1","S1","S1","S1","OFF","OFF","S3","S3","L","OFF","S1","OFF","OFF","S1","S1"
    ],

    "Sathiesh M": [
        "S1","OFF","OFF","S2","S2","S2","S2","S2","OFF","OFF","S3","S3","S3","S3","S3",
        "OFF","OFF","S2","S2","S2","L","S2","OFF","OFF","S1","S1","L","L","L","OFF","OFF"
    ],

    "Tamanna Tyagi": [
        "PH","OFF","S2","S2","S2","S2","OFF","OFF","OFF","S1","S1","S1","S1","S1","OFF",
        "OFF","S3","EVE","EVE","EVE","EVE","OFF","OFF","S2","S2","OFF","S2","S2","OFF","S3","S3"
    ],

    "Lalit Kumar": [
        "S2","S1","OFF","OFF","EVE","EVE","S3","S3","S3","OFF","OFF","S2","S2","S2","S2",
        "S2","OFF","OFF","S1","S1","S1","S1","S1","OFF","OFF","S1","S1","S1","S1","OFF","OFF"
    ],

    "Shashi Patil": [
        "PH","S1","S1","S1","S1","OFF","OFF","OFF","S2","S2","S2","S2","S2","OFF","OFF",
        "S1","S1","S1","S1","S1","OFF","OFF","S2","S2","EVE","EVE","OFF","OFF","S3","S3","S3"
    ],

    "Mitali Jha": [
        "S3","S3","S3","OFF","OFF","S2","S2","S2","S3","S3","OFF","OFF","S2","S2","S2",
        "S2","S2","OFF","OFF","S2","S2","S2","S1","S1","OFF","OFF","S2","S2","S2","S2","S2"
    ],

    "Poojitha Sankrana": [
        "PH","OFF","S1","S1","S1","S1","S1","OFF","OFF","S3","EVE","EVE","EVE","EVE","OFF",
        "OFF","OFF","S2","S2","S2","S2","OFF","OFF","S1","S1","S1","S1","S1","OFF","OFF","S2"
    ],

    "Chamundi P": [
        "S1","OFF","OFF","S1","S1","S1","S1","S1","OFF","OFF","S1","S1","S1","S1","S1",
        "OFF","OFF","S1","S1","S1","S1","S1","OFF","OFF","S2","S2","S2","S1","S1","OFF","OFF"
    ],

    "Diksha": [
        "S2","S2","S2","S2","OFF","OFF","L","S1","S1","S1","S1","S1","OFF","OFF","S1",
        "S2","S2","S2","S2","OFF","OFF","EVE","S3","S3","S3","OFF","OFF","OFF","S2","S2","S2"
    ],

    "Supreetha": [
        "PH","OFF","S1","S1","S1","S1","S1","OFF","OFF","S2","S2","S2","S2","S2","OFF",
        "OFF","OFF","S1","S1","S1","S1","OFF","OFF","S1","S1","S3","S3","S3","OFF","OFF","S1"
    ],

    "Adhila P": [
        "PH","OFF","OFF","S2","S2","S2","S2","S2","OFF","OFF","S1","S1","S1","S1","S1",
        "OFF","OFF","S2","S2","S2","S3","S3","OFF","OFF","S1","S1","L","PH","L","OFF","OFF"
    ],

    "Snehal Sukundari": [
        "PH","OFF","OFF","S2","S2","S2","S2","S2","OFF","OFF","S2","S2","S2","S2","S2",
        "OFF","OFF","S2","S2","S2","S2","S2","OFF","OFF","S2","S2","S2","S2","S2","OFF","OFF"
    ],

    "Nirmalraj C": [
        "S2","EVE","OFF","S2","S2","S2","S2","S2","EVE","OFF","S2","S2","S2","S2","S2",
        "OFF","OFF","S2","S2","S2","S2","S2","OFF","OFF","S2","S2","S2","S2","S2","EVE","OFF"
    ],

    "Hansika S": [
        "PH","OFF","OFF","S2","L","S2","S2","S2","OFF","OFF","S2","S2","L","S2","S2",
        "EVE","OFF","S2","S2","S2","S2","S2","EVE","OFF","S2","S2","S2","S2","S2","OFF","OFF"
    ]
}


# =========================
# CONFIG
# =========================

def dtfmt(dt):
    return dt.strftime("%Y%m%dT%H%M%S")

shift_time = {
    "S1": ("06:00", "15:30"),
    "G": ("09:00", "18:30"),
    "S2": ("14:00", "23:30"),
    "EVE": ("17:00", "02:30"),
    "S3": ("22:00", "07:30")
}

WORKING_SHIFTS = {"S1", "G", "S2", "EVE", "S3"}

lines = [
    "BEGIN:VCALENDAR",
    "VERSION:2.0",
    "PRODID:-//Shift Calendar//Sathiesh M//EN"
]

# =========================
# MAIN LOOP
# =========================

for i, d in enumerate(dates):

    sath = shifts["Sathiesh M"][i]
    ymd = datetime.strptime(f"{d}-2026", "%d-%b-%Y")

    lines.append("BEGIN:VEVENT")

    # =========================
    # WORKING DAY
    # =========================
    if sath in shift_time:

        st, et = shift_time[sath]

        start_dt = datetime.strptime(f"{ymd:%Y-%m-%d} {st}", "%Y-%m-%d %H:%M")
        end_dt = datetime.strptime(f"{ymd:%Y-%m-%d} {et}", "%Y-%m-%d %H:%M")

        # Overnight shifts
        if sath in ("S3", "EVE"):
            end_dt += timedelta(days=1)

        lines.append(f"DTSTART;TZID=Asia/Kolkata:{dtfmt(start_dt)}")
        lines.append(f"DTEND;TZID=Asia/Kolkata:{dtfmt(end_dt)}")
        lines.append(f"SUMMARY:{sath} ({st}–{et})")

        # =========================
        # DESCRIPTION LOGIC
        # =========================

        same, prev, nex, g_eve = [], [], [], []

        for nm in names:
            if nm == "Sathiesh M":
                continue

            today_shift = shifts[nm][i]

            # Same shift
            if today_shift == sath:
                same.append(nm)

            # G / EVE mapping
            if today_shift == "G":
                g_eve.append(f"{nm} (GEN)")
            elif today_shift == "EVE":
                g_eve.append(f"{nm} (EVE)")

        # ===== SHIFT FLOW (ONLY S1/S2/S3) =====
        if sath == "S1":
            if i > 0:
                prev = [nm for nm in names if nm != "Sathiesh M" and shifts[nm][i-1] == "S3"]
            nex = [nm for nm in names if nm != "Sathiesh M" and shifts[nm][i] == "S2"]

        elif sath == "S2":
            prev = [nm for nm in names if nm != "Sathiesh M" and shifts[nm][i] == "S1"]
            nex = [nm for nm in names if nm != "Sathiesh M" and shifts[nm][i] == "S3"]

        elif sath == "S3":
            prev = [nm for nm in names if nm != "Sathiesh M" and shifts[nm][i] == "S2"]
            if i < len(dates) - 1:
                nex = [nm for nm in names if nm != "Sathiesh M" and shifts[nm][i+1] == "S1"]

        # ===== BUILD DESCRIPTION =====
        desc = []

        # Same shift
        desc.append(f"Colleagues in same shift [ {sath} ]:")
        for n in same:
            desc.append(f"- {n}")

        # Previous shift label
        prev_label = "S3" if sath == "S1" else "S1" if sath == "S2" else "S2"

        desc.append("")
        desc.append(f"Previous shift [ {prev_label} ]:")
        for n in prev:
            desc.append(f"- {n}")

        # Next shift label
        next_label = "S2" if sath == "S1" else "S3" if sath == "S2" else "S1"

        desc.append("")
        desc.append(f"Next shift [ {next_label} ]:")
        for n in nex:
            desc.append(f"- {n}")

        # G / EVE section
        if g_eve:
            desc.append("")
            desc.append("General / Evening shift :")
            for n in g_eve:
                desc.append(f"- {n}")

        lines.append("DESCRIPTION:" + "\\n".join(desc))

    # =========================
    # OFF / LEAVE / PH
    # =========================
    else:

        start_date = ymd.strftime("%Y%m%d")
        end_date = (ymd + timedelta(days=1)).strftime("%Y%m%d")

        lines.append(f"DTSTART;VALUE=DATE:{start_date}")
        lines.append(f"DTEND;VALUE=DATE:{end_date}")

        summary = (
            "Leave" if sath == "L"
            else "Public Holiday" if sath == "PH"
            else "Off"
        )

        lines.append(f"SUMMARY:{summary}")

        # Working colleagues
        working = [
            f"{nm} ({'GEN' if shifts[nm][i]=='G' else shifts[nm][i]})"
            for nm in names
            if nm != "Sathiesh M" and shifts[nm][i] in WORKING_SHIFTS
        ]

        desc = ["Working colleagues today:"]
        for w in working:
            desc.append(f"- {w}")

        lines.append("DESCRIPTION:" + "\\n".join(desc))

        # Color for OFF
        if sath == "OFF":
            lines.append("COLOR:#33B679")
            lines.append("X-GOOGLE-CALENDAR-COLOR:#33B679")

    lines.append("END:VEVENT")

# =========================
# FINALIZE
# =========================

lines.append("END:VCALENDAR")

ics_text = "\n".join(lines)

# Save to file
with open("Sathiesh_M_May_2026.ics", "w") as f:
    f.write(ics_text)

print("ICS file generated successfully!")