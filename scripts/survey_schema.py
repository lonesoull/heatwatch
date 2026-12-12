"""Single source of truth for the household heat survey.

Used by the XLSForm builder (KoBoToolbox), the Excel survey template/codebook and
the data management plan, so the field names never drift apart.
Each question: (name, type, label, hint, constraint, constraint_message, relevant, required)
"""

CHOICES = {
    "yesno": [("yes", "Yes"), ("no", "No")],
    "site": [("perungudi", "Perungudi"), ("poompuhar", "Poompuhar")],
    "occupation": [
        ("fishing", "Fishing / fish vending"), ("construction", "Construction / daily wage"),
        ("domestic", "Domestic work"), ("vendor", "Street vending / small shop"),
        ("salaried", "Salaried / office"), ("agri", "Agriculture"), ("other", "Other"),
    ],
    "roof": [
        ("concrete", "Concrete (RCC)"), ("asbestos", "Asbestos / cement sheet"),
        ("metal", "Metal sheet"), ("tiled", "Clay tiles"), ("thatch", "Thatch / palm leaf"),
        ("other", "Other"),
    ],
    "floor_level": [("ground", "Ground floor"), ("middle", "Middle floor"), ("top", "Top floor (under roof)")],
    "devices": [
        ("ceiling_fan", "Ceiling fan"), ("pedestal_fan", "Table / pedestal fan"),
        ("cooler", "Air cooler"), ("ac", "Air conditioner"), ("none", "None"),
    ],
    "freq": [("never", "Never"), ("sometimes", "Sometimes (weekly)"), ("often", "Often (most days)"),
             ("daily", "Every day, several times")],
    "scale5": [("1", "1 - Comfortable"), ("2", "2"), ("3", "3 - Hot"), ("4", "4"),
               ("5", "5 - Unbearable")],
    "coping": [
        ("wet_cloth", "Wet cloth / sprinkle water"), ("sleep_outside", "Sleep outside / on terrace"),
        ("bathing", "Extra bathing"), ("cooler_place", "Go to a cooler place (temple, shop, relative)"),
        ("shift_work", "Change work hours"), ("cold_drinks", "Buttermilk / cold drinks"),
        ("nothing", "Nothing"),
    ],
    "symptoms": [
        ("headache", "Headache"), ("dizziness", "Dizziness"), ("thirst", "Excessive thirst"),
        ("fatigue", "Extreme tiredness"), ("cramps", "Muscle cramps"), ("rash", "Heat rash / prickly heat"),
        ("fainting", "Fainting"), ("none", "None"),
    ],
}

# name, type, label, hint, constraint, constraint_message, relevant, required
from consent_text import SURVEY_SCRIPT_EN  # noqa: E402

QUESTIONS = [
    ("intro", "note", "HeatWatch household heat survey. This takes about 10 minutes.", "", "", "", "", False),
    ("consent_script", "note", "READ ALOUD: " + " ".join(SURVEY_SCRIPT_EN), "", "", "", "", False),
    ("consent", "select_one yesno",
     "After reading the script above: does the respondent agree to take part? No names or phone numbers are recorded.",
     "If 'No', end the interview politely.", "", "", "", True),
    ("site", "select_one site", "Site", "", "", "", "${consent}='yes'", True),
    ("area", "text", "Locality / street area (no house number)", "e.g. Kottivakkam, Vanagiri",
     "string-length(.) <= 40", "Locality only, max 40 characters", "${consent}='yes'", True),
    ("hh_size", "integer", "How many people live in this household?", "", ". >= 1 and . <= 20",
     "Must be between 1 and 20", "${consent}='yes'", True),
    ("n_over60", "integer", "How many are aged 60 or above?", "", ". >= 0 and . <= ${hh_size}",
     "Cannot exceed household size", "${consent}='yes'", True),
    ("n_age0_6", "integer", "How many are aged 6 or under (0-6 years, as in the Census)?", "", ". >= 0 and . <= ${hh_size}",
     "Cannot exceed household size", "${consent}='yes'", True),
    ("n_outdoor", "integer", "How many work outdoors for most of the day?", "",
     ". >= 0 and . <= ${hh_size}", "Cannot exceed household size", "${consent}='yes'", True),
    ("occupation", "select_one occupation", "Main occupation of the main earner", "", "", "",
     "${consent}='yes'", True),
    ("roof", "select_one roof", "Roof material of the home", "Observe if possible", "", "",
     "${consent}='yes'", True),
    ("floor_level", "select_one floor_level", "Which floor is the home on?", "", "", "",
     "${consent}='yes'", True),
    ("cross_vent", "select_one yesno", "Does the home have windows on two opposite sides (cross-ventilation)?",
     "", "", "", "${consent}='yes'", True),
    ("devices", "select_multiple devices", "Which cooling devices does the household have?", "",
     "not(selected(., 'none') and count-selected(.) > 1)", "'None' cannot be combined with other options",
     "${consent}='yes'", True),
    ("power_cuts", "select_one freq", "In summer, how often are there power cuts?", "", "", "",
     "${consent}='yes'", True),
    ("heat_day", "select_one scale5", "In April-June, how hot does the home feel in the afternoon?", "", "",
     "", "${consent}='yes'", True),
    ("heat_night", "select_one scale5", "In April-June, how hot does the home feel at night?", "", "", "",
     "${consent}='yes'", True),
    ("sleep_nights", "integer", "In a typical summer week, on how many nights is sleep disturbed by heat?",
     "0-7", ". >= 0 and . <= 7", "Must be 0-7", "${consent}='yes'", True),
    ("coping", "select_multiple coping", "What does the household do to cope with heat?", "",
     "not(selected(., 'nothing') and count-selected(.) > 1)", "'Nothing' cannot be combined",
     "${consent}='yes'", True),
    ("cooling_spend", "integer", "Extra money spent on cooling in a summer month (Rs)",
     "Electricity for fans/coolers, ice, drinks. Estimate.", ". >= 0 and . <= 20000",
     "Must be Rs 0 - 20,000", "${consent}='yes'", True),
    ("symptoms", "select_multiple symptoms",
     "In the last hot season, did anyone in the household have these symptoms?", "",
     "not(selected(., 'none') and count-selected(.) > 1)", "'None' cannot be combined",
     "${consent}='yes'", True),
    ("days_lost", "integer", "Work days lost by the household due to heat in the last hot season", "",
     ". >= 0 and . <= 120", "Must be 0-120", "${consent}='yes'", True),
    ("heard_alert", "select_one yesno", "Did the household receive any heat warning last summer?", "", "", "",
     "${consent}='yes'", True),
    ("pilot_interest", "select_one yesno", "Would the household be interested in trying a low-cost cooling solution?",
     "", "", "", "${consent}='yes'", True),
    ("notes", "text", "Enumerator notes (no personal details)", "", "", "", "${consent}='yes'", False),
]

# Fields added automatically (calculate / metadata)
CALCULATED = [
    ("hh_id", "calculate", "Anonymous household ID",
     "once(if(${site}='', '', concat(if(${site}='perungudi','PER','POO'), '-', substr(uuid(),0,8))))"),
    ("vuln_members", "calculate", "Sensitive members (60+ or aged 0-6)", "${n_over60} + ${n_age0_6}"),
]
