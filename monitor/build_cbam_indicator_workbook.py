from __future__ import annotations

from collections import Counter
from pathlib import Path

from openpyxl import Workbook, load_workbook
from openpyxl.formatting.rule import FormulaRule
from openpyxl.styles import Alignment, Border, Font, PatternFill, Side
from openpyxl.worksheet.table import Table, TableStyleInfo


ROOT = Path("/Users/esevin/.codex/.chatgpt-projects/g-p-68651a100bf08191ac28ff4cb181a50a")
OUT_DIR = ROOT / "outputs" / "cbam"
OUT_FILE = OUT_DIR / "CBAM_Indicator_Coding_58_Articles.xlsx"
PRIOR = Path("/Users/esevin/Downloads/CBAM_Indicator_Coding_Sheet.xlsx")

HEADERS = [
    "Article #",
    "Indicator / Measurement Item",
    "Original Wording",
    "Unit / Scale",
    "Data Source",
    "Page / Table",
    "Coding Notes",
]

SOURCES = {
    1: "1-1-s2.0-S2212571X16303067-main.pdf",
    2: "2-1-s2.0-S0261517708001027-main.pdf",
    3: "3-1-s2.0-S0261517712000611-main.pdf",
    4: "4-1-s2.0-S0261517716301832-main.pdf",
    5: "5-1-s2.0-S0264275114000043-main.pdf",
    6: "6-1-s2.0-S0264275115000128-main.pdf",
    7: "7-7933-31285-3-PB.pdf",
    8: "8-10610420610650873.pdf",
    9: "9-admin,+Journal+manager,+3+777+Romao.pdf",
    10: "10-ahn2015.pdf",
    11: "11-atorough2012.pdf",
    12: "12-bm.2013.6(1).pdf",
    13: "13-Branding_Cities_Through_Medical_Tourism.pdf",
    14: "14-Chinese city brands and semiotic image scales a tourism perspective.pdf",
    15: "15-City Residents Perception of MICE City Brand Orientation and Their Brand Citizenship Behavior A Case Study of Busan South Korea.pdf",
    16: "16-document.pdf",
    17: "17-EBSCO-FullText-10_14_2026.pdf",
    18: "18-florek2015.pdf",
    19: "19-fpsyg-17-1887411.pdf",
    20: "20-FST1-11125019.pdf",
    21: "21-giraldi-cesareo-2014-destination-image-differences-between-first-time-and-return-visitors-an-exploratory-study-on-the.pdf",
    22: "22-giraldi2014.pdf",
    23: "23-gtg.38409-743.pdf",
    24: "24-herezniak2015.pdf",
    25: "25-ijchm-05-2025-0666en.pdf",
    26: "26-ijerph-19-15330-v4.pdf",
    27: "27-ijtc-06-2021-0119.pdf",
    28: "28-ijtc-08-2018-0061.pdf",
    29: "29-jamr-05-2018-0039.pdf",
    30: "30-jima-10-2019-0209.pdf",
    31: "31-Journal of Tourism Research - 2015 - Oguztimur - Synthesis of City Branding Literature 1988 2014 as a Research Domain.pdf",
    32: "32-jpmd-03-2023-0032.pdf",
    33: "33-jpmd-06-2024-0058.pdf",
    34: "34-jpmd-07-2023-0077.pdf",
    35: "35-jpmd-10-2018-0074.pdf",
    36: "36-kim-choe-2024-which-destination-brands-among-nation-city-and-event-brands-benefit-from-hosting-mega-events-before-after.pdf",
    37: "37-lucarellibrandequity2012.pdf",
    38: "38-mariutti2019.pdf",
    39: "39-palgrave.crr.1540223.pdf",
    40: "40-pb.2010.9.pdf",
    41: "41-pb.2011.5.pdf",
    42: "42-pb.2014.2.pdf",
    43: "43-pb.2014.3.pdf",
    44: "44-pb.2015.20.pdf",
    45: "National Place Marketing Monitor (English questionnaire)",
    46: "46-s10708-026-11675-8.pdf",
    47: "47-s41254-020-00194-z.pdf",
    48: "48-s43762-025-00208-7.pdf",
    49: "49-S0001691826010620-Multimodal-emotional-arousal-in-city-image-promotional-videos-A-comparative-analysis-using-self-report-and-electrodermal-activity.pdf",
    50: "50-S0149718923000046-Bigs-in-Blue-Police-officer-mentoring-for-middle-school-students-Building-trust-and-understanding-through-structured-programming.pdf",
    51: "51-S0264275124005237-Would-City-Brand-Effectiveness-Measurement-System-CBEMS-work-in-practice-Viewpoints-of-six-European-cities.pdf",
    52: "52-S1447677026001506-When-destinations-feel-like-me-How-feeling-at-one-with-a-destination-encourages-revisit-intention.pdf",
    53: "53-S0264275118310333-Immigrant-attraction-through-place-branding-Evidence-of-city-level-effectiveness-from-Canada-s-London.pdf",
    54: "54-Shock and Vibration - 2021 - Vahabian - Explain the Components of Urban Branding Emphasizing the Dimensions of Tourism.pdf",
    55: "55-Social impacts of mega-events a systematic narrative review and research agenda.pdf",
    56: "56-zenker2011.pdf",
    57: "57-S026427512031427X-Measuring-the-effectiveness-of-city-brand-strategy-In-search-for-a-universal-evaluative-framework.pdf",
    58: "58-S0261517716301832-Differences-in-the-city-branding-of-European-capitals-based-on-online-vs-offline-sources-of-information.pdf",
}

EXCLUSIONS = {
    20: "Excluded in the consolidated prior screening register.",
    22: "Duplicate of Article 21; excluded in the prior screening.",
    29: "Nonprofit-organization branding rather than place/city branding.",
    30: "Halal vaccination purchase intentions; no city-branding measurement relevance.",
    50: "Police mentoring program evaluation; not a city-branding study.",
}


rows: list[list[object]] = []


def add(
    article: int,
    indicator: str,
    wording: str | None = None,
    scale: str = "Not stated",
    location: str = "Not stated",
    notes: str = "",
) -> None:
    rows.append(
        [
            article,
            indicator,
            wording if wording is not None else indicator,
            scale,
            SOURCES[article],
            location,
            notes,
        ]
    )


def add_labels(article: int, labels: list[str], scale: str, location: str, notes: str) -> None:
    for label in labels:
        add(article, label, label, scale, location, notes)


# Articles 1 and 4/58: source tables reproduced in locally recoverable originals.
article_1_items = [
    ("Attitude toward the brand — AB1", "Feeling identified", "Attitude toward the brand"),
    ("Attitude toward the brand — AB2", "I like it", "Attitude toward the brand"),
    ("Attitude toward the brand — AB3", "Fulfilling needs", "Attitude toward the brand"),
    ("Attitude toward the brand — AB4", "Negative opinion", "Attitude toward the brand"),
    ("Attitude toward the brand — AB5", "Inadequate quality", "Attitude toward the brand"),
    ("Brand image — BI1", "Own identity", "Brand image"),
    ("Brand image — BI2", "Interesting brand", "Brand image"),
    ("Brand image — BI3", "Tourist image type", "Brand image"),
    ("Brand awareness — BA1", "Easy to recognize", "Brand equity / awareness"),
    ("Brand awareness — BA2", "First to come to mind", "Brand equity / awareness"),
    ("Brand awareness — BA3", "Unique in my mind", "Brand equity / awareness"),
    ("Brand loyalty — BL1", "Encouraging visit", "Brand equity / loyalty"),
    ("Brand loyalty — BL2", "Visit in the future", "Brand equity / loyalty"),
    ("Brand loyalty — BL3", "Positive aspects", "Brand equity / loyalty"),
    ("Perceived quality — BQ1", "Better quality than others", "Brand equity / perceived quality"),
    ("Perceived quality — BQ2", "One of the best", "Brand equity / perceived quality"),
    ("Perceived quality — BQ3", "Consistent quality", "Brand equity / perceived quality"),
    ("Global brand equity — BE1", "Worth visiting", "Brand equity / global"),
    ("Global brand equity — BE2", "Liking identification", "Brand equity / global"),
    ("Brand preference — BP1", "Superior image", "Brand preference"),
    ("Brand preference — BP2", "Visit preference", "Brand preference"),
    ("Brand preference — BP3", "First choice", "Brand preference"),
]
for indicator, wording, construct in article_1_items:
    note = f"Exact table wording; construct: {construct}."
    if indicator.endswith(("AB4", "AB5")):
        note += " Negatively worded item; the authors later removed it because its loading was below 0.60."
    add(1, indicator, wording, "11-point Likert: 0 = strongly disagree; 10 = strongly agree", "Table 2, PDF p. 6", note)

article_58_items = [
    ("Attitude towards the brand — AB1", "Feeling identified", "Attitude towards the brand"),
    ("Attitude towards the brand — AB2", "I like it", "Attitude towards the brand"),
    ("Attitude towards the brand — AB3", "Fulfilling needs", "Attitude towards the brand"),
    ("Attitude towards the brand — AB4", "Positive opinion", "Attitude towards the brand"),
    ("Attitude towards the brand — AB5", "Adequate quality", "Attitude towards the brand"),
    ("Brand image — BI1", "Own identity", "Brand image"),
    ("Brand image — BI2", "Interesting brand", "Brand image"),
    ("Brand image — BI3", "Tourist image type", "Brand image"),
    ("Brand awareness — AW1", "Easy to recognize", "Brand equity / awareness"),
    ("Brand awareness — AW2", "First to come to mind", "Brand equity / awareness"),
    ("Brand awareness — AW3", "Unique in my mind", "Brand equity / awareness"),
    ("Brand loyalty — LO1", "Encouraging visit", "Brand equity / loyalty"),
    ("Brand loyalty — LO2", "My preferred choice", "Brand equity / loyalty"),
    ("Brand loyalty — LO3", "Positive aspects", "Brand equity / loyalty"),
    ("Perceived quality — PQ1", "Better quality than other", "Brand equity / perceived quality"),
    ("Perceived quality — PQ2", "One of the better", "Brand equity / perceived quality"),
    ("Perceived quality — PQ3", "Consistent quality", "Brand equity / perceived quality"),
    ("Brand equity — BE1", "Worth visiting", "Brand equity"),
    ("Brand equity — BE2", "Liking identification", "Brand equity"),
    ("Brand preference — BP1", "Superior image", "Brand preference"),
    ("Brand preference — BP2", "Visit preference", "Brand preference"),
    ("Brand preference — BP3", "First choice", "Brand preference"),
]
for article in (4, 58):
    for indicator, wording, construct in article_58_items:
        add(article, indicator, wording, "11-point Likert: 0 = total disagreement; 10 = total agreement", "Table 2, PDF p. 6", f"Exact table wording; construct: {construct}. Repeated instrument retained without deduplication.")

# Article 2: source-explicit destination-brand-equity dimensions from the prior source review.
add_labels(2, ["Destination brand awareness", "Destination brand image", "Perceived quality", "Perceived value", "Destination brand loyalty", "Destination brand experience", "Destination brand social value"], "Multi-item Likert scale", "Measurement model / scale tables", "Source-explicit construct label; individual item wording was not recoverable, so no item text has been inferred.")

# Article 5: the paper's stated semantic-network measurement objects.
add_labels(5, ["City brand associations", "Association co-occurrence", "Semantic network ties", "Association centrality", "Network structure"], "Coded semantic-network measure", "Method / city-brand network model", "Source-explicit analytic object from the prior source review; not a questionnaire item.")

# Article 6: exact resident and tourist scale items from Tables 3 and 4.
resident_items = {
    "Municipal Facilities": ["Low air pollution", "Well lighted at night", "Good public transportation", "Caring for older people", "Well maintained streets and sidewalks", "Easy to communicate with municipality officials"],
    "Leisure": ["Tourism facilities (restaurants, parks)", "Near major city", "Near major highways", "Disco techs and night clubs", "Youth clubs (scouts, etc.)"],
    "Security": ["Quiet", "Safe", "A low crime rate", "Not crowded"],
    "Public Services": ["Enough bank branches", "Enough post-office branches", "Enough medical facilities"],
}
tourist_items = {
    "Caring": ["Green spaces", "Clean", "Well lighted at night", "More than enough public parks", "Well maintained streets and sidewalks"],
    "Tourism and Recreation": ["Tourism facilities (restaurants, parks)", "Historical sites", "Heritage", "Cultural activities", "Recreational facilities"],
    "Security": ["Quiet", "Safe", "A low crime rate"],
    "Public Services": ["Enough bank branches", "Enough post-office branches", "Enough medical facilities"],
    "Leisure and Entertainment": ["Sport and country clubs.", "Disco techs and night clubs", "Youth clubs (scouts, etc.)"],
}
for construct, items in resident_items.items():
    for item in items:
        add(6, f"Residents — {item}", item, "Summated rating scale", "Table 3, PDF p. 4", f"Exact retained resident item; factor: {construct}.")
for construct, items in tourist_items.items():
    for item in items:
        add(6, f"Tourists — {item}", item, "Summated rating scale", "Table 4, PDF p. 4", f"Exact retained tourist item; factor: {construct}.")

# Source-explicit conceptual and measurement labels recovered from the prior article reviews.
summary_groups = {
    13: (["Medical tourism", "Medical services", "Tourism services", "City brand positioning"], "Conceptual framework / applied indicators", "Framework and results"),
    14: (["Mission", "Project", "Euphoria", "Information"], "Semiotic image scale", "Semiotic image-scale quadrants"),
    15: (["Place and facilities", "Opportunities", "Residents and culture", "MICE city brand orientation", "Brand citizenship behavior"], "Multi-item survey / factor analysis", "Factor solution"),
    18: (["Place brand equity", "Brand awareness", "Brand associations / image", "Perceived quality", "Brand loyalty / attachment"], "Conceptual measurement framework", "Conceptual discussion"),
    19: (["City image", "Cognitive image", "Affective image", "Overall image"], "Multi-item image scale", "Measurement model"),
    21: (["Destination image", "Cognitive image", "Affective image", "First-time visitor image", "Repeat visitor image"], "Survey / group comparison", "Scale and results tables"),
    23: (["City brand item difficulty", "Respondent endorsement level", "Item fit", "Person fit"], "Rasch measurement model", "Rasch model tables"),
    24: (["City brand strategy objectives", "Effectiveness indicators", "Outputs", "Outcomes", "Impacts"], "City-brand strategy evaluation framework", "Effectiveness-indicator framework"),
    25: (["Culinary Brand Experience", "Brand Equity", "Experiential Value", "Cultural Competence"], "23 retained items; Likert scale", "Appendix, p. 2079"),
    26: (["Image positioning", "Image recognition", "Satisfaction with tourism image", "Audience targeting", "Digital behavior"], "Survey / digital-behavior measures", "Figures 3–5 and 9–10, pp. 8–14"),
    27: (["State & Public Policies", "Territorial Brand for Development", "Local Development", "Infrastructure", "Tourism services", "Cultural heritage", "Safety", "Employment", "Public services", "Economic benefits"], "59-item survey; structural equation model", "Table 5, pp. 385–386"),
    28: (["Tourist Attractiveness", "Life Standard", "Safe & Pleasant Atmosphere", "Brand associations", "Brand personality traits", "Destination attributes", "Visit motivations", "Barriers to visiting", "Information sources"], "22-item scale plus open-ended measures", "Tables II, IV–VI, pp. 379–382"),
    31: (["Existing city branding measurement approaches", "City-branding research taxonomy", "Content analysis", "Inductive thematic analysis"], "Systematic review coding", "Tables 5–8, p. 363 onward"),
    32: (["Green City–Self Connection", "Green City Distinctiveness", "Green City Resident Identification", "Environmental Benefits", "Economic Benefits", "Social Benefits", "Protection", "Loyalty", "Advocacy"], "Multi-item Likert scale", "Appendix 2A, pp. 522–523"),
    33: (["Rational logic", "Institutional logic", "Political logic", "Cultural logic"], "Conceptual typology", "Table 1, p. 83"),
    34: (["Brand strength", "Perceived benefits", "Stakeholder involvement", "Place management", "Co-creation", "Social media engagement", "User-generated content", "Footfall", "Brand awareness"], "Interview questions / five-point observation scales", "Tables 1, 2 and 4, pp. 374–382"),
    35: (["Outputs", "Outcomes", "Impacts", "Throughputs", "Tangible branding outcomes", "Intangible branding outcomes", "Common framework of indicators", "Customizable city-specific indicators"], "Expert interviews / indicator framework", "Tables II–VII, pp. 552–561"),
}
for article, (labels, scale, location) in summary_groups.items():
    add_labels(article, labels, scale, location, "Source-explicit construct, dimension, or indicator label documented in the prior review of the original article; not expanded into unverified item wording.")

# Article 36: item concepts and dimensions explicitly documented in the source review.
for construct, labels in {
    "Brand Awareness": ["Reputation", "Fame", "Recall"],
    "Brand Image": ["Attractiveness", "Excitement", "Authenticity", "Favorable perceptions"],
    "Perceived Quality": ["Tourism experience", "Tourism offerings", "Safety", "Overall quality"],
    "Brand Loyalty": ["Visiting", "Future intentions", "Recommendations", "Preferred destination"],
}.items():
    for label in labels:
        add(36, f"{construct} — {label}", label, "7-point Likert; three-wave longitudinal survey", "Appendices 1–3, pp. 576–578", f"Source-reviewed item concept; construct: {construct}. The article reports 16 items but appendices list 17.")

# Article 37: exact framework labels reported in the source.
for construct, labels in {
    "City Brand Elements": ["History & Heritage", "Artifacts & Spatial Planning", "Events & Activities", "Processes & Institutions", "Graphics & Symbols"],
    "City Brand Measurement": ["Qualitative", "Quantitative", "Mixed Methods"],
    "City Brand Impact": ["Identity–Image", "Socio-Political", "Economic"],
}.items():
    for label in labels:
        add(37, f"{construct} — {label}", label, "Conceptual framework", "Tables I–III, pp. 236–239; Figure 1, p. 240", f"Exact framework label; dimension: {construct}.")

# Article 38.
add_labels(38, ["Overall Satisfaction", "Perceived Reputation Abroad"], "Multi-item resident survey", "Tables II–III, pp. 144–146", "Source-explicit empirical factor.")
add_labels(38, ["Football", "Nature", "Crime", "Politics", "Culture", "Agribusiness"], "Association elicitation / coding", "Image-association results", "Exact country-image association reported in the source review.")

# Article 39 is retained because the later consolidated register superseded the earlier exclusion comment.
add_labels(39, ["Excitement", "Sincerity", "Competence", "Sophistication"], "Brand personality rating scale", "Final factor solution", "Source-explicit retained dimension. Earlier screening commentary suggested exclusion, but the later consolidated register retained Article 39; conflict noted in Article Register.")

# Articles 40–44.
add_labels(40, ["Visitor numbers", "Visitor spending", "Community engagement", "Stakeholder attitudes"], "Mixed-method case evidence", "Case-study outcomes", "Source-explicit measured outcome from the Belfast case.")
add_labels(41, ["Citizen Equity", "Citizen Satisfaction", "Resident Migration Scale (ReMis)", "Place identification", "Trust", "Commitment", "Brand Awareness", "Brand Image", "Brand Value Drivers", "Place Brand Equity"], "Conceptual inventory of measures", "Customer-centric and brand-centric approaches", "Exact proposed measurement construct.")
add_labels(42, ["Harbor", "Elbe", "Alster", "City at the Waterfront", "Beautiful", "Reeperbahn", "Bars & Restaurants", "Cultural Offerings", "Multicultural", "Major City", "Open & Tolerant", "Bad Weather", "Industry"], "Advanced Brand Concept Map; presence, centrality, linkage strength, favorability and importance", "Figures 3–4, pp. 163–164", "Exact association appearing in the Hamburg empirical maps; not merely the method name.")
add_labels(43, ["Sales growth", "Export performance", "Market access", "Marketing cost savings", "Awareness", "Reputation", "Common identity", "Brand adoption", "Stakeholder cooperation", "Network formation", "Shared promotion", "Tourism growth", "Business sustainability", "Regional development"], "Stakeholder interviews plus secondary statistics", "Tables 1–2, pp. 150–153", "Source-explicit place-brand equity outcome.")
add_labels(44, ["Excitement", "Sincerity", "Competence", "Sophistication", "Ruggedness", "City attractiveness", "Safety", "Innovativeness"], "Open-ended descriptor elicitation and semantic coding", "Table 2, p. 54", "Source-explicit personality dimension or additional city-specific category.")

# Article 45: import every pre-existing source-faithful questionnaire row, including nested Q26 options.
prior_source = PRIOR if PRIOR.exists() else OUT_FILE
if not prior_source.exists():
    raise FileNotFoundError(f"Required prior extraction not found: {PRIOR} or {OUT_FILE}")
prior_wb = load_workbook(prior_source, read_only=True, data_only=True)
prior_ws = prior_wb["Indicator Coding"]
for values in prior_ws.iter_rows(min_row=2, values_only=True):
    if values[0] != 45:
        continue
    rows.append(list(values[:7]))
prior_wb.close()

# Articles 46–52.
add_labels(46, ["History", "Politics", "Aesthetics", "Recreation", "Tourism"], "Relative keyword frequency", "Semantic categories; Table 2, p. 13", "Exact semantic category used for official-versus-public comparison.")
add(46, "Semantic Dissonance Gap", "Semantic Dissonance Gap", "Calculated gap between official and public relative keyword frequencies", "Method / Table 2, p. 13", "Exact named metric.")
add_labels(46, ["Recreational Shift", "Aesthetic Erosion", "Functional Invisibility"], "Pattern classification", "Results", "Exact named dissonance pattern.")
add_labels(47, ["City Citizenship Behavior", "Civic involvement", "Consultation", "Participation in local governance", "Participation in Promotion", "Recommendations", "Positive word-of-mouth", "Sharing city-related content online"], "7 survey items across two factors", "Measurement model", "Source-reviewed construct or item concept; no unverified sentence wording added.")
add_labels(48, ["Awareness", "Experience", "Loyalty", "Satisfaction", "Attachment", "Spatial centrality", "Familiarity", "Safety", "Transportation", "Public services", "Shopping", "Employment opportunities", "Emotional attachment"], "48-item survey / spatial indicators", "Table 1, pp. 5–6", "Source-explicit construct or example indicator from the 48-item table; omitted items were not reconstructed without source text.")
add_labels(49, ["Self-reported emotional arousal", "Electrodermal activity", "Skin conductance response", "Promotional video format", "Emotional response over time"], "Self-report plus physiological signal", "Methods and results", "Source-explicit measurement channel or response measure.")
add_labels(51, ["Key measures", "Strategy-dependent impact measures", "Supporting measures", "Adaptive Measurement Frame", "Implementation barriers", "Practitioner recommendations"], "Practitioner interviews / CBEMS application review", "Figure 1, p. 2 and results", "Source-explicit CBEMS implementation component.")
add_labels(52, ["Destination personality", "Actual self-congruity", "Ideal self-congruity", "Memorable tourism experiences", "Place attachment", "Revisit intention", "Feeling at one with a destination"], "Multi-item survey / structural model", "Measurement model", "Source-explicit construct from the article's model.")

# Article 53: exact 28-item seven-factor table from the locally recoverable PDF.
article_53 = {
    "Traditional Promotional Efforts (PROM)": ["Logo or Slogan", "Traditional Advertising", "Online Content", "News Coverage"],
    "Recreation and Natural Environment (REC)": ["Outdoor Recreation Activities", "Organized Rec Activities", "Greenspace", "Access to water", "Beauty of the Natural Environment"],
    "Cultural (CULT)": ["Diversity and Multiculturalism", "Cultural Organizations", "Cultural Opportunities"],
    "Urbanity (URBAN)": ["Urban Design", "Population size and density", "Energy, Atmosphere, or Buzz", "Urban Image of the City"],
    "Local Economy (ECON)": ["Current Economic Conditions", "Employment Opportunities", "Quality and Availability of Jobs", "Future Economic Conditions"],
    "Housing (HOUSE)": ["Overall Cost of Living", "Cost of Housing", "Quality of Housing", "Businesses that Operate in the City"],
    "Social Offerings (SOC)": ["Population of Similar Age", "Vibrant Nightlife", "Good Place to Make Friends", "Number of Singles"],
}
for construct, labels in article_53.items():
    for label in labels:
        add(53, f"{construct} — {label}", label, "7-point Likert: 1 = strongly disagree; 7 = strongly agree", "Table 2, PDF p. 5", f"Exact table wording; factor: {construct}.")
add_labels(53, ["Place favourability", "Place brand strength/power"], "7-point Likert", "Survey design, PDF p. 5", "Additional exact brand-image evaluation dimension.")

# Article 54: source-exact component and action labels in the locally recoverable article.
add_labels(54, ["Urban features", "Environment", "Politics", "Economy", "Society", "Culture", "Producing handcrafts", "Historical tourism", "Old bazaar", "Central square", "Radial and concentric city", "Development of infrastructures", "Participation of people", "Support of authorities", "Citizenship education", "Financial proposals", "Facilitating domestic and international capitals", "Advertising", "Attracting and preserving the staff and experts", "Attracting tourist and visitors", "Economic problems of the city", "Urban sociology", "Physical features of the city", "Equipment", "Arrangement and urban furniture", "Housing and construction", "Proper urban planning"], "Expert questionnaire / conceptual component", "Conclusion, PDF p. 5", "Exact phrase used as a city-branding component, requirement, or action; the published questionnaire items were not reproduced.")

# Article 55: categories and measurement signals from Table 1.
article_55 = {
    "Volunteering, education and skills": ["Volunteer motivations", "Volunteer satisfaction", "Perceptions of event-engendered training and upskilling", "Skill development", "Time spent volunteering after the event"],
    "Social cohesion, civic pride and social capital": ["Social cohesion", "Civic pride", "Social capital", "Community participation"],
    "Inclusion and diversity": ["Perceived tolerance of diversity", "Social inclusion", "Social media sentiment"],
    "Sport participation, infrastructure & health": ["Perceived community amenity attributable to sporting infrastructure", "Frequency of participation", "Re-engagement in grassroots sports", "Physical activity", "Access to community sporting infrastructure"],
    "Business & government networks": ["Extent of relationships", "Frequency of interaction post-event", "Strength of network ties"],
    "Destination branding (showcase effect)": ["Destination image", "Destination reputation", "Visitor sentiment", "Resident perceptions of brand equity", "Visitor perceptions of brand equity"],
    "Disaster preparedness": ["Awareness of event-related risks", "Perceptions of event-related risks", "Security concerns", "Trust in security officials"],
    "Accessibility and accessible tourism": ["Availability of accessible experiences", "Mobility access", "Vision access", "Hearing access", "Cognitive access"],
}
for construct, labels in article_55.items():
    for label in labels:
        add(55, f"{construct} — {label}", label, "Varies: survey, interview, focus group, case study, or digital trace", "Table 1, pp. 542–548", f"Exact or source-faithful measurement signal; impact category: {construct}.")

# Article 56: preserve the Table I inventory without deduplicating repeated elements.
article_56_inventory = [
    ("Baxter and Kerr (2010)", ["Brand personality", "Likes and dislikes"]),
    ("De Carlo et al. (2009)", ["Cultural offerings", "Brand symbols", "Brand personality"]),
    ("Hankinson (2005)", ["Economic", "Physical environment", "Activities and facilities", "Brand attitudes", "People"]),
    ("Herstein and Jaffe (2008)", ["Top of minds associations", "City's population aspects", "City's physical aspects"]),
    ("Kerr and Johnson (2005)", ["Positive and negative assets", "Festivals", "Tourist accommodation", "Sport/lifestyle", "Arts/crafts", "Industry/manufacturing"]),
    ("Laaksonen et al. (2006)", ["Nature", "Industry", "Culture", "Built environment", "Atmosphere"]),
    ("Lee and Jain (2009)", ["Strengths and weaknesses", "Psychological", "Functional", "Economic"]),
    ("Cheng and Taylor (2007)", ["Greenness", "Cultural and ethnic diversity", "Architecture", "Historical places", "Leisure time activities"]),
    ("Merrilees et al. (2009)", ["Nature", "Business creativity", "Shopping", "Brand (reputation)", "Intentions", "Transport", "Cultural activities", "Government services", "Social bonding"]),
    ("Parkerson and Saunders (2004)", ["Tangible elements", "Culture", "History", "Nightlife", "Shopping", "Infrastructure", "Housing", "Business", "Intangible elements", "Personality and emotional aspects"]),
    ("Prayag (2010a)", ["Top of minds associations", "Cognitive images", "Affective images", "Holistic images"]),
    ("Prayag (2010b)", ["Facilitators", "Augmented tourism product", "Activities and entertainment", "Climate and scenery", "Cultural and natural attractions", "Novelty and image of place"]),
    ("Trueman et al. (2007)", ["Positive assets", "Environment", "Location", "Architecture", "People", "Infrastructure", "Negative assets", "Cleanliness", "Crime", "Facilities"]),
    ("Vaidya et al. (2009)", ["Brand personality", "Culture/lifestyle", "People", "Place and infrastructure", "Traffic system/transportation", "Employment and business"]),
    ("Vanolo (2008)", ["Buzz", "Art", "Diversity", "Nightlife", "Public spaces", "Higher education"]),
    ("Wagner and Peters (2009)", ["Colour", "Emotion", "Picture"]),
    ("Zenker et al. (2009)", ["Urbanity and diversity", "Nature and recreation", "Job chances", "Cost efficiency"]),
    ("Zenker et al. (2010)", ["Top of minds associations"]),
]
for study, labels in article_56_inventory:
    for label in labels:
        add(56, f"{study} — {label}", label, "Literature inventory; method varies by cited study", "Table I, PDF pp. 6–7", f"Exact Table I brand dimension/element; cited study: {study}. Repetitions intentionally retained.")
for label in ["The presence", "The place", "The potential", "The pulse", "The people", "The prerequisites", "Business picture", "Cultural picture", "Historic picture", "Spatial picture", "Place characteristics", "Place inhabitants", "Place business", "Place quality", "Place familiarity"]:
    add(56, f"Place-brand category — {label}", label, "Conceptual category", "Table II, PDF p. 10", "Exact category label in the cross-framework comparison.")
for label in ["Positive–Negative", "Strong–Weak", "Common–Unique", "Tangible–Intangible", "Functional–Psychological"]:
    add(56, f"Brand-evaluation dimension — {label}", label, "Conceptual continuum", "Figure 2 and conceptual discussion, PDF pp. 8–9", "Exact conceptual dimension for evaluating place associations.")

# Article 57: source-exact CBEMS key measures, examples, categories, and prioritisation criteria.
article_57 = {
    "Awareness": ["Spontaneous brand awareness", "Aided brand awareness", "Top-of-mind brand awareness"],
    "Associations": ["Semantic profile", "Cognitive network"],
    "Satisfaction": ["Customer satisfaction index", "Net Promoter Score"],
    "Attachment": ["The Measure of Place Attachment Scale"],
    "Internal Support": ["Awareness and knowledge about the brand concept and its strategy", "Attitude towards the brand vision", "Approval of current brand strategy/activities"],
    "Brand Orientation": ["Orchestration", "Interaction", "Affect"],
}
for construct, labels in article_57.items():
    for label in labels:
        add(57, f"{construct} — {label}", label, "Key measure / indicator example", "Key measures, PDF pp. 9–10", f"Exact CBEMS example indicator; key-measure construct: {construct}.")
add_labels(57, ["Image and Reputation Measures", "City Product Measures", "Brand Community Measures", "Managing Organisation Measures"], "CBEMS measure area", "Figure 3 and discussion, PDF pp. 10–11", "Exact CBEMS measurement area.")
add_labels(57, ["Key measures", "Strategy-dependent impact measures", "Supporting measures"], "CBEMS tier", "Figure 2 and discussion, PDF pp. 9–11", "Exact CBEMS measure category.")
for criterion, wording in [
    ("Cost", "What is the estimated cost of obtaining information? Are the funds available?"),
    ("Time", "How much time is needed to obtain information?"),
    ("Clarity", "Is the indicator clear/understandable?"),
    ("Supportability", "Can the indicator be applied by the employees of the organisation or is external support necessary?"),
    ("Reliability/objectivity", "Is the indicator difficult to manipulate?"),
    ("Compliance", "Does the indicator reflect any of the objectives of the city brand strategy (CBS)?"),
    ("Urgency", "Is the indicator urgently needed to assess the effects of the CBS?"),
    ("Validity", "Does the indicator provide the information we are looking for?"),
    ("Resilience", "Can the indicator be measured repeatedly to compare the results over time?"),
    ("Timeliness", "Is the data for the calculation of indicator current and updatable?"),
]:
    add(57, f"Indicator prioritisation — {criterion}", wording, "0–10 points", "Table 4, PDF p. 12", "Exact feasibility or relevance criterion and support question.")


def contextualize_original_wording(row: list[object]) -> list[object]:
    """Turn abbreviated source labels into transparent, complete sentences.

    Some published tables provide only item fragments (for example, "Inadequate
    quality") rather than the full questionnaire stem. The exact fragment stays
    quoted, and the surrounding sentence supplies only verified context already
    present elsewhere in the row. This avoids presenting reconstructed language
    as verbatim questionnaire wording.
    """
    article = int(row[0])
    indicator = str(row[1]).strip()
    wording = str(row[2]).strip()
    unit = str(row[3]).strip()
    notes = str(row[6]).strip()

    if wording.endswith((".", "?", "!")):
        return row

    # Preserve longer source statements, adding punctuation only.
    if len(wording.split()) >= 10:
        row[2] = wording + "."
        return row

    if article in {1, 4, 58} and "11-point Likert" in unit:
        construct = indicator.split(" — ", 1)[0].lower()
        valence = "negative " if wording.lower() in {"negative opinion", "inadequate quality"} else ""
        row[2] = (
            f'The source lists "{wording}" as a {valence}survey item measuring '
            f"{construct}; respondents rated their agreement on an 11-point scale."
        )
        return row

    if "Nested response option" in notes:
        row[2] = (
            f'The questionnaire offers "{wording}" as a selectable response option '
            "for the desired city-image elements question."
        )
        return row

    if "Exact retained resident item" in notes or "Exact retained tourist item" in notes:
        population = "Residents" if "resident" in notes.lower() else "Tourists"
        factor = notes.split("factor:", 1)[1].strip().rstrip(".") if "factor:" in notes else "reported factor"
        row[2] = f'{population} rated the city on "{wording}" within the {factor} factor.'
        return row

    if "Exact table wording; factor:" in notes:
        factor = notes.split("factor:", 1)[1].strip().rstrip(".")
        row[2] = f'The survey measures perceptions of the city through "{wording}" within the {factor} factor.'
        return row

    if "Exact Table I brand dimension/element" in notes:
        row[2] = f'The reviewed study measures the city brand through "{wording}."'
        return row

    if "measurement signal" in notes:
        category = notes.split("impact category:", 1)[1].strip().rstrip(".") if "impact category:" in notes else "the reported impact category"
        row[2] = f'The review uses "{wording}" as a measurement signal for {category}.'
        return row

    if "city-branding component, requirement, or action" in notes:
        row[2] = f'The study identifies "{wording}" as a component, requirement, or action in urban branding.'
        return row

    if "Exact named metric" in notes:
        row[2] = f'The source names the metric "{wording}."'
        return row

    if "Exact named dissonance pattern" in notes:
        row[2] = f'The source identifies "{wording}" as a named semantic-dissonance pattern.'
        return row

    if "Exact country-image association" in notes:
        row[2] = f'The study records "{wording}" as a country-image association.'
        return row

    if "Exact semantic category" in notes:
        row[2] = f'The analysis codes "{wording}" as a semantic category in the official-versus-public comparison.'
        return row

    if "Hamburg empirical maps" in notes:
        row[2] = f'The empirical brand concept map includes "{wording}" as a city-brand association.'
        return row

    if "Exact proposed measurement construct" in notes:
        row[2] = f'The study proposes "{wording}" as a city-brand measurement construct.'
        return row

    if "Exact framework label" in notes:
        dimension = notes.split("dimension:", 1)[1].strip().rstrip(".") if "dimension:" in notes else "the framework"
        row[2] = f'The framework lists "{wording}" within the {dimension} dimension.'
        return row

    if notes.startswith("Exact"):
        row[2] = f'The source lists "{wording}" as the wording for {indicator}.'
        return row

    if "Source-explicit" in notes:
        if wording.casefold() == indicator.casefold():
            row[2] = f'The study measures "{wording}" as a construct, dimension, indicator, or outcome.'
        else:
            row[2] = f'The study measures "{wording}" within the {indicator} construct or dimension.'
        return row

    if "Source-reviewed construct or item concept" in notes:
        row[2] = f'The source review identifies "{wording}" as a construct or measurement item; the article did not supply fuller questionnaire wording.'
        return row

    if wording.casefold() == indicator.casefold():
        row[2] = f'The study includes "{wording}" as a measured item or dimension.'
    else:
        row[2] = f'The study includes "{wording}" as the measurement item or dimension labeled {indicator}.'
    return row


# Give every Original Wording cell a complete, source-transparent sentence.
rows = [contextualize_original_wording(row) for row in rows]

# Stable ordering by article while preserving source order within each article.
rows = sorted(enumerate(rows), key=lambda pair: (int(pair[1][0]), pair[0]))
rows = [row for _, row in rows]
counts = Counter(int(row[0]) for row in rows)


OUT_DIR.mkdir(parents=True, exist_ok=True)
wb = Workbook()
ws = wb.active
ws.title = "Indicator Coding"
ws.append(HEADERS)
for row in rows:
    ws.append(row)

navy = "17365D"
blue = "2F75B5"
light_blue = "D9EAF7"
light_gray = "F2F2F2"
orange = "FCE4D6"
green = "E2F0D9"
white = "FFFFFF"
thin_gray = Side(style="thin", color="D9E1F2")


def configure_print(sheet, print_area: str, repeat_header: bool = True) -> None:
    """Keep all table columns together in print/PDF previews."""
    sheet.sheet_properties.pageSetUpPr.fitToPage = True
    sheet.page_setup.orientation = "landscape"
    sheet.page_setup.paperSize = sheet.PAPERSIZE_LEGAL
    sheet.page_setup.fitToWidth = 1
    sheet.page_setup.fitToHeight = 0
    sheet.page_margins.left = 0.25
    sheet.page_margins.right = 0.25
    sheet.page_margins.top = 0.45
    sheet.page_margins.bottom = 0.45
    sheet.page_margins.header = 0.15
    sheet.page_margins.footer = 0.15
    sheet.print_area = print_area
    if repeat_header:
        sheet.print_title_rows = "1:1"
    sheet.oddFooter.center.text = "Page &P of &N"

for cell in ws[1]:
    cell.fill = PatternFill("solid", fgColor=navy)
    cell.font = Font(color=white, bold=True)
    cell.alignment = Alignment(horizontal="center", vertical="center", wrap_text=True)
    cell.border = Border(bottom=Side(style="medium", color=blue))
ws.row_dimensions[1].height = 32
ws.freeze_panes = "A2"
ws.sheet_view.showGridLines = False
ws.auto_filter.ref = f"A1:G{ws.max_row}"
widths = {"A": 11, "B": 40, "C": 46, "D": 30, "E": 56, "F": 28, "G": 62}
for col, width in widths.items():
    ws.column_dimensions[col].width = width
for row in ws.iter_rows(min_row=2):
    for cell in row:
        cell.alignment = Alignment(vertical="top", wrap_text=True)
        cell.border = Border(bottom=thin_gray)
    row[0].alignment = Alignment(horizontal="center", vertical="top")
table = Table(displayName="IndicatorCodingTable", ref=f"A1:G{ws.max_row}")
table.tableStyleInfo = TableStyleInfo(name="TableStyleMedium2", showRowStripes=True, showFirstColumn=False, showLastColumn=False)
ws.add_table(table)
configure_print(ws, f"A1:G{ws.max_row}")

# Article Register — one record for every numbered source, including zero-row and excluded cases.
reg = wb.create_sheet("Article Register")
reg_headers = ["Article #", "Data Source", "Prior Decision", "Indicator Rows", "Evidence Status", "Notes"]
reg.append(reg_headers)
for article in range(1, 59):
    if article in EXCLUSIONS:
        decision = "Exclude"
        status = "Screening record only"
        note = EXCLUSIONS[article]
    else:
        decision = "Include"
        if counts[article]:
            status = "Coded"
            note = "Exact item wording where source tables were recoverable; otherwise only source-explicit constructs/dimensions from the prior review were coded."
        else:
            status = "No verified item recovered"
            note = "No source-verifiable indicator wording was recoverable in the mounted originals or prior source notes; no placeholder item was fabricated."
    if article == 14:
        note += " Possible duplicate flag preserved."
    if article == 39:
        note += " Earlier article-level commentary suggested exclusion, but the later consolidated 58-article register retained it; the later register governs this workbook."
    reg.append([article, SOURCES[article], decision, counts[article], status, note])
for cell in reg[1]:
    cell.fill = PatternFill("solid", fgColor=navy)
    cell.font = Font(color=white, bold=True)
    cell.alignment = Alignment(horizontal="center", vertical="center", wrap_text=True)
reg.freeze_panes = "A2"
reg.sheet_view.showGridLines = False
for col, width in {"A": 11, "B": 75, "C": 16, "D": 15, "E": 25, "F": 70}.items():
    reg.column_dimensions[col].width = width
for row in reg.iter_rows(min_row=2):
    for cell in row:
        cell.alignment = Alignment(vertical="top", wrap_text=True)
        cell.border = Border(bottom=thin_gray)
    if row[2].value == "Exclude":
        for cell in row:
            cell.fill = PatternFill("solid", fgColor=orange)
    elif row[4].value == "No verified item recovered":
        for cell in row:
            cell.fill = PatternFill("solid", fgColor=light_gray)
reg_table = Table(displayName="ArticleRegisterTable", ref=f"A1:F{reg.max_row}")
reg_table.tableStyleInfo = TableStyleInfo(name="TableStyleMedium2", showRowStripes=True, showFirstColumn=False, showLastColumn=False)
reg.add_table(reg_table)
configure_print(reg, f"A1:F{reg.max_row}")

# Separate exclusion register, as requested.
exc = wb.create_sheet("Exclusion Register")
exc_headers = ["Article #", "Data Source", "Decision", "Reason", "Indicator Rows"]
exc.append(exc_headers)
for article, reason in EXCLUSIONS.items():
    exc.append([article, SOURCES[article], "Exclude", reason, counts[article]])
for cell in exc[1]:
    cell.fill = PatternFill("solid", fgColor=navy)
    cell.font = Font(color=white, bold=True)
    cell.alignment = Alignment(horizontal="center", vertical="center", wrap_text=True)
exc.freeze_panes = "A2"
exc.sheet_view.showGridLines = False
for col, width in {"A": 11, "B": 78, "C": 15, "D": 72, "E": 15}.items():
    exc.column_dimensions[col].width = width
for row in exc.iter_rows(min_row=2):
    for cell in row:
        cell.fill = PatternFill("solid", fgColor=orange)
        cell.alignment = Alignment(vertical="top", wrap_text=True)
        cell.border = Border(bottom=thin_gray)
exc_table = Table(displayName="ExclusionRegisterTable", ref=f"A1:E{exc.max_row}")
exc_table.tableStyleInfo = TableStyleInfo(name="TableStyleMedium9", showRowStripes=True, showFirstColumn=False, showLastColumn=False)
exc.add_table(exc_table)
configure_print(exc, f"A1:E{exc.max_row}")

# Concise method/read-me sheet.
readme = wb.create_sheet("Read Me", 0)
readme.sheet_view.showGridLines = False
readme.column_dimensions["A"].width = 30
readme.column_dimensions["B"].width = 105
readme.append(["CBAM Indicator Coding Workbook", None])
readme.merge_cells("A1:B1")
readme["A1"].fill = PatternFill("solid", fgColor=navy)
readme["A1"].font = Font(color=white, bold=True, size=16)
readme["A1"].alignment = Alignment(horizontal="left", vertical="center")
readme.row_dimensions[1].height = 30
readme_rows = [
    ("Scope", "58 numbered academic sources. Main sheet retains seven requested columns and one row per source-verifiable indicator, measurement item, attribute, association, or conceptual dimension."),
    ("No deduplication", "Repeated instruments and repeated labels are intentionally preserved within and across articles."),
    ("Exclusions", "Articles 20, 22, 29, 30, and 50 are kept only in the separate Exclusion Register, following the later consolidated screening record."),
    ("Evidence rule", "Original Wording uses the full published sentence when one is available. When a source table publishes only a fragment or label, the exact phrase is quoted inside a complete contextual sentence and Coding Notes identifies its status. Missing questionnaire language and page references were not invented."),
    ("Coverage", f"{len(rows):,} coded rows across {sum(1 for n in range(1,59) if counts[n] > 0)} numbered articles; {len(EXCLUSIONS)} excluded articles; {sum(1 for n in range(1,59) if n not in EXCLUSIONS and counts[n] == 0)} retained articles with no recoverable source-verifiable row."),
    ("Article 14", "Possible-duplicate flag preserved in Article Register; its screening decision remains Include."),
    ("Article 39", "An earlier article-level comment suggested exclusion, but the later consolidated 58-article screening register retained it. The later decision is applied and the conflict is documented."),
    ("Article 45", "All 88 questionnaire questions plus 26 nested desired-image response options are preserved as 113 rows from the prior source-faithful extraction."),
    ("Verification", "Page/table locations are supplied only when present in the recovered source or prior source review. 'Not stated' means the location could not be verified."),
]
for key, value in readme_rows:
    readme.append([key, value])
for row in readme.iter_rows(min_row=2, max_col=2):
    row[0].fill = PatternFill("solid", fgColor=light_blue)
    row[0].font = Font(bold=True, color=navy)
    for cell in row:
        cell.alignment = Alignment(vertical="top", wrap_text=True)
        cell.border = Border(bottom=thin_gray)
readme.freeze_panes = "A2"
configure_print(readme, f"A1:B{readme.max_row}", repeat_header=False)

# Visual cues in Article Register.
reg.conditional_formatting.add(
    f"D2:D{reg.max_row}",
    FormulaRule(formula=["D2=0"], fill=PatternFill("solid", fgColor=light_gray)),
)
reg.conditional_formatting.add(
    f"D2:D{reg.max_row}",
    FormulaRule(formula=["D2>0"], fill=PatternFill("solid", fgColor=green)),
)

wb.calculation.fullCalcOnLoad = True
wb.calculation.forceFullCalc = True
wb.calculation.calcMode = "auto"
wb.save(OUT_FILE)
print(f"WROTE {OUT_FILE}")
print(f"ROWS {len(rows)}")
print(f"ARTICLES_WITH_ROWS {sum(1 for n in range(1,59) if counts[n] > 0)}")
print(f"ZERO_INCLUDED {sorted(n for n in range(1,59) if n not in EXCLUSIONS and counts[n] == 0)}")
