"""Build the Microsoft Excel database (.xlsx) from the 5 user CSV datasets + Indian Subcontinent supplement.

This script:
1. Reads the user-uploaded/cleaned CSV datasets from datasets/raw/ (handling cp1252/utf-8 safely).
2. Builds the newly researched Indian Subcontinent Supplemental Dataset
   (05_indian_subcontinent_supplement.csv & .xlsx), strictly scoped to the Indian subcontinent
   (India, Pakistan, Bangladesh, Nepal, Sri Lanka, Bhutan) using ICAR, TNAU Agritech, KVK, and FAO guidelines.
3. Saves each dataset as a standalone formatted Excel workbook in datasets/excel_db/.
4. Builds the unified plant_care_master_database.xlsx containing all 6 datasets plus
   Plant_Synonyms, Remedies_Lookup, and Country_Agro_Zones sheets.
"""

from __future__ import annotations

import csv
from pathlib import Path
from typing import Any

import openpyxl
from openpyxl.styles import Alignment, Font, PatternFill
from openpyxl.utils import get_column_letter

BASE_DIR = Path(__file__).resolve().parent.parent
RAW_DIR = BASE_DIR / "datasets" / "raw"
EXCEL_DIR = BASE_DIR / "datasets" / "excel_db"


def read_csv_safe(path: Path) -> tuple[list[str], list[list[Any]]]:
    for enc in ("utf-8-sig", "utf-8", "cp1252", "latin-1"):
        try:
            text = path.read_text(encoding=enc)
            break
        except UnicodeDecodeError:
            continue
    else:
        text = path.read_text(encoding="utf-8", errors="replace")

    rows = list(csv.reader(text.splitlines()))
    if not rows:
        return [], []
    headers = [h.strip() for h in rows[0]]
    parsed_rows: list[list[Any]] = []
    for row in rows[1:]:
        if not any(cell.strip() for cell in row):
            continue
        parsed_rows.append([coerce_cell(c) for c in row])
    return headers, parsed_rows


def coerce_cell(val: str) -> Any:
    s = val.strip()
    if s == "":
        return ""
    # Preserve IDs or dates
    if s.startswith("FARM") or s.startswith("SENS") or (len(s) == 10 and s[4] == "-" and s[7] == "-"):
        return s
    try:
        if "." not in s and "e" not in s.lower():
            return int(s)
    except ValueError:
        pass
    try:
        return float(s)
    except ValueError:
        return s


# Columns for 05_indian_subcontinent_supplement
SUPPLEMENT_HEADERS = [
    "country",
    "subregion",
    "agro_climatic_zone",
    "season",
    "crop_name",
    "crop_category",
    "soil_type",
    "soil_ph_min",
    "soil_ph_max",
    "soil_moisture_trigger_pct",
    "watering_frequency_days",
    "watering_amount_or_depth",
    "irrigation_method",
    "sunlight_requirement",
    "optimal_temp_c_min",
    "optimal_temp_c_max",
    "optimal_humidity_pct",
    "fertilizer_type",
    "fertilizer_schedule",
    "fertilizer_interval_days",
    "pruning_required",
    "pruning_interval_days",
    "pruning_method_and_season",
    "other_care_activities",
    "common_pests_diseases",
    "remedies_and_ipm",
    "sowing_window",
    "harvest_days",
    "data_source",
]


def build_indian_subcontinent_supplement_rows() -> list[list[Any]]:
    """Verified ICAR / TNAU Agritech / KVK / FAO Crop Calendar & AQUASTAT data (Indian Subcontinent only)."""
    return [
        # --- INDIA: CEREALS & STAPLES ---
        [
            "India", "North India", "Indo-Gangetic Plains", "Rabi (Winter)", "Wheat", "Cereal",
            "Loamy / Alluvial", 6.0, 7.5, 45.0, 18, "50-60 mm per irrigation (CRI, Tillering, Flowering, Milk)",
            "Surface / Sprinkler", "Full Sun (6-8 hrs)", 15, 25, 55,
            "Organic + NPK (100:50:40 kg/ha)", "50% N + full P&K basal; 50% N split at CRI (21 DAS) & flowering", 25,
            "No", 0, "Not required for grain wheat; rogue off-types at heading",
            "Weed control at 30 DAS; monitor rust after winter rain; stop irrigation 15 days before harvest",
            "Aphids, Yellow/Brown Rust, Loose Smut",
            "Seed treatment with Trichoderma/Carboxin; spray Neem oil or Imidacloprid for aphids at ETL; Propiconazole for rust",
            "Nov - Dec", 125, "ICAR / FAO Crop Calendar",
        ],
        [
            "India", "South India", "Southern Plateau & Coastal", "Kharif & Rabi", "Rice", "Cereal",
            "Clay / Clay Loam", 5.5, 7.0, 60.0, 4, "2.5-5 cm standing water (AWD); drain 10 days pre-harvest",
            "Flood / AWD / Drip", "Full Sun (6-8 hrs)", 22, 34, 75,
            "Organic + NPK (120:40:40 kg/ha)", "50% N + 100% P&K basal; 25% N at tillering (25 DAT) & 25% at panicle initiation (45 DAT)", 20,
            "No", 0, "Not applicable; trim leaf tips only if transplanting tall seedlings",
            "Maintain 2 cm water film 3 DAT; apply Leaf Color Chart (LCC) for N top-dressing; install pheromone traps",
            "Stem Borer, Brown Planthopper, Blast, Bacterial Leaf Blight",
            "Light/pheromone traps (5/acre) for stem borer; Bt/Neem oil 3%; Tricyclazole or Pseudomonas fluorescens for blast",
            "Jun - Jul (Kharif) / Dec - Jan (Rabi)", 120, "ICAR / TNAU Agritech",
        ],
        [
            "India", "North India", "Upper Gangetic & Himalayan Foothills", "Kharif (Monsoon)", "Rice", "Cereal",
            "Clay Loam / Alluvial", 5.5, 7.2, 58.0, 5, "2.5-5 cm AWD irrigation; critical at panicle initiation & flowering",
            "Canal / Tubewell / AWD", "Full Sun (6-8 hrs)", 22, 35, 72,
            "Organic + NPK (120:60:40 kg/ha)", "Basal P&K + 50% N; split N at 21 DAT and 42 DAT", 21,
            "No", 0, "Not applicable for paddy",
            "Zinc sulfate 25 kg/ha basal in zinc-deficient soils; drain field 7-10 days before harvest",
            "Stem Borer, Leaf Folder, Sheath Blight",
            "Release Trichogramma japonicum; Neem seed kernel extract 5%; Carbendazim/Validamycin for sheath blight at ETL",
            "Jun - Jul", 125, "ICAR / FAO Crop Calendar",
        ],
        [
            "India", "South India", "Deccan & Southern Plains", "Kharif / Rabi", "Maize", "Cereal",
            "Loamy / Red Loamy", 5.8, 7.5, 42.0, 8, "45-50 mm every 7-10 days; critical at knee-high, tasseling, silking",
            "Drip / Furrow / Sprinkler", "Full Sun (6-8 hrs)", 20, 32, 65,
            "Organic + NPK (135:62.5:50 kg/ha)", "25% N + 100% P&K basal; 50% N at knee-high (25-30 DAS); 25% N at tasseling", 25,
            "No", 0, "Not practiced for grain maize; remove severely diseased lower leaves only",
            "Earthing up at 30 DAS to prevent lodging; inter-cultivation; avoid waterlogging at seedling stage",
            "Fall Armyworm, Stem Borer, Turcicum Leaf Blight",
            "Whorl application of Neem oil / Metarhizium / Emamectin benzoate for Fall Armyworm; Mancozeb for blight",
            "Jun - Jul / Oct - Nov", 110, "ICAR / TNAU Agritech",
        ],
        [
            "India", "West India", "Semi-Arid Rajasthan & Gujarat", "Kharif (Monsoon)", "Millets (Bajra/Jowar)", "Cereal",
            "Sandy / Sandy Loam", 6.0, 8.0, 28.0, 12, "35-40 mm only during prolonged dry spell at booting & grain-fill",
            "Rainfed / Sprinkler", "Full Sun (7-9 hrs)", 25, 38, 45,
            "FYM + Low-to-Moderate NPK (60:30:20 kg/ha)", "50% N + 100% P&K basal; 50% N top-dress at 25-30 DAS with rain/irrigation", 30,
            "No", 0, "Not required; thin crowded seedlings at 15 DAS for spacing",
            "Intercropping with pulses; gap filling at 10 DAS; bird scaring during grain maturity",
            "Downy Mildew, Ergot, Shoot Fly",
            "Metalaxyl seed treatment for downy mildew; early sowing & Neem spray for shoot fly",
            "Jun - Jul", 90, "ICAR-IIMR / FAO",
        ],
        [
            "India", "Central India", "Malwa & Vindhyan Plateau", "Rabi & Kharif", "Pulses (Chickpea/Pigeonpea)", "Pulse",
            "Loamy / Black Cotton", 6.0, 7.8, 32.0, 15, "Light irrigation (35-40 mm) at branching & pod-filling; avoid excess water",
            "Rainfed / Sprinkler", "Full Sun (6-8 hrs)", 18, 30, 50,
            "Rhizobium + Low-N, High-P (20:50:20 kg/ha + Sulfur)", "Full basal application with Rhizobium & PSB seed inoculation", 45,
            "Yes", 35, "Nipping/pinching terminal buds at 30-35 DAS in chickpea to boost lateral branching & pod set",
            "Seed inoculation with Rhizobium; sulfur/zinc basal for nodulation; install bird perches & pheromone traps",
            "Pod Borer (Helicoverpa), Wilt, Aphids",
            "HaNPV / Bt spray + Neem seed kernel extract 5% for pod borer; Trichoderma viride soil drench for wilt",
            "Oct - Nov (Chickpea) / Jun - Jul (Pigeonpea)", 115, "ICAR-IIPR",
        ],
        # --- INDIA: CASH & PLANTATION CROPS ---
        [
            "India", "South India", "Black Soil & Deccan Zone", "Kharif", "Cotton", "Fiber / Cash",
            "Clay / Black Loamy", 6.0, 8.0, 40.0, 12, "50 mm every 10-15 days; critical at flowering & boll formation",
            "Drip / Furrow", "Full Sun (7-9 hrs)", 22, 35, 60,
            "Organic + NPK (80:40:40 to 120:60:60 kg/ha)", "50% N + full P&K basal; 50% N at squaring/flowering (45 DAS) + 2% DAP foliar spray", 30,
            "Yes", 80, "Topping (removal of terminal shoot tip) at 75-90 DAS to stop vertical excess and boost boll development",
            "Install pheromone traps (5/acre) for pink bollworm; avoid water stagnation; defoliation check pre-picking",
            "Pink Bollworm, Whiteflies, Aphids, Leaf Curl Virus",
            "Yellow sticky traps for whiteflies; Neem oil 10000 ppm / Bt; remove & destroy rosette flowers",
            "May - Jul", 145, "ICAR-CICR / TNAU Agritech",
        ],
        [
            "India", "North India", "Sub-Tropical Sugarcane Belt (UP/Punjab)", "Spring / Autumn", "Sugarcane", "Cash Crop",
            "Loamy / Clay Loam", 6.0, 7.8, 50.0, 8, "50-60 mm every 7-10 days (5-7 days in light soil); stop 21 days pre-harvest",
            "Furrow / Drip Fertigation", "Full Sun (7-9 hrs)", 20, 36, 65,
            "FYM + NPK (275:62.5:112.5 kg/ha)", "Full P basal; split N & K at planting, tillering (30-60 d), and grand growth (90-120 d)", 30,
            "Yes", 60, "Detrashing (removing dry lower leaves) at month 5 (150 d) & month 7 (210 d) for airflow & pest control",
            "Trash mulching to conserve moisture; earthing up at 120 DAS; propping/tying canes to prevent lodging",
            "Early Shoot Borer, Mealybugs, Red Rot",
            "Trash mulching + release Trichogramma chilonis for borers; detrashing + Neem oil for mealybugs; disease-free setts for red rot",
            "Feb - Mar / Oct", 300, "ICAR-IISR / TNAU Agritech",
        ],
        [
            "India", "Central India", "Madhya Pradesh & Vidarbha", "Kharif", "Soybean", "Oilseed / Pulse",
            "Clay Loam / Black Vertisol", 6.0, 7.5, 40.0, 10, "40-45 mm critical at flowering & pod filling; ensure drainage during monsoon",
            "Rainfed / Sprinkler", "Full Sun (6-8 hrs)", 22, 32, 65,
            "Rhizobium + NPK (20:60:40 kg/ha + Sulfur 20 kg/ha)", "Full basal application with Bradyrhizobium & PSB seed treatment", 40,
            "No", 0, "Not required; rogue virus-infected yellow mosaic plants early",
            "Ridge and furrow planting for drainage; inter-cultivation at 20 & 35 DAS",
            "Girdle Beetle, Tobacco Caterpillar, Yellow Mosaic Virus",
            "Yellow sticky traps for whitefly vector; Bt or Chlorantraniliprole at ETL; Neem oil 3% for defoliators",
            "Jun - Jul", 105, "ICAR-IISR Indore",
        ],
        [
            "India", "West India", "Gujarat & Saurashtra / Andhra", "Kharif / Summer", "Groundnuts", "Oilseed",
            "Sandy Loam / Well-drained", 6.0, 7.2, 35.0, 10, "40 mm every 8-12 days; critical at pegging & pod development",
            "Sprinkler / Furrow", "Full Sun (6-8 hrs)", 24, 34, 55,
            "FYM + NPK (25:50:75 kg/ha) + Gypsum 400 kg/ha", "Full NPK basal; top-dress Gypsum at pegging (40-45 DAS) around root zone", 35,
            "No", 0, "Not applicable; do not disturb soil after pegging starts",
            "Earthing up at 35-40 DAS before pegging; apply calcium (gypsum) to prevent empty pods (pops)",
            "Tikka Leaf Spot, White Grub, Aphids",
            "Trichoderma seed treatment; Mancozeb/Carbendazim for Tikka spot; Neem oil for aphids",
            "Jun - Jul / Jan - Feb", 110, "ICAR-DGR / TNAU",
        ],
        [
            "India", "South India", "Western Ghats (Kerala/Karnataka/TN)", "Perennial", "Coffee", "Plantation",
            "Loamy / Forest Humus (Slightly Acidic)", 5.5, 6.5, 45.0, 14, "Blossom showers (25-40 mm) in Feb-Mar & backing showers 20 days later",
            "Sprinkler / Rainfed", "Filtered Shade (40-50% canopy)", 18, 28, 75,
            "Compost + NPK (120:90:120 kg/ha)", "Apply in 2-3 splits: pre-blossom (Mar), pre-monsoon (May), post-monsoon (Sep-Oct)", 90,
            "Yes", 180, "Handling & centering post-harvest (Jan-Mar): remove suckers, dead wood, crisscrossing branches",
            "Maintain two-tier shade trees (Dadaps/Silver Oak); mulch young bushes; lime soil if pH < 5.5",
            "Coffee Berry Borer, White Stem Borer, Leaf Rust",
            "Borer traps + clean harvesting; swab stems with Neem/lime; Bordeaux mixture 0.5% pre-monsoon for leaf rust",
            "Jun - Sep (Planting)", 270, "Coffee Board India / ICAR",
        ],
        [
            "India", "Northeast India", "Assam & North Bengal", "Perennial", "Tea", "Plantation",
            "Acidic Loamy", 4.5, 5.5, 50.0, 10, "Sprinkler irrigation during dry winter (Nov-Mar) to maintain soil moisture",
            "Rainfed / Overhead Sprinkler", "Partial Sun / Light Shade", 18, 30, 80,
            "Acidic Organic + NPK (120:50:120 kg/ha)", "Split applications during active flushing (Mar-Apr and Sep-Oct)", 60,
            "Yes", 365, "Skiffing annually & deep/light pruning every 3-4 years in Dec-Jan to maintain plucking table",
            "Shade tree lopping before monsoon; drainage channels to prevent root waterlogging",
            "Tea Mosquito Bug, Red Spider Mite, Blister Blight",
            "Neem/horticultural mineral oil for mites; pruning & Copper Oxychloride for blister blight",
            "Jun - Aug (Planting)", 365, "Tea Research Association (Tocklai)",
        ],
        [
            "India", "East India", "Gangetic West Bengal & Odisha", "Kharif (Pre-Monsoon)", "Jute", "Fiber",
            "Alluvial / Loamy", 6.0, 7.5, 50.0, 10, "40 mm pre-monsoon irrigation if dry; thrives in humid monsoon rains",
            "Rainfed / Surface", "Full Sun (6-8 hrs)", 24, 37, 80,
            "Organic + NPK (60:30:30 kg/ha)", "50% N + full P&K basal; 50% N top-dressed after weeding at 35 DAS", 35,
            "No", 0, "Not required; thin crowded plants at 20 DAS",
            "Weeding at 20 & 35 DAS; harvest at small pod stage (120 DAS) for best fiber; retting in clean flowing water",
            "Jute Semilooper, Hairy Caterpillar, Stem Rot",
            "Trichoderma seed treatment for stem rot; hand-pick egg masses; Neem/Bt spray for caterpillars",
            "Mar - May", 120, "ICAR-CRIJAF",
        ],
        # --- INDIA: VEGETABLES ---
        [
            "India", "North India", "Indo-Gangetic Plains", "Rabi (Winter)", "Potato", "Vegetable",
            "Sandy Loam / Loamy", 5.5, 6.8, 55.0, 7, "30-40 mm every 7-10 days; critical at stolonization & tuber bulking",
            "Furrow / Drip / Sprinkler", "Full Sun (6-8 hrs)", 14, 24, 65,
            "FYM 20 t/ha + NPK (150:80:100 kg/ha)", "50% N + full P&K at planting; 50% N at earthing up (25-30 DAP)", 30,
            "Yes", 85, "Dehaulming (cutting haulms/vines) 10-15 days before harvest to harden tuber skin",
            "Earthing up at 25-30 DAP to prevent tuber greening; stop irrigation 10 days before harvest",
            "Late Blight, Early Blight, Aphids",
            "Preventive Mancozeb/Cymoxanil spray in foggy weather for Late Blight; yellow sticky traps + Neem for aphids",
            "Oct - Nov", 100, "ICAR-CPRI Shimla",
        ],
        [
            "India", "South India", "Karnataka / AP / Maharashtra", "Kharif & Rabi", "Tomato", "Vegetable",
            "Well-drained Loamy / Red Loam", 6.0, 7.0, 50.0, 4, "Drip every 2-3 days or furrow every 4-5 days; consistent moisture prevents cracking",
            "Drip / Furrow", "Full Sun (6-8 hrs)", 18, 30, 65,
            "FYM 25 t/ha + NPK (120:80:80 kg/ha) + Calcium/Boron", "50% N + P&K basal; top-dress N at 30, 45, 60 DAT; Boron/Ca foliar spray at flowering", 15,
            "Yes", 14, "Staking & pruning lateral side-shoots (suckers) in indeterminate types; remove yellow lower leaves",
            "Mulching with black/silver plastic to conserve moisture & repel thrips; staking at 25-30 DAT",
            "Fruit Borer, Whiteflies, Leaf Curl Virus, Early/Late Blight",
            "Yellow sticky traps + pheromone traps; Neem oil 10000 ppm; Trichoderma soil application; Bt for fruit borer",
            "Jun - Jul / Oct - Nov", 95, "ICAR-IIHR / KVK",
        ],
        [
            "India", "South India", "Guntur / Telangana / Karnataka", "Kharif & Rabi", "Chilli", "Vegetable / Spice",
            "Well-drained Loamy / Black Loam", 6.0, 7.5, 45.0, 5, "Light irrigation every 5-7 days (drip every 2-3 days); avoid waterlogging",
            "Drip / Furrow", "Full Sun (6-8 hrs)", 20, 32, 60,
            "FYM 20 t/ha + NPK (100:50:50 kg/ha)", "Basal FYM + P&K + 30% N; split remaining N at 30, 60, and 90 DAT", 30,
            "Yes", 30, "Pinch early apical buds at 25 DAT for bushy canopy; remove diseased/yellow lower leaves",
            "Intercrop with onion/coriander; spray NAA/Boron to prevent flower drop",
            "Thrips, Mites (Murda leaf curl), Fruit Borer, Anthracnose",
            "Blue sticky traps for thrips; Neem oil + wettable sulfur for mites; Pseudomonas/Mancozeb for anthracnose",
            "Jun - Jul / Sep - Oct", 130, "ICAR-IIHR / TNAU KVK",
        ],
        [
            "India", "East India", "Bihar / Odisha / West Bengal", "Year-round (Peak Kharif/Rabi)", "Brinjal (Eggplant)", "Vegetable",
            "Loamy / Silt Loam", 5.8, 7.2, 48.0, 5, "Irrigate every 4-6 days in summer, 8-10 days in winter; maintain even moisture",
            "Furrow / Drip", "Full Sun (6-8 hrs)", 20, 32, 65,
            "FYM 20 t/ha + NPK (100:50:50 kg/ha)", "50% N + full P&K basal; 50% N split at 30 and 50 DAT", 25,
            "Yes", 30, "Remove lower older leaves touching soil and old unproductive shoots after first flush",
            "Stake heavy-fruiting varieties; pheromone traps (5/acre) for shoot & fruit borer",
            "Shoot and Fruit Borer, Little Leaf, Bacterial Wilt",
            "Clip & burn wilted/bored shoots weekly; pheromone traps + Neem/Bt; Trichoderma + Pseudomonas root dip",
            "Jun - Jul / Oct - Nov", 115, "ICAR-IIVR / KVK",
        ],
        [
            "India", "West India", "Nashik / Maharashtra & Gujarat", "Rabi & Kharif", "Onion", "Vegetable",
            "Well-drained Sandy Loam / Loamy", 6.0, 7.5, 45.0, 6, "Light frequent irrigation every 5-7 days; stop 12-15 days before harvest for curing",
            "Drip / Sprinkler / Basin", "Full Sun (7-8 hrs)", 15, 28, 55,
            "FYM 20 t/ha + NPK (100:50:50 kg/ha) + Sulfur 30 kg/ha", "50% N + full P, K & Sulfur basal; 50% N top-dressed at 30 & 45 DAT", 20,
            "No", 0, "Not pruned; bend necks at 75% top-fall only if needed before curing",
            "Shallow weeding at 20 & 40 DAT; cure harvested bulbs in shade for 7-10 days",
            "Onion Thrips, Purple Blotch, Stemphylium Blight",
            "Blue sticky traps + Neem oil (azadirachtin) for thrips; preventive Mancozeb/Propiconazole in humid weather",
            "Oct - Nov (Rabi) / Jun - Jul (Kharif)", 115, "ICAR-DOGR / KVK",
        ],
        [
            "India", "South India", "All India Plains", "Kharif & Summer", "Okra (Bhendi)", "Vegetable",
            "Well-drained Loamy", 6.0, 7.5, 45.0, 7, "Irrigate every 5-7 days in summer, 7-10 days in dry spells; avoid waterlogging",
            "Furrow / Drip", "Full Sun (6-8 hrs)", 22, 35, 65,
            "FYM 15-20 t/ha + NPK (80:40:40 kg/ha)", "50% N + full P&K basal; top-dress remaining N at 30 DAS & after initial pickings", 25,
            "Yes", 25, "Remove lower senescent leaves below harvested pods to improve airflow",
            "Harvest tender pods every 2-3 days; grow YVMV-resistant varieties (Arka Anamika)",
            "Yellow Vein Mosaic Virus (Whitefly), Fruit Borer, Jassids",
            "Yellow sticky traps + Neem oil 10000 ppm for whiteflies; Beauveria bassiana / Bt for fruit borer",
            "Feb - Mar / Jun - Jul", 65, "ICAR / KVK",
        ],
        [
            "India", "North India", "All India Plains", "Summer & Kharif", "Cucumber", "Vegetable",
            "Sandy Loam / Well-drained", 6.0, 7.2, 50.0, 4, "Consistent light watering every 3-5 days; critical at flowering & fruit set",
            "Drip / Basin", "Full Sun (6-8 hrs)", 20, 32, 70,
            "Compost/FYM + NPK (80:50:50 kg/ha)", "Full P&K + 50% N basal; 50% N at vining (25 DAS) & flowering (40 DAS)", 20,
            "Yes", 21, "Pinch main vine tip after 5-6 nodes to encourage female-bearing lateral vines; remove old basal leaves",
            "Provide trellis/pandals for clean straight fruits; morning pollination support",
            "Fruit Fly, Powdery Mildew, Downy Mildew, Red Pumpkin Beetle",
            "Cue-lure fruit fly traps; Neem oil for beetles; wettable sulfur/Potassium bicarbonate for powdery mildew",
            "Feb - Mar / Jun - Jul", 60, "ICAR / TNAU",
        ],
        # --- INDIA: FRUITS ---
        [
            "India", "North India", "Uttar Pradesh / Bihar / AP", "Perennial (Summer Harvest)", "Mango", "Fruit Tree",
            "Deep Well-drained Loamy", 5.5, 7.5, 40.0, 12, "Young trees every 4-5 days; bearing trees every 10-15 days; WITHHOLD water 2-3 months pre-flowering",
            "Basin / Drip", "Full Sun (7-9 hrs)", 22, 38, 60,
            "FYM 50 kg + NPK (1.0:0.5:1.0 kg/mature tree/yr)", "Apply in circular trench around canopy drip-line immediately after monsoon / harvest", 180,
            "Yes", 365, "Post-harvest annual pruning (Jul-Aug): open canopy center, remove dead/crossing/diseased branches",
            "Train young trees up to 1m height; orchard floor sanitation; bag fruits in high-value orchards",
            "Mango Hopper, Fruit Fly, Powdery Mildew, Malformation",
            "Methyl eugenol traps (10-15/acre) for fruit fly; Neem oil/Imidacloprid pre-bloom for hoppers; Sulfur for mildew",
            "Jul - Aug (Planting)", 365, "ICAR-CISH / TNAU",
        ],
        [
            "India", "South India", "Tamil Nadu / Maharashtra / AP", "Perennial (12-month cycle)", "Banana", "Fruit",
            "Rich Well-drained Loamy", 6.0, 7.5, 60.0, 4, "Drip daily/alternate day or surface irrigation every 7 days; high moisture during grand growth",
            "Drip Fertigation / Basin", "Full Sun (6-8 hrs)", 22, 35, 75,
            "Compost + NPK (160:100:300 g/plant/yr)", "Weekly drip fertigation from day 30 to month 7, or 4-5 soil split doses", 30,
            "Yes", 30, "Monthly desuckering (keep 1 sword sucker follower) + prune hanging dry/yellow leaves",
            "Propping with bamboo poles at bunch emergence; bunch covering with perforated sleeves; de-navelling after fruit set",
            "Panama Wilt, Sigatoka Leaf Spot, Banana Weevil, Aphids",
            "Clean suckers + Trichoderma/Pseudomonas soil drench; remove infected leaves & spray Propiconazole for Sigatoka",
            "Year-round (Peak Jun-Sep)", 330, "ICAR-NRCB / TNAU",
        ],
        [
            "India", "North India", "UP / Allahabad / Maharashtra", "Perennial", "Guava", "Fruit Tree",
            "Sandy Loam to Clay Loam", 5.5, 7.5, 40.0, 10, "Young plants every 5-7 days; mature trees every 10-15 days; slight stress before Bahar flowering",
            "Basin / Drip", "Full Sun (6-8 hrs)", 20, 35, 60,
            "FYM 30-50 kg + NPK (500:250:500 g/tree/yr) + Zn/B", "Apply pre-monsoon (Jun) and post-monsoon (Oct); foliar ZnSO4 + Boric acid for bronzing", 120,
            "Yes", 180, "Light annual pruning post-harvest / spring (May-Jun) to stimulate fruiting shoots & regulate Bahar",
            "Fruit bagging at golf-ball stage; bury fallen infested fruits; thin overcrowded shoots",
            "Fruit Fly, Guava Wilt, Mealybugs",
            "Methyl eugenol traps (12/acre) + bagging; Trichoderma-enriched FYM around basin for wilt; Neem oil for mealybugs",
            "Jul - Aug (Planting)", 365, "ICAR-CISH / KVK",
        ],
        [
            "India", "South India", "AP / Karnataka / Gujarat", "Perennial (10-11 mo fruiting)", "Papaya", "Fruit",
            "Well-drained Sandy Loam", 6.0, 7.0, 50.0, 6, "Light frequent irrigation every 6-8 days; NEVER allow water stagnation (collar rot risk)",
            "Drip / Raised Bed Ring Basin", "Full Sun (6-8 hrs)", 22, 35, 65,
            "FYM 10-15 kg + NPK (250:250:500 g/plant/yr)", "Apply bi-monthly (every 60 days) split evenly around drip zone", 60,
            "Yes", 30, "No structural pruning; remove lower yellowing/senescent leaves monthly for airflow",
            "Plant on raised beds/ridges; maintain 1 male per 10-15 female plants (for dioecious varieties)",
            "Papaya Ring Spot Virus (PRSV), Collar Rot, Mealybugs",
            "Rogue PRSV-infected plants immediately; Neem/mineral oil for aphid vectors; Trichoderma/Copper drench for collar rot",
            "Jun - Jul / Oct - Nov", 280, "ICAR-IIHR / KVK",
        ],
        [
            "India", "West India", "Maharashtra / Solapur / Gujarat", "Perennial (Bahar cycles)", "Pomegranate", "Fruit",
            "Well-drained Medium Loamy", 6.5, 7.8, 35.0, 7, "Regulated deficit irrigation for Bahar induction, then regular drip every 3-5 days during fruiting",
            "Drip", "Full Sun (7-9 hrs)", 20, 36, 50,
            "FYM + Neem Cake + NPK (625:250:250 g/tree/yr) + Zn/B/Fe", "Split via fertigation across Bahar cycle; foliar micronutrients at fruit development", 30,
            "Yes", 120, "Train 3-4 stem framework; prune water shoots, suckers & crossing internal branches after each Bahar harvest",
            "Select single Bahar (Amba/Mrig/Hasta) per year; bag fruits; sanitize fallen debris",
            "Bacterial Blight (Oily Spot), Anar Butterfly, Fruit Spot",
            "Strict sanitation + Streptocycline & Copper Oxychloride spray; bag young fruits & Neem spray for Anar butterfly",
            "Jul - Aug (Planting)", 300, "ICAR-NRCP Solapur / KVK",
        ],
        # --- INDIA: SPICES & INDIAN HOUSEHOLD/GARDEN PLANTS ---
        [
            "India", "South India", "Erode / Telangana / Kerala", "Kharif (7-9 months)", "Turmeric", "Spice",
            "Well-drained Loamy / Red Loam", 5.5, 7.0, 50.0, 8, "Light irrigation every 7-10 days in dry weather; strict drainage to prevent rhizome rot",
            "Drip / Sprinkler / Furrow", "Full Sun to Light Shade", 20, 34, 75,
            "FYM 25 t/ha + Neem Cake + NPK (60:60:120 kg/ha)", "Basal FYM + P; split N & K at 45, 90, and 120 DAP during earthing up", 45,
            "No", 0, "Not pruned; cut dried tops only at harvest maturity (7-9 months)",
            "Mulching with green leaves at planting & 45 DAP; earthing up at 45 & 90 DAP",
            "Rhizome Rot, Shoot Borer, Leaf Blotch",
            "Treat seed rhizomes with Trichoderma viride + Mancozeb; drench Copper Oxychloride if rot appears; Neem oil for borer",
            "May - Jun", 240, "ICAR-IISR / TNAU",
        ],
        [
            "India", "South India", "Kerala / Meghalaya / Karnataka", "Kharif (8 months)", "Ginger", "Spice",
            "Well-drained Rich Loam", 5.5, 6.8, 52.0, 7, "Frequent light irrigation every 5-7 days during dry spells; never waterlog",
            "Sprinkler / Drip on Raised Beds", "Partial Shade (25-30%)", 20, 32, 80,
            "FYM 25-30 t/ha + Neem Cake + NPK (75:50:50 kg/ha)", "Basal organic + P; split N & K at 45 and 90 DAP with earthing up", 45,
            "No", 0, "Not pruned during growth; harvest when leaves turn yellow and dry",
            "Heavy leaf mulching at planting, 45 DAP & 90 DAP; raised bed drainage channels",
            "Soft Rot (Pythium), Bacterial Wilt, Shoot Borer",
            "Solarize beds + seed rhizome Trichoderma treatment; Copper Oxychloride drench for soft rot; Neem spray for borer",
            "Apr - May", 240, "ICAR-IISR Kozhikode",
        ],
        [
            "India", "North India", "All India Home & Urban Gardens", "Perennial", "Tulsi (Holy Basil)", "Medicinal / Herb",
            "Well-drained Loamy + Compost", 6.0, 7.5, 40.0, 3, "Water when top 1 inch of soil feels dry (every 2-4 days); reduce in winter; avoid soggy roots",
            "Hand Watering / Pot Drainage", "Full Sun (4-6 hrs morning sun)", 18, 35, 60,
            "Organic Vermicompost / Compost", "Apply a handful of vermicompost or compost monthly in spring & summer", 30,
            "Yes", 14, "Regularly pinch off flower spikes (Manjari) & soft shoot tips every 2 weeks to keep bush dense & leafy",
            "Protect from frost/cold winter winds; ensure open pot drainage holes during monsoon",
            "Mealybugs, Spider Mites, Root Rot",
            "Spray Neem oil (5 ml + 2 drops mild soap in 1L water) bi-weekly; improve drainage if leaves yellow from rot",
            "Feb - Apr / Jul - Aug", 90, "Indian Home Garden / ICAR-DMAPR",
        ],
        [
            "India", "South India", "All India Home & Kitchen Gardens", "Perennial", "Curry Leaf (Kadi Patta)", "Culinary / Herb",
            "Well-drained Loamy", 6.0, 7.5, 38.0, 5, "Water deeply when top 2 inches dry (every 4-6 days in summer, 10 days in winter)",
            "Basin / Pot Watering", "Full Sun (5-6 hrs)", 20, 36, 60,
            "Organic Cow Dung / Vermicompost / Mustard Cake", "Feed monthly with cow dung manure, vermicompost, or buttermilk/mustard cake solution", 30,
            "Yes", 30, "Pinch growing shoot tips monthly for lateral branching; prune leggy stems in spring; remove dead basal twigs",
            "Pinch off berries/flowers unless saving seeds; repot root-bound plants every 2 years",
            "Citrus Psyllid (leaf curl), Scale Insects, Aphids",
            "Wipe stems & spray diluted Neem oil (5 ml/L) + insecticidal soap; prune heavily curled tips",
            "Feb - Mar / Jul - Aug", 180, "Indian Home Garden / TNAU",
        ],
        [
            "India", "South India", "All India Balconies & Gardens", "Perennial", "Hibiscus (Gudhal)", "Ornamental / Flowering",
            "Well-drained Loamy + Compost", 6.0, 7.0, 48.0, 3, "Keep soil consistently moist in summer/flowering (every 2-3 days); avoid waterlogging",
            "Hand Watering / Drip", "Full Sun (6+ hrs)", 20, 35, 65,
            "Organic Compost + Banana Peel / K-rich Liquid Feed", "Feed every 21-28 days with vermicompost + phosphorus/potassium-rich organic feed during spring-monsoon", 25,
            "Yes", 45, "Hard prune in late winter (Jan-Feb); light tip-pinching & deadheading spent blooms every 4-6 weeks",
            "Wipe leaves occasionally; check pot drainage before monsoon; mulch base in peak summer",
            "Mealybugs, Aphids, Whiteflies, Bud Drop",
            "Strong water jet wash + Neem oil or garlic-chili spray; check root rot/pot-bound roots if buds drop",
            "Feb - Mar / Jul - Aug", 120, "Indian Horticulture Guide",
        ],
        [
            "India", "South India", "Tamil Nadu / Karnataka / All India", "Perennial", "Jasmine (Mogra)", "Ornamental / Flowering",
            "Well-drained Loamy", 6.0, 7.5, 45.0, 4, "Water regularly every 3-4 days in summer/blooming; reduce in winter",
            "Basin / Drip", "Full Sun (5-6 hrs)", 20, 35, 65,
            "Compost + Bone Meal / Seaweed Liquid Feed", "Feed monthly during Feb-Sep blooming phase with compost + bone meal or seaweed extract", 30,
            "Yes", 60, "Hard prune immediately after heavy blooming ends (Nov-Dec) to stimulate fresh flowering shoots",
            "Defoliate old leaves after winter pruning to break dormancy evenly; stake climbers",
            "Red Spider Mites, Budworm, Leaf Blight",
            "Spray Neem oil or mild soapy water for spider mites; remove bored buds manually & spray Bt/Neem",
            "Jun - Aug / Feb", 180, "TNAU Floriculture Guide",
        ],
        [
            "India", "West India", "All India Gardens & Hedges", "Perennial", "Bougainvillea", "Ornamental / Flowering",
            "Well-drained Sandy Loam", 6.0, 7.5, 25.0, 10, "Drought-tolerant: water deeply ONLY when soil is dry; mild water stress triggers heavy flowering",
            "Basin / Hand Watering", "Full Sun (6-8 hrs)", 20, 40, 45,
            "Low-Nitrogen, High-P/K Compost", "Feed sparingly every 60 days; avoid high nitrogen (causes leaves without flowers)", 60,
            "Yes", 60, "Heavy pruning right after each flowering flush to keep compact and boost new bracts",
            "Avoid overwatering and shade (both stop flowering); wear gloves due to thorns",
            "Caterpillars, Mealybugs",
            "Hand-pick caterpillars; spot-treat mealybugs with Neem oil spray",
            "Feb - Mar / Jul - Sep", 120, "Indian Horticulture Guide",
        ],
        [
            "India", "North India", "All India Indoor / Balcony", "Perennial", "Money Plant (Pothos)", "Indoor Foliage",
            "Well-drained Coco-peat + Loam", 6.0, 7.0, 35.0, 6, "Water when top 1-2 inches dry (every 5-7 days); change vase water weekly if hydroponic",
            "Hand Watering / Hydroponic", "Bright Indirect Light", 18, 30, 60,
            "Balanced Liquid Organic / Diluted Vermicompost Tea", "Feed lightly once every 30 days in spring & summer; skip in winter dormancy", 30,
            "Yes", 45, "Trim leggy vines just above a leaf node to promote bushiness; propagate healthy cuttings in water/soil",
            "Wipe dust from leaves weekly; provide moss stick for aerial roots",
            "Root Rot (overwatering), Mealybugs, Yellowing Leaves",
            "Let soil dry before re-watering; dab mealybugs with alcohol swab or Neem oil",
            "Year-round Indoors", 90, "Indian Indoor Plant Guide",
        ],
        [
            "India", "West India", "Rajasthan / Gujarat / All India Homes", "Perennial", "Aloe Vera", "Succulent / Medicinal",
            "Sandy / Well-drained Cactus Mix", 6.0, 8.0, 20.0, 10, "Water ONLY when soil is completely dry (every 8-14 days); NEVER pool water in center rosette",
            "Hand Watering (Deep & Infrequent)", "Bright Indirect to Morning Sun", 18, 35, 40,
            "Low-Nitrogen / Vermicompost", "Minimal feeding: small handful of vermicompost once every 90-180 days", 120,
            "Yes", 60, "Not routinely pruned; remove dried brown basal leaves and separate side pups (offsets) into new pots",
            "Use terracotta pot with drainage holes; protect from heavy monsoon rain",
            "Root Rot, Soft Rot, Mealybugs",
            "Stop watering immediately on mushy leaves & repot in dry sandy mix; alcohol swab / Neem for mealybugs",
            "Year-round", 180, "ICAR-DMAPR / Indian Home Guide",
        ],
        [
            "India", "Central India", "All India Rural & Urban", "Perennial Tree", "Neem Tree", "Medicinal / Agroforestry",
            "Sandy / Well-drained Loam", 6.0, 8.5, 22.0, 14, "Young saplings every 7-10 days; mature trees drought-hardy (water only in severe drought)",
            "Basin / Rainfed", "Full Sun (7-9 hrs)", 20, 42, 45,
            "Organic Compost (saplings only)", "Apply compost once or twice a year for young trees (<3 yrs)", 180,
            "Yes", 180, "Formative pruning in young trees to maintain clear straight trunk; remove dead/broken limbs post-monsoon",
            "Protect young saplings from frost and grazing animals",
            "Scale Insects, Tea Mosquito Bug (occasional)",
            "Self-sustaining; wash heavy scale on saplings with mild soap solution",
            "Jul - Aug", 365, "ICAR-CAFRI",
        ],
        # --- PAKISTAN (INDIAN SUBCONTINENT) ---
        [
            "Pakistan", "Punjab & Sindh (Indus Basin)", "Irrigated Indus Plains", "Rabi (Nov-Apr)", "Wheat", "Cereal",
            "Alluvial Loamy / Silt Loam", 6.5, 8.0, 42.0, 20, "Canal/tubewell irrigation at CRI (21 DAS), tillering, booting, flowering & grain-fill",
            "Canal / Tubewell Surface", "Full Sun (6-8 hrs)", 14, 26, 50,
            "NPK (120:90:60 kg/ha) + Organic", "Full P&K + half N basal; remaining N split at 1st and 2nd irrigations", 25,
            "No", 0, "Not required for wheat",
            "Zero-tillage after rice; weed control at 30 DAS; laser land leveling saves 25% water",
            "Aphids, Yellow/Stripe Rust, Loose Smut",
            "Resistant varieties + Propiconazole for rust; biological ladybird predators / Neem for aphids",
            "Nov - Dec", 130, "PARC / FAO Pakistan Crop Calendar",
        ],
        [
            "Pakistan", "Punjab (Kallar Tract) & Sindh", "Indus Canal Plains", "Kharif (May-Oct)", "Rice", "Cereal",
            "Clay Loam / Heavy Alluvial", 6.0, 7.8, 58.0, 5, "Maintain 2.5-5 cm standing water 15 DAT to milk stage; drain 10 days before harvest",
            "Canal / Tubewell / AWD", "Full Sun (7-9 hrs)", 24, 36, 70,
            "NPK + Zinc Sulfate (15 kg/ha)", "Basal P&K + Zn + 33% N; top-dress N at 25 DAT and 45 DAT", 20,
            "No", 0, "Not applicable",
            "Zinc application essential in Kallar alkaline soils; AWD cuts tubewell diesel use",
            "Rice Stem Borer, Leaf Folder, Bakanae",
            "Carbofuran/Cartap at ETL or Trichogramma cards + light traps; seed treatment for Bakanae",
            "May - Jul", 125, "PARC / FAO AQUASTAT",
        ],
        [
            "Pakistan", "Southern Punjab & Sindh", "Hot Arid Indus Plains", "Kharif (Apr-Oct)", "Cotton", "Fiber / Cash",
            "Silt Loam / Clay Loam", 6.5, 8.2, 38.0, 14, "First irrigation 30-35 DAS, then every 12-15 days; avoid salinity buildup",
            "Canal Furrow / Drip", "Full Sun (8-9 hrs)", 25, 40, 50,
            "NPK (150:60:50 kg/ha) + Boron/Zinc", "Full P&K basal; split N across squaring, flowering & boll-set", 25,
            "Yes", 75, "Topping/de-topping at 75-85 DAS to curb excessive vegetative growth",
            "Eradicate alternate weed hosts for Cotton Leaf Curl Virus; pheromone traps for pink bollworm",
            "Whitefly, Pink Bollworm, Cotton Leaf Curl Virus (CLCuV)",
            "Yellow sticky traps + Neem/Buprofezin for whitefly; PB-ropes/pheromone traps for bollworm",
            "Apr - Jun", 150, "PARC / FAO Pakistan",
        ],
        [
            "Pakistan", "Sargodha & Multan (Punjab)", "Sub-Tropical Citrus/Mango Belt", "Perennial", "Mango", "Fruit Tree",
            "Deep Alluvial Loam", 6.0, 7.8, 40.0, 14, "Irrigate every 10-14 days in summer; withhold water Nov-Jan to trigger flowering",
            "Basin / Drip", "Full Sun (7-9 hrs)", 22, 40, 55,
            "FYM + NPK (1.0:0.5:1.0 kg/tree) + Zinc/Boron", "Apply in Feb (pre-bloom) and Aug (post-harvest) under canopy drip-line", 180,
            "Yes", 365, "Post-harvest pruning (Aug-Sep) to remove malformed panicles, dead wood & open canopy",
            "Prune mango malformation twigs 15 cm below affected part; install fruit fly traps",
            "Mango Mealybug, Fruit Fly, Mango Malformation",
            "Sticky/grease bands on tree trunk in Dec-Jan for mealybug; methyl eugenol traps for fruit fly",
            "Feb - Mar / Aug", 365, "PARC / FAO",
        ],
        [
            "Pakistan", "Sargodha & Khyber Pakhtunkhwa", "Kinnow Citrus Belt", "Perennial", "Citrus (Orange/Lemon)", "Fruit Tree",
            "Deep Well-drained Loam", 6.0, 7.5, 42.0, 10, "Every 7-10 days in hot summer, 20 days in winter; avoid trunk contact with water",
            "Modified Basin / Drip", "Full Sun (6-8 hrs)", 18, 36, 55,
            "FYM + NPK + Zinc/Iron/Manganese foliar", "Apply in Feb before spring flush and Jun-Jul post-fruit set", 120,
            "Yes", 180, "Prune water sprouts, dead wood & lower skirts annually after harvest (Jan-Feb)",
            "Whitewash lower trunks with lime-copper paste to prevent sunscald & gummosis",
            "Citrus Psylla, Leaf Miner, Citrus Canker, Gummosis",
            "Neem oil / Imidacloprid at new flush for leaf miner & psylla; Copper Oxychloride for canker",
            "Feb - Mar / Aug - Sep", 365, "PARC Pakistan",
        ],
        # --- BANGLADESH (INDIAN SUBCONTINENT) ---
        [
            "Bangladesh", "Bengal Delta (Boro/Aman/Aus)", "Floodplain Delta", "Boro (Dry Winter) & Aman (Monsoon)", "Rice", "Cereal",
            "Alluvial Silt & Clay Loam", 5.5, 7.0, 62.0, 4, "Tubewell AWD irrigation every 3-5 days in dry Boro season; rainfed in Aman",
            "Shallow/Deep Tubewell AWD", "Full Sun (6-8 hrs)", 20, 34, 80,
            "Urea (LCC-guided) + TSP + MoP + Gypsum + Zinc", "Basal TSP/MoP/Gypsum/Zn; Urea in 3 splits (15, 30, 45 DAT)", 15,
            "No", 0, "Not required for paddy",
            "Use AWD magic pipe to save 25% groundwater in Boro; drain 10 days before harvest",
            "Brown Planthopper, Rice Hispa, Blast, Tungro",
            "Light traps + perching sticks for birds; Neem/Pymetrozine for BPH; Tricyclazole for blast",
            "Nov - Jan (Boro) / Jul - Aug (Aman)", 125, "BRRI / FAO Bangladesh",
        ],
        [
            "Bangladesh", "Munshiganj & Bogra", "Gangetic & Teesta Floodplain", "Rabi (Nov-Mar)", "Potato", "Vegetable",
            "Sandy Loam / Silt Loam", 5.5, 6.8, 55.0, 10, "2-3 light irrigations at stolonization (25 DAP), tuberization (45 DAP), bulking (65 DAP)",
            "Furrow / Hand Lifting", "Full Sun (6-8 hrs)", 14, 24, 70,
            "Compost + Urea + TSP + MoP + Boron", "50% Urea + full TSP/MoP/B basal; 50% Urea at earthing up (30 DAP)", 30,
            "Yes", 80, "Cut haulms (dehaulm) 10 days before harvest to harden skin for storage",
            "Straw mulching in coastal/zero-till systems; earthing up at 30 DAP",
            "Late Blight, Cutworm, Aphids",
            "Preventive Mancozeb/Metalaxyl spray during foggy Dec-Jan weather; pheromone traps for cutworm",
            "Nov - Dec", 95, "BARI / FAO Bangladesh",
        ],
        [
            "Bangladesh", "Faridpur & Tangail", "Brahmaputra-Jamuna Floodplain", "Kharif-1 (Mar-Jul)", "Jute", "Fiber",
            "Alluvial Silt Loam", 6.0, 7.2, 52.0, 12, "Mostly rainfed; 1 light irrigation if March-April dry spell delays germination",
            "Rainfed / Surface Lift", "Full Sun (6-8 hrs)", 24, 36, 82,
            "Cow dung + Urea + TSP + MoP", "Half Urea + full P&K basal; half Urea after 1st weeding at 30-35 DAS", 35,
            "No", 0, "Not required; thin weak plants at 20 DAS",
            "Weeding twice (20 & 35 DAS); ribbon retting in water-scarce areas improves fiber grade",
            "Jute Hairy Caterpillar, Yellow Mite, Stem Rot",
            "Hand-collect gregarious young larvae; Sulfur/Neem spray for yellow mite; seed treatment for stem rot",
            "Mar - Apr", 120, "BJRI / FAO Bangladesh",
        ],
        [
            "Bangladesh", "Rajshahi & Dinajpur", "Barind & Gangetic Plains", "Perennial", "Mango", "Fruit Tree",
            "Deep Alluvial Loam", 5.8, 7.2, 42.0, 14, "Irrigate young trees every 7 days in dry season; bearing trees at pea & marble fruit stage",
            "Basin / Hose", "Full Sun (6-8 hrs)", 22, 36, 72,
            "Compost + NPK + Zinc/Boron", "Apply twice: post-harvest (Jul-Aug) and post-fruit set (Mar-Apr)", 150,
            "Yes", 365, "Post-harvest pruning (Jul) to remove dead/diseased twigs and maintain tree height",
            "Fruit bagging at 45 days post-set reduces fruit fly & anthracnose without pesticides",
            "Mango Hopper, Fruit Fly, Anthracnose",
            "Methyl eugenol traps + fruit bagging; Neem/Imidacloprid at panicle emergence; Carbendazim for anthracnose",
            "Jun - Aug (Planting)", 365, "BARI Bangladesh",
        ],
        # --- NEPAL (INDIAN SUBCONTINENT) ---
        [
            "Nepal", "Terai Plains & Mid-Hills", "Sub-Tropical to Temperate Terraces", "Monsoon / Chaite", "Rice", "Cereal",
            "Alluvial / Terraced Clay Loam", 5.5, 7.0, 58.0, 5, "Kulo gravity canal or monsoon rainwater bunds; keep 2-5 cm moist during reproductive stage",
            "Kulo Gravity Channel / Rainfed", "Full Sun (6-8 hrs)", 20, 32, 75,
            "FYM/Compost + NPK (100:30:30 kg/ha)", "Basal FYM + P&K + 50% N; top-dress N at tillering (25 DAT) & panicle initiation (45 DAT)", 25,
            "No", 0, "Not applicable",
            "Maintain terrace bunds to prevent erosion; drain 10 days before harvest",
            "Rice Blast, Stem Borer, Gundhi Bug",
            "Resistant hill varieties + Tricyclazole for blast; Neem/ash dusting or pheromone traps for bugs",
            "Jun - Jul", 130, "NARC Nepal / FAO",
        ],
        [
            "Nepal", "Mid-Hills (Kathmandu/Pokhara/Palpa)", "Hill Terraces", "Spring / Monsoon", "Maize", "Cereal",
            "Terraced Loamy", 5.8, 7.2, 40.0, 10, "Mostly rainfed; supplemental Kulo/rainwater harvesting at knee-high & tasseling",
            "Rainfed / Gravity Drip", "Full Sun (6-8 hrs)", 18, 30, 68,
            "FYM 10 t/ha + NPK (120:60:40 kg/ha)", "Basal FYM + P&K + half N; top-dress half N at knee-high (30 DAS) with earthing up", 30,
            "No", 0, "Remove lower dry leaves for fodder only after physiological maturity",
            "Intercrop with soybean/beans on terraces; earthing up at 30-35 DAS",
            "Fall Armyworm, White Grub, Northern Leaf Blight",
            "Ash/Neem/Bt in whorl for Fall Armyworm; well-rotted FYM avoids white grub; resistant hybrids",
            "Mar - May", 125, "NARC Nepal / FAO",
        ],
        [
            "Nepal", "High Mountains & Mid-Hills", "Temperate Himalayan", "Spring / Summer", "Potato", "Vegetable",
            "Well-drained Sandy Loam", 5.5, 6.8, 50.0, 8, "Light irrigation every 7-10 days in dry spring; ensure terrace drainage in monsoon",
            "Gravity Channel / Rainfed", "Full Sun (6-8 hrs)", 12, 22, 68,
            "Heavy Compost/FYM (20 t/ha) + NPK", "Basal FYM + full P&K + 50% N; 50% N at earthing up (35 DAP)", 35,
            "Yes", 90, "Cut haulms 10-14 days pre-harvest to prevent late blight tuber rot",
            "Use disease-free seed tubers; earthing up twice in hill soils",
            "Late Blight, Red Ant, Potato Tuber Moth",
            "Bordeaux/Mancozeb preventive spray; wood ash + Neem cake in soil for red ants",
            "Feb - Apr (Hills)", 115, "NARC Nepal / FAO",
        ],
        # --- SRI LANKA (INDIAN SUBCONTINENT) ---
        [
            "Sri Lanka", "Dry Zone (Anuradhapura/Polonnaruwa)", "Cascade Tank-Village System", "Maha (Oct-Feb) & Yala (Apr-Aug)", "Rice", "Cereal",
            "Reddish Brown Earth / Low Humic Gley", 5.5, 7.0, 58.0, 5, "Tank (wewa) cascade irrigation; maintain moist-to-2cm water until 2 weeks pre-harvest",
            "Tank/Canal Surface Irrigation", "Full Sun (7-8 hrs)", 24, 34, 75,
            "Compost + NPK + Zinc", "Basal P&K + straw incorporation; split Urea at 2, 4, and 6 weeks after establishment", 14,
            "No", 0, "Not applicable",
            "Synchronized cultivation per tank command area; bund cleaning to reduce rats & bugs",
            "Brown Planthopper, Rice Bug, Sheath Blight",
            "Encourage spiders/mirid bugs; Neem seed extract; avoid excess Urea which triggers BPH",
            "Oct - Nov (Maha) / Apr - May (Yala)", 110, "DOA Sri Lanka / FAO AQUASTAT",
        ],
        [
            "Sri Lanka", "Central Highlands (Kandy/Nuwara Eliya)", "Wet Up-Country", "Perennial", "Tea", "Plantation",
            "Acidic Red-Yellow Podzolic", 4.5, 5.5, 55.0, 10, "Largely rainfed in wet zone; mulching & shade protect soil moisture in Jan-Mar dry spell",
            "Rainfed + Contour Drains", "Partial Sun / Shade Trees", 15, 24, 82,
            "Dolomite (pH control) + NPK + Magnesium", "3-4 split fertilizer rounds per year timed with monsoon showers", 90,
            "Yes", 365, "Formative pruning on young bushes; routine pruning every 3-5 yrs to reset plucking table",
            "Maintain contour drains & Vetiver grass hedges; shade tree lopping twice yearly",
            "Shot-hole Borer, Blister Blight, Tortrix",
            "Good pruning sanitation & balanced K nutrition; Copper fungicide only during severe blister blight",
            "May - Jun / Oct - Nov (Planting)", 365, "TRI Sri Lanka / FAO",
        ],
        [
            "Sri Lanka", "Coastal & Coconut Triangle (Kurunegala)", "Low-Country Wet/Intermediate", "Perennial", "Coconut", "Plantation",
            "Sandy Loam / Lateritic", 5.5, 7.5, 42.0, 10, "Husk pits around palm basin + drip/hose every 7-10 days in dry season (60-80 L/palm)",
            "Drip / Husk-Pit Moisture Conservation", "Full Sun (7-9 hrs)", 24, 34, 75,
            "Organic Manure + NPK + Magnesium + Boron", "Apply in circular trench 1.5m from trunk every 6 months with onset of Maha/Yala rains", 180,
            "Yes", 90, "Remove only completely dried/hanging fronds & clean crown debris quarterly (never cut green fronds)",
            "Bury coconut husks in trenches around basin to hold monsoon moisture; harvest mature nuts every 45-60 days",
            "Rhinoceros Beetle, Red Palm Weevil, Coconut Mite",
            "Hook out rhinoceros beetles + Metarhizium in manure pits; pheromone traps for red palm weevil; Neem/sulfur for mites",
            "May - Jun / Oct - Nov", 365, "CRI Sri Lanka",
        ],
        # --- BHUTAN (INDIAN SUBCONTINENT) ---
        [
            "Bhutan", "Thimphu & Paro Valleys", "Temperate Himalayan", "Perennial (Spring Bloom)", "Apple", "Fruit Tree",
            "Well-drained Loamy", 6.0, 7.0, 45.0, 10, "Spring/pre-monsoon irrigation every 7-10 days from bud-break through fruit sizing",
            "Micro-sprinkler / Gravity Drip", "Full Sun (6-8 hrs)", 10, 24, 60,
            "Compost + NPK + Boron/Calcium", "Apply compost & NPK in early spring (Mar); Calcium/Boron foliar sprays post-petal fall", 90,
            "Yes", 365, "Dormant winter pruning (Jan-Feb): open center / central leader, remove dead, crossing & water-sprout wood",
            "Thin excess fruitlets in May for large fruit quality; limewash trunks against winter sunscald",
            "Apple Scab, Woolly Aphid, Codling Moth",
            "Dormant horticultural oil spray; collect & compost/bury fallen scabby leaves; pheromone traps",
            "Feb - Mar (Planting)", 365, "DOA Bhutan / FAO",
        ],
        [
            "Bhutan", "Southern Foothills (Samtse/Sarpang)", "Sub-Tropical Foothills", "Perennial", "Cardamom", "Spice",
            "Rich Forest Humus Loam (Acidic)", 5.0, 6.2, 58.0, 7, "Light sprinkler/gravity irrigation every 7 days in dry winter; maintain high humidity",
            "Gravity Micro-sprinkler / Rainfed", "Dense Filtered Shade (50-60%)", 15, 28, 82,
            "Leaf Mold + Compost + Neem Cake (Organic)", "Apply rich compost & leaf mulch twice yearly (Apr-May & Sep-Oct)", 150,
            "Yes", 180, "Trashing: cut out old, dried, fruited and diseased pseudo-stems after harvest (Oct-Nov)",
            "Maintain shade canopy (Utis/Alnus trees); mulch base heavily before dry season",
            "Cardamom Thrips, Chirke/Foorkey Virus, Rhizome Rot",
            "Rogue virus-infected clumps immediately; clean trashing + Neem oil for thrips; Trichoderma for rot",
            "May - Jul", 365, "DOA Bhutan / ICAR-IISR",
        ],
    ]


def build_synonyms_rows() -> list[list[str]]:
    return [
        ["Epipremnum aureum", "Money Plant", "Dataset 1, 2, 5"],
        ["Epipremnum aureum", "Money Plant (Pothos)", "Dataset 1, 2, 5"],
        ["Epipremnum aureum", "Pothos", "Dataset 1, 2"],
        ["Epipremnum aureum", "Pothos (Golden Pathos)", "Dataset 1, 2"],
        ["Epipremnum aureum", "Jade Pothos", "Dataset 1, 2"],
        ["Epipremnum aureum", "Devil's Ivy", "Dataset 1, 2"],
        ["Epipremnum aureum", "Devil’s Ivy", "Dataset 1, 2"],
        ["Aloe vera", "Aloe Vera", "Dataset 1, 2, 5"],
        ["Sansevieria cylindrica", "Snake Plant", "Dataset 1, 2"],
        ["Dracaena trifasciata", "Snake Plant", "Dataset 1, 2"],
        ["Dracaena trifasciata", "Dracaena", "Dataset 1, 2"],
        ["Spathiphyllum wallisii", "Peace Lily", "Dataset 1, 2"],
        ["Chlorophytum comosum", "Spider Plant", "Dataset 1, 2"],
        ["Nephrolepis exaltata", "Fern (Boston)", "Dataset 1, 2"],
        ["Nephrolepis exaltata", "Fern (Boston Fern)", "Dataset 1, 2"],
        ["Ficus lyrata", "Fiddle Leaf Fig", "Dataset 1, 2"],
        ["Monstera deliciosa", "Monstera", "Dataset 1, 2"],
        ["Calathea orbifolia", "Calathea", "Dataset 1, 2"],
        ["Codiaeum variegatum", "Croton", "Dataset 1, 2"],
        ["Dieffenbachia seguine", "Dieffenbachia", "Dataset 1, 2"],
        ["Anthurium andraeanum", "Anthurium", "Dataset 1, 2"],
        ["Philodendron hederaceum", "Philodendron", "Dataset 1, 2"],
        ["Aglaonema commutatum", "Chinese Evergreen", "Dataset 1, 2"],
        ["Tradescantia zebrina", "Wandering Jew", "Dataset 1, 2"],
        ["Zamioculcas zamiifolia", "ZZ Plant", "Dataset 1, 2"],
        ["Peperomia obtusifolia", "Peperomia", "Dataset 1, 2"],
        ["Begonia maculata", "Begonia", "Dataset 1, 2"],
        ["Begonia maculata", "Begonia (Indoor)", "Dataset 1, 2"],
        ["Rice", "Paddy", "Dataset 3, 4, 5"],
        ["Maize", "Corn", "Dataset 2, 3, 4, 5"],
        ["Maize", "Zea Mays (Corn)", "Dataset 2, 3, 4, 5"],
        ["Chilli", "Chili Pepper", "Dataset 2, 5"],
        ["Chilli", "Pepper Plant", "Dataset 2, 5"],
        ["Brinjal (Eggplant)", "Eggplant", "Dataset 2, 5"],
        ["Brinjal (Eggplant)", "Brinjal", "Dataset 5"],
        ["Coriander (Cilantro)", "Cilantro", "Dataset 2, 5"],
        ["Coriander (Cilantro)", "Coriander", "Dataset 5"],
        ["Tulsi (Holy Basil)", "Tulsi", "Dataset 2, 5"],
        ["Tulsi (Holy Basil)", "Holy Basil", "Dataset 2, 5"],
        ["Tulsi (Holy Basil)", "Basil", "Dataset 2, 5"],
        ["Curry Leaf (Kadi Patta)", "Curry Leaf", "Dataset 5"],
        ["Curry Leaf (Kadi Patta)", "Kadi Patta", "Dataset 5"],
        ["Hibiscus (Gudhal)", "Hibiscus", "Dataset 2, 5"],
        ["Hibiscus (Gudhal)", "Gudhal", "Dataset 5"],
        ["Jasmine (Mogra)", "Jasmine", "Dataset 2, 5"],
        ["Jasmine (Mogra)", "Jasmine (Indoor)", "Dataset 2, 5"],
        ["Jasmine (Mogra)", "Jasmine (Outdoor)", "Dataset 2, 5"],
        ["Jasmine (Mogra)", "Mogra", "Dataset 5"],
        ["Okra (Bhendi)", "Okra", "Dataset 5"],
        ["Okra (Bhendi)", "Bhendi", "Dataset 5"],
        ["Okra (Bhendi)", "Bhindi", "Dataset 5"],
        ["Pulses (Chickpea/Pigeonpea)", "Pulse", "Dataset 3, 5"],
        ["Pulses (Chickpea/Pigeonpea)", "Pulses", "Dataset 3, 5"],
        ["Chickpea", "chickpea", "Dataset 5, 6"],
        ["Chickpea", "Chana", "Dataset 5, 6"],
        ["Chickpea", "Pulses (Chickpea/Pigeonpea)", "Dataset 5, 6"],
        ["Pigeonpeas", "pigeonpeas", "Dataset 5, 6"],
        ["Pigeonpeas", "Pigeonpea", "Dataset 5, 6"],
        ["Pigeonpeas", "Tur / Arhar", "Dataset 5, 6"],
        ["Pigeonpeas", "Pulses (Chickpea/Pigeonpea)", "Dataset 5, 6"],
        ["Blackgram", "blackgram", "Dataset 6"],
        ["Blackgram", "Urad Dal", "Dataset 6"],
        ["Mungbean", "mungbean", "Dataset 6"],
        ["Mungbean", "Moong", "Dataset 6"],
        ["Mothbeans", "mothbeans", "Dataset 6"],
        ["Kidneybeans", "kidneybeans", "Dataset 6"],
        ["Kidneybeans", "Rajma", "Dataset 6"],
        ["Lentil", "lentil", "Dataset 5, 6"],
        ["Lentil", "Lentils", "Dataset 5, 6"],
        ["Lentil", "Masoor", "Dataset 5, 6"],
        ["Orange", "orange", "Dataset 5, 6"],
        ["Orange", "Citrus (Orange/Lemon)", "Dataset 5, 6"],
        ["Grapes", "grapes", "Dataset 6"],
        ["Watermelon", "watermelon", "Dataset 6"],
        ["Muskmelon", "muskmelon", "Dataset 6"],
        ["Pomegranate", "pomegranate", "Dataset 5, 6"],
        ["Papaya", "papaya", "Dataset 5, 6"],
        ["Coconut", "coconut", "Dataset 5, 6"],
        ["Coffee", "coffee", "Dataset 5, 6"],
        ["Cotton", "cotton", "Dataset 4, 5, 6"],
        ["Jute", "jute", "Dataset 5, 6"],
        ["Mango", "mango", "Dataset 5, 6"],
        ["Apple", "apple", "Dataset 5, 6"],
        ["Date Palm (Khajoor)", "Date Palm", "Dataset 2, 5"],
        ["Banana", "Banana Plant", "Dataset 2, 5"],
        ["Cucumber", "Cucumbers", "Dataset 2, 5"],
        ["Neem Tree", "Neem", "Dataset 2, 5"],
    ]


def build_remedies_rows() -> list[list[str]]:
    """Lookup table for Health_Notes (Dataset 1), Pests (Dataset 1/5), Diseases (Dataset 4/5), and Soil Issues."""
    return [
        [
            "Health_Notes", "Yellowing leaves", "Moderate",
            "Chlorosis starting on lower or newer leaves; often caused by overwatering, poor drainage, or nitrogen/iron deficiency.",
            "Check soil moisture before watering; improve pot/bed drainage; apply vermicompost or diluted seaweed/compost tea; foliar Epsom salt (1 tsp/L) if interveinal.",
            "Apply balanced liquid NPK (or 1% Urea / chelated iron foliar spray if soil pH > 7.5).",
            "Water only when topsoil meets dataset moisture trigger; ensure drainage holes are clear.",
            "Dataset 1 (Health_Notes) + ICAR/Garden IPM",
        ],
        [
            "Health_Notes", "Wilting", "High",
            "Drooping stems and soft leaves from underwatering, root rot, heat stress, or vascular wilt.",
            "Test soil 2 inches deep: if dry, water deeply immediately; if soggy, stop watering, aerate topsoil, and drench with Trichoderma viride (5 g/L).",
            "If root/collar rot suspected, drench with Copper Oxychloride (2.5 g/L) or Carbendazim (1 g/L) and move out of harsh afternoon sun.",
            "Follow dataset watering frequency and temperature bounds; mulch outdoor beds to prevent sudden moisture loss.",
            "Dataset 1 (Health_Notes) + ICAR/KVK",
        ],
        [
            "Health_Notes", "Leaf drop", "High",
            "Abrupt shedding of green or yellow leaves due to watering shock, low humidity, cold drafts, or root stress.",
            "Stabilize watering schedule; mist foliage or use pebble tray if humidity < dataset optimal; move away from AC/cold drafts.",
            "Inspect roots for rot; apply root-boosting humic acid / liquid kelp + balanced micro-dose feed only after recovery.",
            "Avoid relocating plants abruptly; maintain steady indoor temp & humidity within dataset range.",
            "Dataset 1 (Health_Notes) + Garden Guide",
        ],
        [
            "Health_Notes", "Brittle leaves", "Moderate",
            "Dry, crispy, easily snapping leaves caused by low humidity, underwatering, or excessive sun/fertilizer salt burn.",
            "Increase ambient humidity (mist/pebble tray); flush pot soil with clean water to leach excess fertilizer salts; trim dead brown tips.",
            "Switch from chemical to diluted organic/liquid feed at half strength until new soft growth appears.",
            "Keep away from direct harsh afternoon sun if plant prefers indirect/filtered light.",
            "Dataset 1 (Health_Notes) + Garden Guide",
        ],
        [
            "Pest_Presence", "Aphids", "Low to High",
            "Clusters of small soft-bodied green/black/yellow insects on tender shoots and leaf undersides; sticky honeydew.",
            "Blast off with strong water spray; apply Neem oil (5 ml + 2 drops mild liquid soap in 1L water) every 5-7 days; release ladybird beetles.",
            "If severity is High/above ETL, apply Imidacloprid 17.8% SL (0.3 ml/L) or Thiamethoxam as per KVK label.",
            "Avoid excess nitrogen which produces soft sap-rich shoots; inspect new buds weekly.",
            "Dataset 1 (Pest_Presence) + ICAR-KVK IPM",
        ],
        [
            "Pest_Presence", "Whiteflies", "Low to High",
            "Tiny white winged insects fluttering when foliage is disturbed; vector for Leaf Curl & Yellow Vein Mosaic Virus.",
            "Install yellow sticky traps around plants; spray Neem oil (10000 ppm @ 3 ml/L) covering leaf undersides twice weekly.",
            "For High severity or viral vector risk in Tomato/Chilli/Cotton/Okra, rotate with Spiromesifen or Pyriproxyfen at ETL.",
            "Remove heavily infected leaves/weeds; quarantine newly purchased plants for 14 days.",
            "Dataset 1 (Pest_Presence) + ICAR-KVK IPM",
        ],
        [
            "Pest_Presence", "Spider mites", "Low to High",
            "Fine webbing under leaves, tiny yellow/brown stippling speckles; thrives in hot, dry conditions.",
            "Wipe leaves with damp cloth; increase humidity; spray Neem oil + mild soap or horticultural mineral oil (5 ml/L) focusing under leaves.",
            "Spray Wettable Sulfur (2-3 g/L) or Abamectin/Propargite if infestation persists.",
            "Mist foliage during dry summer heat; avoid dusty leaves.",
            "Dataset 1 (Pest_Presence) + ICAR/Garden IPM",
        ],
        [
            "Pest_Presence", "Fungus gnats", "Low to High",
            "Tiny black flies hovering around damp soil; larvae feed on fine roots in overly wet organic/peaty soil.",
            "Let top 2 inches of soil dry between waterings; top-dress pot with 1 cm dry sand/perlite; use yellow sticky cards; drench with Neem cake extract.",
            "Drench soil with Bacillus thuringiensis israelensis (Bti) or diluted hydrogen peroxide (1 part 3% H2O2 : 4 parts water).",
            "Never leave standing water in saucers; avoid overwatering peaty mixes.",
            "Dataset 1 (Pest_Presence) + Garden IPM",
        ],
        [
            "crop_disease_status", "Mild", "Mild",
            "Early localized leaf spots, mild chlorosis, or low-level pest/fungal symptoms (NDVI > 0.65).",
            "Prune and destroy affected lower leaves; apply preventive Neem oil (3 ml/L) or Trichoderma viride foliar/soil bio-spray.",
            "Monitor field every 3 days; spot-treat only if spread crosses 5% leaf area.",
            "Ensure proper plant spacing, airflow, and balanced NPK (avoid excess N).",
            "Dataset 4 (crop_disease_status) + ICAR-KVK",
        ],
        [
            "crop_disease_status", "Moderate", "Moderate",
            "Noticeable foliar lesions, blight patches, or pest damage impacting canopy vigor (yield risk).",
            "Remove infected plant parts; spray Pseudomonas fluorescens (10 g/L) or Neem-based azadirachtin; improve field drainage.",
            "Apply targeted fungicide/bactericide per ICAR-KVK advisory (e.g., Mancozeb 2.5 g/L for blights, Propiconazole 1 ml/L for rusts).",
            "Install sticky/pheromone traps; avoid overhead irrigation during humid evenings.",
            "Dataset 4 (crop_disease_status) + ICAR-KVK",
        ],
        [
            "crop_disease_status", "Severe", "Severe",
            "Widespread disease/wilt/blight or viral infection threatening crop yield and neighboring plants.",
            "Immediately rogue and burn/bury severely virus-infected plants; drench healthy neighbors with Trichoderma + Pseudomonas.",
            "Emergency curative spray (Copper Oxychloride + Streptocycline for bacterial blight, or systemic fungicide/insecticide at KVK dosage).",
            "Practice crop rotation next season; use certified disease-free / treated seeds.",
            "Dataset 4 (crop_disease_status) + ICAR-KVK",
        ],
        [
            "Soil_Issue", "Low Soil Moisture / Drought Stress", "High",
            "Soil moisture below crop trigger threshold; rolling leaves, slow growth, blossom/pod drop.",
            "Irrigate immediately at cool morning/evening hours; apply organic straw or dry leaf mulch (5 cm) to cut evaporation.",
            "Use drip or sprinkler irrigation at critical growth stages (CRI, flowering, grain-fill) per dataset schedule.",
            "Track soil moisture before critical flowering stages.",
            "Dataset 3 & 4 (SoilMoisture / soil_moisture_%) + ICAR",
        ],
        [
            "Soil_Issue", "Waterlogging / Excess Moisture", "High",
            "Soil moisture > 55-60% for non-paddy crops; yellow leaves, stunted growth, root/rhizome rot.",
            "Stop irrigation immediately; open surface drainage furrows; aerate soil around root zone; apply Trichoderma viride.",
            "Drench root zone with Copper Oxychloride (2.5 g/L) if fungal stem/collar rot appears.",
            "Plant sensitive crops (Papaya, Ginger, Chilli) on raised beds before monsoon.",
            "Dataset 1, 4 & 5 + ICAR",
        ],
        [
            "Soil_Issue", "Soil pH Imbalance", "Moderate",
            "Soil pH outside optimal crop range (typically <5.5 acidic or >7.8 alkaline) locking up micronutrients.",
            "For acidic soil (<5.5): apply agricultural lime/dolomite; for alkaline soil (>7.8): incorporate gypsum + organic compost/FYM.",
            "Apply foliar micronutrients (Zinc sulfate 0.5%, Boron 0.2%, Iron chelate) to bypass soil lockup.",
            "Test soil pH every season before basal fertilizer application.",
            "Dataset 4 (soil_pH) + ICAR",
        ],
    ]


def build_country_agro_zones_rows() -> list[list[Any]]:
    return [
        ["India", "North India", "Yes", "Wheat, Rice, Maize, Cotton, Soybean, Sugarcane, Potato, Onion, Mango, Guava, Tulsi, Aloe Vera", "Kharif (Jun-Oct) & Rabi (Nov-Apr)", "ICAR / Dataset 4 & 5"],
        ["India", "South India", "Yes", "Rice, Maize, Cotton, Soybean, Coffee, Banana, Papaya, Tomato, Chilli, Turmeric, Ginger, Curry Leaf, Hibiscus, Jasmine", "Kharif, Rabi & Tropical Perennial", "ICAR / TNAU / Dataset 4 & 5"],
        ["India", "East India", "Yes", "Rice, Jute, Brinjal (Eggplant), Potato, Maize, Pulses", "Kharif, Rabi & Pre-Kharif", "ICAR / Dataset 5"],
        ["India", "West India", "Yes", "Cotton, Groundnuts, Onion, Pomegranate, Millets (Bajra/Jowar), Bougainvillea, Aloe Vera", "Kharif, Rabi & Arid Perennial", "ICAR / Dataset 5"],
        ["India", "Central India", "Yes", "Soybean, Wheat, Pulses (Chickpea/Pigeonpea), Cotton, Neem Tree", "Kharif & Rabi", "ICAR / Dataset 5"],
        ["India", "Northeast India", "Yes", "Tea, Rice, Ginger, Cardamom, Citrus, Pineapple", "High-Rainfall Sub-Tropical", "ICAR / TRA / Dataset 5"],
        ["Pakistan", "Punjab & Sindh (Indus Basin)", "Yes", "Wheat, Rice, Cotton, Mango, Citrus (Orange/Lemon), Sugarcane, Maize", "Kharif & Rabi (Canal Irrigated)", "PARC / FAO / Dataset 5"],
        ["Bangladesh", "Bengal Delta", "Yes", "Rice (Boro/Aman/Aus), Potato, Jute, Mango, Lentils, Vegetables", "Boro (Dry), Aus, Aman (Monsoon)", "BRRI / BARI / FAO / Dataset 5"],
        ["Nepal", "Terai & Mid-Hills", "Yes", "Rice, Maize, Potato, Wheat, Tea, Cardamom, Apple", "Monsoon, Spring & Terraced Hill", "NARC / FAO / Dataset 5"],
        ["Sri Lanka", "Dry Zone & Central Highlands", "Yes", "Rice (Maha/Yala), Tea, Coconut, Rubber, Spices", "Maha (Oct-Feb) & Yala (Apr-Aug)", "DOA / TRI / FAO / Dataset 5"],
        ["Bhutan", "Himalayan Valleys & Foothills", "Yes", "Apple, Cardamom, Rice, Maize, Potato, Citrus", "Temperate Alpine & Sub-Tropical", "DOA Bhutan / FAO / Dataset 5"],
        ["USA", "South USA (Comparison)", "No", "Wheat, Rice, Maize, Cotton, Soybean", "Spring-Summer (Dataset 4 comparison)", "Dataset 4 (Smart Farm Sensors)"],
        ["USA", "Central USA (Comparison)", "No", "Wheat, Rice, Maize, Cotton, Soybean", "Spring-Summer (Dataset 4 comparison)", "Dataset 4 (Smart Farm Sensors)"],
        ["East Africa", "East Africa (Comparison)", "No", "Wheat, Rice, Maize, Cotton, Soybean", "Long & Short Rains (Dataset 4 comparison)", "Dataset 4 (Smart Farm Sensors)"],
    ]


def style_worksheet(ws: openpyxl.worksheet.worksheet.Worksheet, header_hex: str = "1B5E20") -> None:
    ws.freeze_panes = "A2"
    ws.auto_filter.ref = ws.dimensions
    header_fill = PatternFill(start_color=header_hex, end_color=header_hex, fill_type="solid")
    header_font = Font(name="Calibri", size=11, bold=True, color="FFFFFF")
    body_font = Font(name="Calibri", size=10, color="1F2937")
    alt_fill = PatternFill(start_color="F1F8E9", end_color="F1F8E9", fill_type="solid")

    for col_idx in range(1, ws.max_column + 1):
        cell = ws.cell(row=1, column=col_idx)
        cell.fill = header_fill
        cell.font = header_font
        cell.alignment = Alignment(horizontal="center", vertical="center", wrap_text=True)

    ws.row_dimensions[1].height = 24

    for r_idx in range(2, ws.max_row + 1):
        for c_idx in range(1, ws.max_column + 1):
            cell = ws.cell(row=r_idx, column=c_idx)
            cell.font = body_font
            cell.alignment = Alignment(vertical="top", wrap_text=False)
            if r_idx % 2 == 0:
                cell.fill = alt_fill

    # Auto-fit column widths (sampled up to 250 rows for speed)
    sample_limit = min(ws.max_row, 250)
    for col_idx in range(1, ws.max_column + 1):
        max_len = len(str(ws.cell(row=1, column=col_idx).value or ""))
        for r_idx in range(2, sample_limit + 1):
            val = ws.cell(row=r_idx, column=col_idx).value
            if val is not None:
                max_len = max(max_len, len(str(val)))
        ws.column_dimensions[get_column_letter(col_idx)].width = min(max(max_len + 4, 12), 45)


def write_single_excel(path: Path, sheet_name: str, headers: list[str], rows: list[list[Any]], header_hex: str = "1B5E20") -> None:
    wb = openpyxl.Workbook()
    ws = wb.active
    ws.title = sheet_name
    ws.append(headers)
    for r in rows:
        ws.append(r)
    style_worksheet(ws, header_hex=header_hex)
    wb.save(path)


def main() -> None:
    EXCEL_DIR.mkdir(parents=True, exist_ok=True)
    RAW_DIR.mkdir(parents=True, exist_ok=True)

    # 1. Write 05_indian_subcontinent_supplement.csv
    supp_rows = build_indian_subcontinent_supplement_rows()
    supp_csv_path = RAW_DIR / "05_indian_subcontinent_supplement.csv"
    with supp_csv_path.open("w", encoding="utf-8", newline="") as f:
        writer = csv.writer(f)
        writer.writerow(SUPPLEMENT_HEADERS)
        writer.writerows(supp_rows)

    # 2. Load all 6 CSVs
    ds_configs = [
        ("01_indoor_plant_health", "Indoor_Plant_Health", "1B5E20"),
        ("02_plant_care_guide", "Plant_Care_Guide", "2E7D32"),
        ("03_crop_irrigation_cycles", "Crop_Irrigation_Cycles", "00695C"),
        ("04_smart_farm_sensors", "Smart_Farm_Sensors", "0277BD"),
        ("05_indian_subcontinent_supplement", "Indian_Subcontinent_Care", "E65100"),
        ("06_crop_npk_recommendations", "Crop_NPK_Recommendations", "33691E"),
    ]

    master_wb = openpyxl.Workbook()
    # Remove default sheet after adding real ones
    default_sheet = master_wb.active

    loaded_summary: list[tuple[str, int]] = []
    for ds_key, sheet_name, color in ds_configs:
        csv_path = RAW_DIR / f"{ds_key}.csv"
        headers, rows = read_csv_safe(csv_path)
        xlsx_path = EXCEL_DIR / f"{ds_key}.xlsx"
        write_single_excel(xlsx_path, sheet_name, headers, rows, header_hex=color)

        ws = master_wb.create_sheet(title=sheet_name)
        ws.append(headers)
        for r in rows:
            ws.append(r)
        style_worksheet(ws, header_hex=color)
        loaded_summary.append((ds_key, len(rows)))

    # 3. Add lookup sheets to master workbook
    lookup_sheets = [
        ("Plant_Synonyms", ["Canonical_Name", "Alias_or_Common_Name", "Found_In_Datasets"], build_synonyms_rows(), "4A148C"),
        (
            "Remedies_Lookup",
            ["Issue_Type", "Issue_Name", "Severity", "Symptoms", "Organic_Remedy", "Chemical_or_IPM_Remedy", "Preventive_Care", "Dataset_Source"],
            build_remedies_rows(),
            "B71C1C",
        ),
        (
            "Country_Agro_Zones",
            ["Country", "Subregion", "Is_Indian_Subcontinent", "Major_Crops_Covered", "Main_Seasons", "Data_Source"],
            build_country_agro_zones_rows(),
            "1565C0",
        ),
    ]

    for sheet_name, headers, rows, color in lookup_sheets:
        ws = master_wb.create_sheet(title=sheet_name)
        ws.append(headers)
        for r in rows:
            ws.append(r)
        style_worksheet(ws, header_hex=color)

    master_wb.remove(default_sheet)
    master_path = EXCEL_DIR / "plant_care_master_database.xlsx"
    master_wb.save(master_path)

    print("Built Excel database successfully:")
    for name, count in loaded_summary:
        print(f"  - {name}.xlsx ({count} rows)")
    print(f"  - plant_care_master_database.xlsx ({len(loaded_summary) + len(lookup_sheets)} sheets)")


if __name__ == "__main__":
    main()
