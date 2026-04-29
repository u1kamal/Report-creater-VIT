import sys
sys.stdout.reconfigure(encoding='utf-8')

from docx import Document
from docx.shared import Inches
import re, os

BASE_DIR = r"d:\Report creater VIT"
doc = Document(os.path.join(BASE_DIR, "KK_report.docx"))

# ─── TEXT REPLACEMENT HELPERS ───────────────────────────────────────────────

def replace_in_para(para, find, replace):
    """Replace text across runs, preserving first-run formatting."""
    if find not in para.text:
        return
    for run in para.runs:
        if find in run.text:
            run.text = run.text.replace(find, replace)
            return
    # Text split across runs – merge into first run
    combined = "".join(r.text for r in para.runs)
    if find in combined:
        para.runs[0].text = combined.replace(find, replace)
        for r in para.runs[1:]:
            r.text = ""

def apply_replacements(doc, replacements):
    for para in doc.paragraphs:
        for f, r in replacements.items():
            replace_in_para(para, f, r)
    for table in doc.tables:
        for row in table.rows:
            for cell in row.cells:
                for para in cell.paragraphs:
                    for f, r in replacements.items():
                        replace_in_para(para, f, r)

# ─── ALL TEXT REPLACEMENTS ────────────────────────────────────────────────────

replacements = {
    # Student identity
    "{{NAME}}":  "Kamal S",
    "{{NAME}":   "Kamal S",
    "{{USN}}":   "1VI22EC066",
    "{{USN},":   "1VI22EC066,",
    "{{USN}},":  "1VI22EC066,",
    # Year
    "2024-2025": "2025-2026",
    # Partner orgs
    "Government School, Girinagar": "Arakere Gram Panchayat",
    "K B Colony, Girinagar":        "Arakere Gram Panchayat villages",

    # ── Work Content Table activity heads ──────────────────────────────────
    "Helping local schools to achieve good result & enhance their enrolment in Higher/ Technical/ Vocational Education":
        "Plastic Ban Awareness: Spreading public awareness under rural outreach programmes",
    "Tourism Promotion Innovative Approaches":
        "Waste Segregation Drive: Developing and managing efficient garbage disposal system",
    "Setting of the information imparting club for women leading to contribution in social and economic issues":
        "Reduction in Energy Consumption",
    "Developing and managing efficient garbage disposal system":
        "Promotion of Appropriate Technologies",
    "Food preservation/packaging":
        "Swachh Bharat Activity: Contribution to any national level initiative of Government of India",

    # Work content table dates (rows 1-5)
    "4-2-25 to":   "1-10-25 to",
    "22-2-25":     "10-10-25",
    "17-1-23":     "11-10-25 to 20-10-25",
    "20-9-24 to":  "21-10-25 to",
    "5-10-24":     "30-10-25",
    "2-9-24 to":   "1-11-25 to",
    "5-10-25":     "14-11-25",
    "3-3-25 to":   "15-11-25 to",
    "5-3-25":      "30-11-25",

    # ── Chapter 2 section headings ─────────────────────────────────────────
    "VOCATIONAL EDUCATION":                    "PLASTIC BAN AWARENESS",
    "GARBAGE DISPOSAL SYSTEM":                 "WASTE SEGREGATION DRIVE",
    "TOURISM PROMOTION INNOVATIVE APPROACHES": "REDUCTION IN ENERGY CONSUMPTION",
    "WOMEN EMPOWERMENT":                       "PROMOTION OF APPROPRIATE TECHNOLOGIES",
    "FOOD PRESERVATION / PACKAGING":           "SWACHH BHARAT ACTIVITY",

    # Activity subtitles
    "Activity 1: Helping local schools to achieve good result & enhance their enrolment in Higher/ Technical/ Vocational Education":
        "Activity 1: Plastic Ban Awareness: Spreading public awareness under rural outreach programmes",
    "Activity 2: Developing and managing efficient garbage disposal system":
        "Activity 2: Waste Segregation Drive: Developing and managing efficient garbage disposal system",
    "Activity 3: Tourism Promotion Innovative Approaches":
        "Activity 3: Reduction in Energy Consumption",
    "Activity 4: Setting of the information imparting club for women leading to contribution in social and economic issues":
        "Activity 4: Promotion of Appropriate Technologies",
    "Activity 5: Food preservation/packaging":
        "Activity 5: Swachh Bharat Activity: Contribution to any national level initiative of Government of India",

    # ── Table of Contents ──────────────────────────────────────────────────
    "2.1 VOCATIONAL EDUCATION":                    "2.1 PLASTIC BAN AWARENESS",
    "2.2 GARBAGE DISPOSAL SYSTEM":                 "2.2 WASTE SEGREGATION DRIVE",
    "2.3 TOURISM PROMOTION INNOVATIVE APPROACHES": "2.3 REDUCTION IN ENERGY CONSUMPTION",
    "2.4 WOMEN EMPOWERMENT":                       "2.4 PROMOTION OF APPROPRIATE TECHNOLOGIES",
    "2.5 FOOD PRESERVATION/ PACKAGING":            "2.5 SWACHH BHARAT ACTIVITY",

    # ── List of Figures ───────────────────────────────────────────────────
    "Geo-tagged photo of  Government School Visit":  "Geo-tagged photo of Plastic Ban Awareness",
    "Geo-tagged photo of Government School Visit":   "Geo-tagged photo of Plastic Ban Awareness",
    "Geo-tagged photo of  Garbage Disposal System":  "Geo-tagged photo of Waste Segregation Drive",
    "Geo-tagged photo of Garbage Disposal System":   "Geo-tagged photo of Waste Segregation Drive",
    "Geo-tagged  photo of  Tourism Promotion":       "Geo-tagged photo of Reduction in Energy Consumption",
    "Geo-tagged photo of  Women Empowerment":        "Geo-tagged photo of Promotion of Appropriate Technologies",
    "Geo-tagged photo of Women Empowerment":         "Geo-tagged photo of Promotion of Appropriate Technologies",
    "Geo-tagged photo of  Food Preservation Packaging": "Geo-tagged photo of Swachh Bharat Activity",
    "Geo-tagged photo of Food Preservation Packaging":  "Geo-tagged photo of Swachh Bharat Activity",

    # Chapter 4 figure captions
    "Figure 4.1.1: Photos of Government School Visit":     "Figure 4.1.1: Photos of Plastic Ban Awareness",
    "Figure 4.1.2: Photos of Garbage Collection and Disposal": "Figure 4.1.2: Photos of Waste Segregation Drive",
    "Figure 4.1.3: Photos of Tourism Promotion":           "Figure 4.1.3: Photos of Reduction in Energy Consumption",
    "Figure 4.1.4: Photos of Women Empowerment":           "Figure 4.1.4: Photos of Promotion of Appropriate Technologies",
    "Figure 4.1.5: Photos of Food Preservation Packaging": "Figure 4.1.5: Photos of Swachh Bharat Activity",

    # ── Chapter 3 activity references ─────────────────────────────────────
    "Vocational Education in Girinagar":        "Plastic Ban Awareness",
    "Garbage Collection in K B Colony, Girinagar": "Waste Segregation Drive",
    "Tourism in Melkote":                       "Reduction in Energy Consumption",
    "Food Preservation":                        "Swachh Bharat Activity",

    # Declaration partner orgs – remove second org
    "1. Arakere Gram Panchayat\n2. Vemana Institute of Technology": "1. Arakere Gram Panchayat",

    # Misc fixes in body text
    "Girinagar":  "Arakere Gram Panchayat",
    "Melkote":    "Arakere villages",
    "Melukote":   "Arakere villages",
}

print("Applying text replacements...")
apply_replacements(doc, replacements)
print("Done text replacements.")

# ─── ABSTRACT PAGE ─────────────────────────────────────────────────────────

NEW_ABSTRACT = (
    "As part of the AICTE activity requirements, I actively participated in five "
    "impactful community-driven initiatives carried out under Vidvath India Foundation (R) "
    "in the rural villages of Arakere Grama Panchayathi and Singanayakanahalli Grama "
    "Panchayathi. The Plastic Ban Awareness campaign educated villagers about the hazards "
    "of plastic pollution and encouraged adoption of biodegradable alternatives through "
    "door-to-door campaigns, public meetings, and clean-up drives. The Waste Segregation "
    "Drive promoted responsible waste management by training communities on segregating "
    "biodegradable and non-biodegradable waste, installing colour-coded dustbins, and "
    "setting up composting units. The Reduction in Energy Consumption initiative spread "
    "awareness about energy-efficient practices such as using LED/CFL bulbs, turning off "
    "unused appliances, and adopting solar energy in rural households. The Promotion of "
    "Appropriate Technologies project introduced Organic Waste Converters and Baling Press "
    "Machines, demonstrating sustainable waste management and agricultural enhancement. "
    "Lastly, the Swachh Bharat Activity contributed to the national cleanliness mission "
    "through awareness campaigns, cleaning drives, and sustainable sanitation practices. "
    "These activities collectively contributed to community welfare, aligning with AICTE's "
    "objectives of social responsibility and holistic development."
)

NEW_INTRO = (
    "As part of the AICTE activity requirements, I actively participated in five "
    "community-driven initiatives aimed at environmental sustainability, waste management, "
    "energy conservation, appropriate technology promotion, and national cleanliness. "
    "These activities were carried out under Vidvath India Foundation (R) in the villages "
    "of Arakere Grama Panchayathi and Singanayakanahalli Grama Panchayathi. The Plastic "
    "Ban Awareness campaign educated rural communities about the harmful effects of plastic "
    "waste and encouraged adoption of biodegradable alternatives through door-to-door "
    "campaigns, street plays, and public meetings. The Waste Segregation Drive promoted "
    "responsible waste disposal by establishing colour-coded dustbins, composting units, "
    "and recycling partnerships in the village limits. The Reduction in Energy Consumption "
    "initiative raised awareness about energy efficiency through workshops on LED/CFL "
    "lighting, solar power adoption, and conservation practices. The Promotion of "
    "Appropriate Technologies introduced Organic Waste Converters and Baling Press Machines "
    "to enhance rural waste management and agricultural productivity. Lastly, the Swachh "
    "Bharat Activity contributed to the national cleanliness mission through awareness "
    "campaigns, village cleaning drives, waste segregation training, and sustainable "
    "sanitation practices. Overall, these activities not only had a positive impact on the "
    "communities involved but also provided me with valuable insights into rural development "
    "challenges, enhancing my leadership, communication, and problem-solving skills while "
    "reinforcing the importance of active social engagement."
)

NEW_CONCLUSION = (
    "Participating in these activities has been a transformative experience, reinforcing "
    "the importance of community service, social responsibility, and sustainable development. "
    "The Plastic Ban Awareness campaign highlighted the critical need for environmental "
    "consciousness in rural areas and demonstrated that community-driven initiatives can "
    "effectively change behaviour towards plastic usage. The Waste Segregation Drive "
    "emphasized the necessity of proper waste management and established sustainable "
    "practices like composting and recycling. The Reduction in Energy Consumption initiative "
    "proved that awareness and education can drive behavioural change in rural communities "
    "towards more sustainable energy practices. The Promotion of Appropriate Technologies "
    "project demonstrated how engineering solutions like Organic Waste Converters and Baling "
    "Press Machines can practically enhance rural sustainability and agricultural productivity. "
    "The Swachh Bharat Activity successfully contributed to the national cleanliness mission, "
    "fostering a culture of hygiene and environmental responsibility. Overall, these activities "
    "have provided valuable learning experiences, fostering leadership, problem-solving skills, "
    "and a deeper understanding of rural development challenges. Moving forward, continuous "
    "improvement through feedback, awareness programs, and community participation will be "
    "crucial in ensuring the long-term impact and success of these initiatives."
)

# Find and replace specific long paragraphs
OLD_ABSTRACT_SNIPPET = "actively participated in five impactful social initiatives focused on education, environmental sustainability, heritage conservation"
OLD_INTRO_SNIPPET    = "actively participated in five community-driven initiatives aimed at education, environmental sustainability, heritage conservation"
OLD_CONCLUSION_SNIPPET = "government school visit in Girinagar highlighted the need for quality education"

for para in doc.paragraphs:
    if OLD_ABSTRACT_SNIPPET in para.text:
        if para.runs:
            para.runs[0].text = NEW_ABSTRACT
            for r in para.runs[1:]: r.text = ""
        print("Replaced: Abstract paragraph")
    elif OLD_INTRO_SNIPPET in para.text:
        if para.runs:
            para.runs[0].text = NEW_INTRO
            for r in para.runs[1:]: r.text = ""
        print("Replaced: Introduction paragraph")
    elif OLD_CONCLUSION_SNIPPET in para.text:
        if para.runs:
            para.runs[0].text = NEW_CONCLUSION
            for r in para.runs[1:]: r.text = ""
        print("Replaced: Conclusion paragraph")

# ─── DECLARATION: remove Vemana partner org ──────────────────────────────────

for i, para in enumerate(doc.paragraphs):
    if "Vemana Institute of Technology" in para.text and "partner" not in para.text.lower():
        # Check if it's the numbered list item
        if para.text.strip().startswith("2."):
            para.clear()
            print("Removed: Vemana Institute partner org line")

# ─── CHAPTER 2 ACTIVITY ABSTRACTS ────────────────────────────────────────────

ACTIVITY_ABSTRACTS = {
    # snippet from OLD abstract → NEW abstract text
    "Vocational education plays a crucial role in equipping individuals with practical skills": (
        "The \"Plastic Ban Awareness\" initiative was conducted by students of Vemana Institute "
        "of Technology under Vidvath India Foundation (R) in the villages of Arakere Grama "
        "Panchayathi and Singanayakanahalli Grama Panchayathi. The program aimed to educate and "
        "spread awareness about the environmental hazards of plastic waste, promote alternatives "
        "to plastic usage, and encourage community participation in sustainable practices. "
        "Conducted through door-to-door campaigns, public meetings, posters, workshops on "
        "biodegradable alternatives, and clean-up drives, the initiative successfully mobilised "
        "villagers to adopt eco-friendly habits and reduce plastic pollution in rural areas."
    ),
    "A well-structured garbage disposal system is essential for maintaining environmental sustainability and public health": (
        "This project highlights the efforts made by students of Vemana Institute of Technology "
        "under Vidvath India Foundation (R) to develop and manage an efficient waste segregation "
        "system in rural villages of Arakere and Singanayakanahalli Grama Panchayathi. The "
        "initiative aimed to create awareness about waste segregation, implement practical "
        "solutions including colour-coded dustbins and composting units, and promote sustainable "
        "development. Through community participation, training programs, and recycling "
        "partnerships, the project significantly improved hygiene and environmental sustainability "
        "in the region."
    ),
    "Tourism plays a vital role in economic growth, cultural exchange": (
        "This report presents a detailed account of the activities undertaken by students of "
        "Vemana Institute of Technology under Vidvath India Foundation (R) to promote energy "
        "conservation in rural areas of Arakere and Singanayakanahalli Grama Panchayathi. The "
        "initiative focused on educating villagers about energy efficiency, adopting renewable "
        "energy sources such as solar power, and reducing unnecessary power usage. Activities "
        "included workshops, LED/CFL demonstrations, distribution of educational materials, and "
        "surveys on current energy usage patterns among households."
    ),
    "Women empowerment is a crucial step toward achieving gender equality": (
        "The Promotion of Appropriate Technologies initiative was undertaken to introduce and "
        "implement sustainable and efficient technologies to improve rural living standards. "
        "Conducted by students of Vemana Institute of Technology under Vidvath India Foundation "
        "(R) in Arakere Grama Panchayathi villages, this program focused on deploying Organic "
        "Waste Converters and Baling Press Machines. These technologies aim to enhance waste "
        "management, agricultural efficiency, and environmental sustainability. The project "
        "involved field surveys, hands-on demonstrations, and training sessions for local "
        "farmers and community workers."
    ),
    "Food preservation is an essential practice to reduce food waste": (
        "The \"Swachh Bharat Activity\" initiative, conducted by students of Vemana Institute "
        "of Technology under Vidvath India Foundation (R), aimed at contributing to the national "
        "Swachh Bharat Abhiyan. Carried out in Arakere Grama Panchayathi and Singanayakanahalli "
        "Grama Panchayathi village limits, the primary objective was to raise awareness about "
        "cleanliness, sanitation, and waste management practices. Activities included community "
        "engagement programs, cleaning drives, waste segregation education, and sustainable "
        "sanitation practices. The initiative successfully promoted hygiene awareness and "
        "encouraged responsible waste disposal among villagers."
    ),
}

for para in doc.paragraphs:
    for old_snippet, new_text in ACTIVITY_ABSTRACTS.items():
        if old_snippet in para.text:
            if para.runs:
                para.runs[0].text = new_text
                for r in para.runs[1:]: r.text = ""
            print(f"Replaced activity abstract: {old_snippet[:40]}...")

# ─── CHAPTER 2 OVERVIEW SECTIONS ─────────────────────────────────────────────

OVERVIEW_REPLACEMENTS = {
    "The government school visit in Girinagar was an enriching and interactive experience": (
        "The Plastic Ban Awareness campaign was conducted across multiple villages under "
        "Arakere Grama Panchayathi and Singanayakanahalli Grama Panchayathi. The key aspects "
        "of this activity included:\n"
        "• Door-to-door awareness campaigns educating residents about plastic hazards.\n"
        "• Public meetings in community halls with demonstrations of biodegradable alternatives.\n"
        "• Distribution of posters, pamphlets, and banners on plastic pollution.\n"
        "• Workshops on switching to cloth bags and biodegradable packaging.\n"
        "• Clean-up drives involving students and local volunteers."
    ),
    "The garbage disposal system activity at K B Colony, Girinagar, was an initiative": (
        "The Waste Segregation Drive was conducted in the villages of Arakere Grama Panchayathi "
        "and Singanayakanahalli Grama Panchayathi. The key aspects of this activity included:\n"
        "• Awareness Campaigns: Door-to-door education on proper waste disposal.\n"
        "• Training Programs: Demonstrating waste segregation into biodegradable and non-biodegradable.\n"
        "• Colour-coded Dustbins: Installation of bins for organic, recyclable, and hazardous waste.\n"
        "• Composting Units: Setting up compost pits for biodegradable waste.\n"
        "• Recycling Initiatives: Partnering with local recycling units to manage plastic waste."
    ),
    "The AICTE Activity points have the focus on applying engineering skills to know the heritage": (
        "The Reduction in Energy Consumption program was conducted across multiple villages in "
        "Arakere and Singanayakanahalli Grama Panchayathi regions. Students engaged with the "
        "community to raise awareness about energy conservation. Activities included:\n"
        "• Workshops on energy efficiency and conservation practices.\n"
        "• Demonstrations of LED, CFL, and solar panel installations.\n"
        "• Distribution of educational materials on energy saving.\n"
        "• Surveys to assess current energy usage patterns in households.\n"
        "• Community engagement sessions encouraging behavioural change."
    ),
    "The women empowerment activity at Vemana Institute": (
        "The Promotion of Appropriate Technologies initiative was carried out in Arakere Grama "
        "Panchayathi villages. Two key technologies were demonstrated:\n"
        "• Organic Waste Converter: Processes organic waste into compost, reducing landfill burden "
        "and improving soil health. Accelerates decomposition into nutrient-rich compost.\n"
        "• Baling Press Machine: Compresses recyclable materials like plastic and paper into compact "
        "bales, making waste management efficient and reducing transportation costs.\n"
        "Field visits, hands-on demonstrations, and training sessions were conducted for local "
        "farmers and workers to ensure effective adoption."
    ),
    "Our last activity focused on food preservation packaging": (
        "The Swachh Bharat Activity was conducted in multiple phases across Arakere Grama "
        "Panchayathi and Singanayakanahalli Grama Panchayathi villages:\n"
        "• Phase 1 – Awareness Campaigns: Door-to-door campaigns and community meetings to "
        "educate residents on waste disposal and hygiene.\n"
        "• Phase 2 – Cleanliness Drives: Village-wide cleaning drives involving students and "
        "community volunteers.\n"
        "• Phase 3 – Waste Segregation Training: Demonstrating segregation of biodegradable "
        "and non-biodegradable waste.\n"
        "• Phase 4 – Sustainable Practices: Promoting composting, plastic reduction, and "
        "eco-friendly waste disposal methods."
    ),
}

for para in doc.paragraphs:
    for old_snippet, new_text in OVERVIEW_REPLACEMENTS.items():
        if old_snippet in para.text:
            if para.runs:
                para.runs[0].text = new_text
                for r in para.runs[1:]: r.text = ""
            print(f"Replaced overview: {old_snippet[:40]}...")

# ─── IMAGES IN CHAPTER 4 ──────────────────────────────────────────────────────

PHOTOS = {
    "activity1": [
        os.path.join(BASE_DIR, "pic 1.jpg"),
        os.path.join(BASE_DIR, "pic2.jpg"),
    ],
    "activity2": [
        os.path.join(BASE_DIR, "pic3.jpg"),
    ],
    "activity3": [
        os.path.join(BASE_DIR, "pic4.jpg"),
        os.path.join(BASE_DIR, "pic5.jpg"),
    ],
    "activity4": [
        os.path.join(BASE_DIR, "pic 6.jpg"),
    ],
    "activity5": [
        os.path.join(BASE_DIR, "pic 7.jpg"),
        os.path.join(BASE_DIR, "pic 8.jpg"),
    ],
}

# Find figure caption paragraphs and the image paragraphs before them
# Strategy: collect all inline shapes and replace them sequentially
all_shapes = list(doc.inline_shapes)
print(f"Total inline shapes in document: {len(all_shapes)}")

# Collect all photos in order
ordered_photos = []
for key in ["activity1", "activity2", "activity3", "activity4", "activity5"]:
    ordered_photos.extend(PHOTOS[key])

print(f"Photos to insert: {len(ordered_photos)}")

# Replace inline shape images by modifying their relationship blobs
from docx.oxml.ns import qn as oxqn

shapes_replaced = 0
for i, shape in enumerate(all_shapes):
    if i < len(ordered_photos):
        photo_path = ordered_photos[i]
        if os.path.exists(photo_path):
            try:
                blip = shape._inline.graphic.graphicData.pic.blipFill.blip
                rId = blip.get(oxqn('r:embed'))
                image_part = doc.part.rels[rId].target_part
                with open(photo_path, 'rb') as f:
                    image_part._blob = f.read()
                shapes_replaced += 1
                print(f"Replaced shape {i+1} with {os.path.basename(photo_path)}")
            except Exception as e:
                print(f"Could not replace shape {i+1}: {e}")

print(f"Total images replaced: {shapes_replaced}")

# ─── SAVE ─────────────────────────────────────────────────────────────────────

output_path = os.path.join(BASE_DIR, "Kamal_S_AICTE_Report.docx")
doc.save(output_path)
print(f"\nReport saved: {output_path}")
