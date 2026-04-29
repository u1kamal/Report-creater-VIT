import sys
import os
from docx import Document
from docx.shared import Inches
from docx.enum.text import WD_ALIGN_PARAGRAPH

BASE_DIR = r"d:\Report creater VIT"

def replace_in_para(para, find, replace):
    if find not in para.text:
        return
    for run in para.runs:
        if find in run.text:
            run.text = run.text.replace(find, replace)
            return
    combined = "".join(r.text for r in para.runs)
    if find in combined:
        para.runs[0].text = combined.replace(find, replace)
        for r in para.runs[1:]:
            r.text = ""

def apply_text_replacements(doc, replacements):
    for para in doc.paragraphs:
        for f, r in replacements.items():
            replace_in_para(para, f, r)
    for table in doc.tables:
        for row in table.rows:
            for cell in row.cells:
                for para in cell.paragraphs:
                    for f, r in replacements.items():
                        replace_in_para(para, f, r)

def generate_student_report(name, usn, output_docx_path):
    doc = Document(os.path.join(BASE_DIR, "KK_report.docx"))
    
    # 1. EXACT TEXT REPLACEMENTS FOR SHORT TAGS & TITLES
    replacements = {
        "{{NAME}}": name,
        "{{NAME}": name,
        "{{USN}}": usn,
        "{{USN},": f"{usn},",
        "{{USN}},": f"{usn},",
        "2024-2025": "2025-2026",
        "Government School, Girinagar": "Arakere Grama Panchayath",
        "K B Colony, Girinagar": "Arakere Grama Panchayath",
        "Helping local schools to achieve good result & enhance their enrolment in Higher/ Technical/ Vocational Education": "Plastic Ban Awareness: Spreading public awareness under rural outreach programmes",
        "Tourism Promotion Innovative Approaches": "Waste Segregation Drive: Developing and managing efficient garbage disposal system",
        "Setting of the information imparting club for women leading to contribution in social and economic issues": "Reduction in Energy Consumption",
        "Developing and managing efficient garbage disposal system": "Promotion of Appropriate Technologies",
        "Food preservation/packaging": "Swachh Bharat Activity: Contribution to any national level initiative of Government of India",
        
        # Dates Table (as per Arakere Grama Panchayath letter)
        "4-2-25 to": "01-10-25 to",
        "22-2-25": "10-10-25",
        "17-1-23": "11-10-25 to 20-10-25",
        "20-9-24 to": "21-10-25 to",
        "5-10-24": "30-10-25",
        "2-9-24 to": "01-11-25 to",
        "5-10-25": "14-11-25",
        "3-3-25 to": "15-11-25 to",
        "5-3-25": "30-11-25",
        
        # Chapter 2 section headings
        "VOCATIONAL EDUCATION": "PLASTIC BAN AWARENESS",
        "GARBAGE DISPOSAL SYSTEM": "WASTE SEGREGATION DRIVE",
        "TOURISM PROMOTION INNOVATIVE APPROACHES": "REDUCTION IN ENERGY CONSUMPTION",
        "WOMEN EMPOWERMENT": "PROMOTION OF APPROPRIATE TECHNOLOGIES",
        "FOOD PRESERVATION / PACKAGING": "SWACHH BHARAT ACTIVITY",
        "FOOD PRESERVATION/ PACKAGING": "SWACHH BHARAT ACTIVITY",
        
        "Activity 1: Helping local schools to achieve good result & enhance their enrolment in Higher/ Technical/ Vocational Education": "Activity 1: Plastic Ban Awareness",
        "Activity 2: Developing and managing efficient garbage disposal system": "Activity 2: Waste Segregation Drive",
        "Activity 3: Tourism Promotion Innovative Approaches": "Activity 3: Reduction in Energy Consumption",
        "Activity 4: Setting of the information imparting club for women leading to contribution in social and economic issues": "Activity 4: Promotion of Appropriate Technologies",
        "Activity 5: Food preservation/packaging": "Activity 5: Swachh Bharat Activity",
        
        "Figure 4.1.1: Photos of Government School Visit": "Figure 4.1.1: Photos of Plastic Ban Awareness",
        "Figure 4.1.2: Photos of Garbage Collection and Disposal": "Figure 4.1.2: Photos of Waste Segregation Drive",
        "Figure 4.1.3: Photos of Tourism Promotion": "Figure 4.1.3: Photos of Reduction in Energy Consumption",
        "Figure 4.1.4: Photos of Women Empowerment": "Figure 4.1.4: Photos of Promotion of Appropriate Technologies",
        "Figure 4.1.5: Photos of Food Preservation Packaging": "Figure 4.1.5: Photos of Swachh Bharat Activity",

        # Declaration partner orgs
        "1. Arakere Gram Panchayat\n2. Vemana Institute of Technology": "1. Arakere Grama Panchayath",
        "Girinagar": "Arakere Grama Panchayath",
        "Melkote": "Arakere Grama Panchayath",
        "Melukote": "Arakere Grama Panchayath",
    }
    apply_text_replacements(doc, replacements)
    
    # 2. Fix Acknowledgement Alignment (Pg 4 bottom name/USN)
    for para in doc.paragraphs:
        if name in para.text and len(para.text.strip()) < 30:
            para.alignment = WD_ALIGN_PARAGRAPH.RIGHT
        if usn in para.text and len(para.text.strip()) < 30:
            para.alignment = WD_ALIGN_PARAGRAPH.RIGHT

    # 3. REFRAME COMPLETE CONTENT 
    # Map of old paragraph snippet -> New complete reframed text
    content_map = {
        # General Abstract
        "actively participated in five impactful social initiatives focused on education": (
            "As part of the AICTE Activity Point Programme, I, along with a cohort of Electronics and Communication Engineering students from Vemana Institute of Technology, participated in community-driven initiatives in the villages under Arakere Grama Panchayath limits. Conducted from October to November 2025, these activities aimed to address rural environmental and sustainability challenges. The initiatives included Plastic Ban Awareness, Waste Segregation Drives, Reduction in Energy Consumption, Promotion of Appropriate Technologies, and Swachh Bharat Activities. By engaging directly with the rural community, we applied our engineering knowledge to real-world problems, promoting sustainable practices, improving hygiene, and introducing efficient waste management systems. This program not only provided significant benefits to the village residents but also fostered a deep sense of social responsibility, teamwork, and leadership among the participating students, aligning perfectly with the core objectives of the AICTE mandate."
        ),
        # Introduction
        "actively participated in five community-driven initiatives aimed at education": (
            "As part of the AICTE Activity Point Programme, I actively participated in five community-driven initiatives aimed at environmental sustainability, waste management, energy conservation, appropriate technology promotion, and national cleanliness. These activities were carried out under the guidance of Vidvath India Foundation (R) in the villages under Arakere Grama Panchayath limits from October 1 to November 30, 2025. The Plastic Ban Awareness campaign educated rural communities about the harmful effects of plastic waste and encouraged the adoption of biodegradable alternatives. The Waste Segregation Drive promoted responsible waste disposal by establishing color-coded dustbins and composting units. The Reduction in Energy Consumption initiative raised awareness about energy efficiency through workshops on LED lighting and solar power. The Promotion of Appropriate Technologies introduced Organic Waste Converters and Baling Press Machines to enhance rural waste management. Lastly, the Swachh Bharat Activity contributed to the national cleanliness mission through awareness campaigns and village cleaning drives. Overall, these activities had a highly positive impact on the community and provided me with invaluable insights into rural development, enhancing my professional and personal growth."
        ),
        # Conclusion
        "Participating in these activities has been a transformative experience": (
            "The AICTE Activity Point Programme undertaken in the Arakere Grama Panchayath villages was a highly successful and transformative endeavor. Over the course of two months, our cohort actively contributed to rural development through five targeted initiatives. The Plastic Ban Awareness and Waste Segregation campaigns significantly improved local environmental hygiene and established sustainable disposal practices. The Reduction in Energy Consumption program successfully instilled energy-saving habits among residents. The Promotion of Appropriate Technologies demonstrated the practical application of engineering solutions, such as organic waste converters, to enhance agricultural and waste management efficiency. Finally, the Swachh Bharat Activity reinforced the importance of sanitation and community health. This hands-on experience bridged the gap between theoretical knowledge and real-world application, fostering essential professional skills such as leadership, teamwork, and ethical responsibility. Ultimately, the program highlighted the vital role that engineering students play in driving sustainable development and uplifting rural societies."
        ),
        "government school visit in Girinagar highlighted the need for quality education": (
            "The AICTE Activity Point Programme undertaken in the Arakere Grama Panchayath villages was a highly successful and transformative endeavor. Over the course of two months, our cohort actively contributed to rural development through five targeted initiatives. The Plastic Ban Awareness and Waste Segregation campaigns significantly improved local environmental hygiene and established sustainable disposal practices. The Reduction in Energy Consumption program successfully instilled energy-saving habits among residents. The Promotion of Appropriate Technologies demonstrated the practical application of engineering solutions, such as organic waste converters, to enhance agricultural and waste management efficiency. Finally, the Swachh Bharat Activity reinforced the importance of sanitation and community health. This hands-on experience bridged the gap between theoretical knowledge and real-world application, fostering essential professional skills such as leadership, teamwork, and ethical responsibility. Ultimately, the program highlighted the vital role that engineering students play in driving sustainable development and uplifting rural societies."
        ),

        # Chapter 2: Activity Abstracts
        "Vocational education plays a crucial role": "The Plastic Ban Awareness initiative was conducted from October 1 to October 10, 2025, in the villages under Arakere Grama Panchayath. The primary goal was to educate the rural population about the severe environmental hazards of plastic pollution and to promote the adoption of sustainable, biodegradable alternatives. Through door-to-door campaigns, public meetings, and interactive workshops on cloth bags and eco-friendly packaging, the initiative successfully mobilized the community to reduce their reliance on single-use plastics. By engaging local vendors and school children, the program laid a strong foundation for a cleaner, plastic-free rural environment.",
        "A well-structured garbage disposal system is essential": "Conducted from October 11 to October 20, 2025, the Waste Segregation Drive focused on developing and managing an efficient garbage disposal system in Arakere Grama Panchayath villages. Proper waste management is critical for rural sanitation and public health. This initiative involved comprehensive waste collection drives, hands-on segregation training for residents, and the strategic installation of color-coded dustbins for organic, recyclable, and hazardous waste. By introducing biodegradable waste conversion units and partnering with local recycling centers, the project established a sustainable framework for long-term waste management.",
        "Tourism plays a vital role in economic growth": "The Reduction in Energy Consumption initiative, carried out from October 21 to October 30, 2025, aimed to address the growing need for energy conservation in rural households. The program educated villagers on practical energy-saving habits, such as turning off unused appliances and optimizing natural light. Through hands-on demonstrations of LED and CFL lighting, as well as the introduction of community-based shared solar energy systems, the initiative encouraged significant behavioral changes. This not only helped in reducing the carbon footprint but also provided economic benefits to the villagers through lowered electricity costs.",
        "Women empowerment is a crucial step toward achieving gender equality": "From November 1 to November 14, 2025, the Promotion of Appropriate Technologies initiative was executed to introduce sustainable engineering solutions to the rural community. The project focused on deploying Organic Waste Converters, which accelerate the decomposition of organic waste into nutrient-rich compost, and Baling Press Machines, which compress recyclable materials for efficient transportation. By conducting field surveys, live demonstrations, and training sessions for local farmers and workers, the initiative successfully demonstrated how targeted technological interventions can drastically improve agricultural efficiency and waste management.",
        "Food preservation is an essential practice to reduce food waste": "The Swachh Bharat Activity, conducted from November 15 to November 30, 2025, was aligned with the national cleanliness initiative of the Government of India. The project aimed to foster a culture of hygiene and sanitation across the Arakere Grama Panchayath villages. Activities included organizing large-scale, village-wide cleaning drives involving both students and local volunteers. Furthermore, the initiative emphasized sustainable sanitation solutions, hygiene education (such as handwashing protocols), and eco-friendly waste disposal methods, successfully contributing to the broader objectives of the Swachh Bharat Mission."
    }

    # Iterate and replace block text
    for para in doc.paragraphs:
        for old_text, new_text in content_map.items():
            if old_text in para.text:
                if para.runs:
                    para.runs[0].text = new_text
                    for r in para.runs[1:]:
                        r.text = ""

    # Replace Chapter 2 Overviews specifically
    overviews = {
        "The government school visit in Girinagar was an enriching": "The Plastic Ban Awareness campaign was a comprehensive effort that included:\n• Door-to-door awareness campaigns educating residents about plastic hazards.\n• Public meetings in community halls with demonstrations of biodegradable alternatives.\n• Distribution of informative posters, pamphlets, and banners.\n• Workshops on switching to cloth bags and eco-friendly packaging.\n• Clean-up drives involving students and local volunteers.",
        "The garbage disposal system activity at K B Colony": "The Waste Segregation Drive implemented a robust waste management framework:\n• Awareness Campaigns: Door-to-door education on proper waste disposal.\n• Training Programs: Demonstrating segregation into biodegradable and non-biodegradable waste.\n• Infrastructure: Installation of color-coded bins for organic, recyclable, and hazardous waste.\n• Composting Units: Setting up community compost pits for biodegradable waste.\n• Recycling Initiatives: Partnering with local recycling units to manage dry waste efficiently.",
        "The AICTE Activity points have the focus on applying engineering skills": "The Reduction in Energy Consumption program engaged the community through:\n• Interactive workshops on energy efficiency and daily conservation practices.\n• Demonstrations of LED, CFL, and solar panel installations for rural households.\n• Distribution of educational materials on the long-term benefits of saving electricity.\n• Surveys to assess and analyze current energy usage patterns.\n• Community sessions encouraging behavioral changes to adopt renewable energy sources.",
        "The women empowerment activity at Vemana Institute": "The Promotion of Appropriate Technologies initiative introduced key rural engineering solutions:\n• Organic Waste Converters: Systems that process organic waste into compost, reducing landfill burden and significantly improving soil health for farmers.\n• Baling Press Machines: Equipment that compresses recyclable materials like plastic and paper into compact bales, making waste management and transportation highly efficient.\n• Hands-on Training: Practical sessions conducted for local farmers to ensure effective adoption of these technologies.",
        "Our last activity focused on food preservation packaging": "The Swachh Bharat Activity was executed in multiple strategic phases:\n• Phase 1 – Awareness Campaigns: Door-to-door campaigns to educate residents on sanitation and hygiene.\n• Phase 2 – Cleanliness Drives: Village-wide cleaning initiatives involving students and community volunteers.\n• Phase 3 – Waste Segregation Training: Practical demonstrations on sorting waste at the source.\n• Phase 4 – Sustainable Practices: Promoting composting, plastic reduction, and eco-friendly waste disposal methods aligned with national guidelines."
    }
    for para in doc.paragraphs:
        for k, v in overviews.items():
            if k in para.text:
                para.runs[0].text = v
                for r in para.runs[1:]: r.text = ""
                
    # Replace Chapter 3 Items specifically by clearing the text under the headings
    # We will search for the heading, then modify the subsequent bullet points
    ch3_replacements = {
        "3.1 INNOVATIVE APPROACHES TAKEN": [
            "• Plastic Ban: Organized street plays and initiated 'Plastic-Free Village' competitions to engage the community creatively.",
            "• Waste Segregation: Implemented color-coded bins and established community compost pits for localized waste management.",
            "• Energy: Conducted hands-on demonstrations of solar panels and energy-efficient lighting in rural homes.",
            "• Technologies: Provided practical training for farmers on operating Organic Waste Converters.",
            "• Swachh Bharat: Held interactive sanitation and hygiene sessions tailored specifically for school children."
        ],
        "3.2 RESEARCH DONE": [
            "• Analyzed rural household waste composition and documented traditional disposal habits.",
            "• Studied the cost-effectiveness and longevity of LED bulbs versus traditional incandescent lighting in rural settings.",
            "• Investigated the operational feasibility and efficiency of Baling Press Machines for village-level waste management.",
            "• Surveyed the community to assess baseline awareness regarding plastic hazards and renewable energy options."
        ],
        "3.3 KNOWLEDGE AND UNDERSTANDING GAINED": [
            "• Understood the practical, logistical challenges of implementing waste segregation in rural areas.",
            "• Gained deep insights into community behavioral patterns regarding energy usage and reliance on single-use plastics.",
            "• Learned how to effectively integrate appropriate engineering technologies into traditional rural agricultural systems.",
            "• Recognized the importance of local governance and community leaders in driving successful social initiatives."
        ],
        "3.4 PROFESSIONAL VALUES AND BEST PRACTICES INCORPORATED": [
            "• Demonstrated strong leadership, teamwork, and effective communication during extensive community engagement.",
            "• Applied engineering ethics and social responsibility in proposing solutions for environmental and sanitation issues.",
            "• Ensured inclusivity by involving all segments of the village community, including women and children, in awareness programs.",
            "• Maintained strict adherence to safety and hygiene protocols during all clean-up and waste handling drives."
        ],
        "3.5 AREAS FOR FURTHER DEVELOPMENT": [
            "• Establishing permanent, large-scale waste-to-energy facilities within the panchayath limits.",
            "• Expanding community-based solar power projects to cover more households and public buildings.",
            "• Creating a localized, self-sustaining eco-friendly supplier network to provide affordable biodegradable products.",
            "• Integrating comprehensive environmental education into the standard curriculum of local rural schools."
        ],
        "3.6 CHALLENGES AND SOLUTIONS": [
            "• Challenge: Resistance from shopkeepers to transition away from cheap plastic. \n  Solution: Provided and demonstrated subsidized, durable biodegradable alternatives.",
            "• Challenge: Lack of awareness regarding the benefits of composting. \n  Solution: Conducted hands-on demonstrations showcasing the agricultural and cost-saving benefits of nutrient-rich compost.",
            "• Challenge: Limited resources and funding for implementation. \n  Solution: Partnered with local authorities, NGOs, and the Grama Panchayath for logistical and infrastructural support."
        ],
        "3.7 FEEDBACK AND CONTINUOUS IMPROVEMENT": [
            "• Gathered highly positive feedback from the Grama Panchayath regarding the visible reduction in plastic waste across the villages.",
            "• Recommended the scheduling of periodic follow-up drives to ensure the sustainability of the newly implemented waste management systems.",
            "• Planned future expansion of the awareness programs to neighboring villages based on the strong interest shown by the rural community."
        ]
    }

    current_section = None
    for i, para in enumerate(doc.paragraphs):
        text = para.text.strip().upper()
        # Check if this paragraph is one of our Chapter 3 headings
        for heading in ch3_replacements.keys():
            if heading in text:
                current_section = heading
                # Clear the next 5-6 paragraphs that contain the old bullet points
                # We will just rewrite the next paragraph and clear the rest until an empty line or next heading
                para_idx = i + 1
                inserted = False
                while para_idx < len(doc.paragraphs):
                    next_para = doc.paragraphs[para_idx]
                    next_text = next_para.text.strip()
                    if next_text.isupper() and len(next_text) > 5 and "3." in next_text:
                        break # Next heading reached
                    if next_text.isupper() and "CHAPTER" in next_text:
                        break
                    
                    if not inserted:
                        # Insert all our new bullet points into this first content paragraph
                        if next_para.runs:
                            next_para.runs[0].text = "\n".join(ch3_replacements[current_section])
                            for r in next_para.runs[1:]: r.text = ""
                            next_para.alignment = WD_ALIGN_PARAGRAPH.LEFT
                        inserted = True
                    else:
                        # Clear remaining old bullet points
                        next_para.clear()
                    para_idx += 1
                break

    # 4. FIX JUSTIFICATION FOR ALL BULLET POINTS
    for para in doc.paragraphs:
        text = para.text.strip()
        if text.startswith("•") or text.startswith("-") or text.startswith("*"):
            para.alignment = WD_ALIGN_PARAGRAPH.LEFT

    # Remove the second partner organization from the declaration list safely
    for para in doc.paragraphs:
        if "Vemana Institute of Technology" in para.text and "partner" not in para.text.lower():
            if para.text.strip().startswith("2."):
                para.clear()

    # 5. FIX IMAGES (Replace photos cleanly)
    # The old approach replaced all inline shapes, overwriting logos.
    # The logos are at the start of the document. The activity photos are at the end.
    # We will clear all paragraphs in CHAPTER 4 that contain images, and insert our own.
    
    in_chapter_4 = False
    for para in doc.paragraphs:
        if "DOCUMENTATION OF ACTIVITIES" in para.text:
            in_chapter_4 = True
        elif "CONCLUSION" in para.text:
            in_chapter_4 = False
            
        if in_chapter_4:
            # If the paragraph has images (inline shapes), clear it!
            if 'graphicData' in para._element.xml:
                para.clear()
                
    # Now insert our 8 photos directly above their respective captions
    photos = {
        "Figure 4.1.1": [os.path.join(BASE_DIR, "pic 1.jpg"), os.path.join(BASE_DIR, "pic2.jpg")],
        "Figure 4.1.2": [os.path.join(BASE_DIR, "pic3.jpg")],
        "Figure 4.1.3": [os.path.join(BASE_DIR, "pic4.jpg"), os.path.join(BASE_DIR, "pic5.jpg")],
        "Figure 4.1.4": [os.path.join(BASE_DIR, "pic 6.jpg")],
        "Figure 4.1.5": [os.path.join(BASE_DIR, "pic 7.jpg"), os.path.join(BASE_DIR, "pic 8.jpg")]
    }
    
    for para in doc.paragraphs:
        for caption, image_paths in photos.items():
            if caption in para.text:
                # Insert images before this paragraph
                p = para.insert_paragraph_before()
                p.alignment = WD_ALIGN_PARAGRAPH.CENTER
                run = p.add_run()
                for img in image_paths:
                    if os.path.exists(img):
                        run.add_picture(img, width=Inches(3.0))
                        run.add_text("  ") # space between images

    doc.save(output_docx_path)
    return output_docx_path

if __name__ == "__main__":
    generate_student_report("Kamal S", "1VI22EC066", os.path.join(BASE_DIR, "Kamal_S_AICTE_Report_v2.docx"))
