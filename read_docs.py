import sys
import os
sys.stdout.reconfigure(encoding='utf-8')

from markitdown import MarkItDown

md = MarkItDown()

files = {
    "kk_report": r"d:\Report creater VIT\KK_report.docx",
    "activity1_plastic_ban": r"d:\Report creater VIT\Plastic Ban Awareness - Spreading public awareness under rural outreach programmes.docx",
    "activity2_promotion_tech": r"d:\Report creater VIT\Promotion of Appropriate Technologies.docx",
    "activity3_energy": r"d:\Report creater VIT\Reduction in Energy Consumption.docx",
    "activity4_swachh_bharat": r"d:\Report creater VIT\Swachh Bharat Activity-Contribution to any national level initiative of Government of India.docx",
    "activity5_waste_segregation": r"d:\Report creater VIT\Waste Segregation Drive - Developing and managing efficient garbage disposal system.docx",
}

for name, path in files.items():
    try:
        result = md.convert(path)
        out_path = rf"d:\Report creater VIT\{name}_raw.txt"
        with open(out_path, "w", encoding="utf-8") as f:
            f.write(result.text_content)
        print(f"Done: {name}")
    except Exception as e:
        print(f"Error on {name}: {e}")

print("All done!")
