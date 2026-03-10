# Demo-Project
My first GitHub project
This project is created to learn how to use GitHub.
from pptx import Presentation
from pptx.util import Inches, Pt

prs = Presentation()

# Helper function
def add_slide(title, content):
    slide = prs.slides.add_slide(prs.slide_layouts[1])
    slide.shapes.title.text = title
    slide.placeholders[1].text = content

# Title slide
slide = prs.slides.add_slide(prs.slide_layouts[0])
slide.shapes.title.text = "Indicative Company Budget Overview"
slide.placeholders[1].text = "Client-facing view based on current (2025–2026) market benchmarks"

# Market context
add_slide(
    "Market Context",
    "• Global corporate budgets remain stable with cautious growth\n"
    "• Increased focus on ROI, resilience, and technology investment\n"
    "• AI and digital transformation are key spend drivers"
)

# Assumptions slide
add_slide(
    "Budgeting Assumptions (Illustrative)",
    "• Illustrative company annual revenue: USD 100 million\n"
    "• Figures reflect market benchmarks, not company actuals\n"
    "• Percentages derived from global finance and salary budget studies"
)

# Budget allocation slide
add_slide(
    "Indicative Budget Allocation (USD 100M Revenue)",
    "Technology & AI: ~8% (USD 8.0M)\n"
    "Workforce & Salaries: ~35% (USD 35.0M)\n"
    "Operations & Facilities: ~25% (USD 25.0M)\n"
    "Sales & Marketing: ~10% (USD 10.0M)\n"
    "Contingency & Other: ~5% (USD 5.0M)"
)

# Workforce budget detail
add_slide(
    "Workforce & Salary Budget Snapshot",
    "• Average salary budget increase: ~3–4% YoY\n"
    "• Focus on critical skills and high performers\n"
    "• Controlled hiring with selective backfills"
)

# Client value message
add_slide(
    "What This Means for Clients",
    "• Predictable budgets with disciplined growth\n"
    "• Stronger business cases required for incremental spend\n"
    "• Clear prioritisation of technology-enabled value creation"
)

# Conclusion
add_slide(
    "Conclusion",
    "Current market budgets favour stability, efficiency, and targeted investment.\n"
    "This structure supports resilience while enabling selective growth."
)

file_path = "Client_Facing_Company_Budget_Overview.pptx"
prs.save(file_path)

file_path
