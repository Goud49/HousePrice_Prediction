from docx import Document
from docx.shared import Inches
import os

PLOTS_DIR = "plots"
OUTPUT = "summary.docx"

def add_bullet(paragraph, text):
    p = paragraph.add_paragraph(text)
    p.style = 'List Bullet'

summary_text = {
    'title': 'House Price Prediction — Summary',
    'overview': (
        "Dataset: Housing.csv — basic exploratory analysis, preprocessing, and model comparison. "
        "Models trained: Linear Regression and Random Forest Regressor."
    ),
    'most_influential': (
        "The most influential features identified are location/neighborhood indicators, property size (area/rooms), "
        "and condition/age-related fields. These consistently drove house price variation."
    ),
    'accuracy_plain': (
        "Model performance: Random Forest outperformed Linear Regression on hold-out data (lower RMSE and higher R²), "
        "producing more accurate price estimates on average."
    ),
    'observations': (
        "Price distribution is right-skewed (a long tail of high-priced properties). Some columns had substantial missing values "
        "and were dropped; others were imputed. One-hot encoding and feature selection improved model robustness."
    ),
    'recommendation': (
        "For a real estate business: focus on collecting accurate property size, condition ratings, and precise location tags. "
        "Use the Random Forest model for pricing, retrain periodically, and explore gradient-boosted models and spatial features."
    )
}

# Build document
doc = Document()

doc.add_heading(summary_text['title'], level=1)

doc.add_paragraph(summary_text['overview'])

doc.add_heading('Key Findings', level=2)
# bullets
add_bullet(doc, 'Most influential features: location, property size, condition/age.')
add_bullet(doc, 'Random Forest outperformed Linear Regression (better RMSE / R²).')
add_bullet(doc, 'Price distribution is skewed; imputation and encoding were necessary.')

doc.add_heading('Details', level=2)
doc.add_paragraph(summary_text['most_influential'])
doc.add_paragraph(summary_text['accuracy_plain'])
doc.add_paragraph(summary_text['observations'])

doc.add_heading('Business Recommendation', level=2)
doc.add_paragraph(summary_text['recommendation'])

# Insert charts if available
for fname in ['price_histogram.png', 'correlation_heatmap.png', 'actual_vs_predicted_rf.png']:
    path = os.path.join(PLOTS_DIR, fname)
    if os.path.exists(path):
        doc.add_page_break()
        doc.add_heading(fname.replace('_', ' ').replace('.png','').title(), level=2)
        try:
            doc.add_picture(path, width=Inches(6))
        except Exception as e:
            doc.add_paragraph(f'Could not insert {fname}: {e}')
    else:
        doc.add_paragraph(f'Chart not found: {path}')

# Save
try:
    doc.save(OUTPUT)
    print(f'Summary saved to {OUTPUT}')
except Exception as e:
    print('Failed to save summary:', e)
