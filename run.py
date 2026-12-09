
import os
import pandas as pd
from docxtpl import DocxTemplate
from docx2pdf import convert

# 1. Δημιουργία φακέλου για τα τελικά αρχεία
output_folder = "output"
os.makedirs(output_folder, exist_ok=True)

# 2. Ανάγνωση του Excel (dtype=str ώστε να μη χαθούν μηδενικά π.χ. στον ΑΦΜ)
df = pd.read_excel("stoixeia.xlsx", dtype=str)
df = df.fillna("")  # Αντικαθιστά τα κενά κελιά με κενό κείμενο αντί για "nan"

print(f"Βρέθηκαν {len(df)} εγγραφές. Ξεκινάει η δημιουργία...")

# 3. Δημιουργία Word & PDF για κάθε γραμμή
for index, row in df.iterrows():
    doc = DocxTemplate("template.docx")
    
    # Μετατρέπει τη γραμμή του Excel σε δεδομένα για το Word
    context = row.to_dict()
    doc.render(context)
    
    # Καθαρισμός ονόματος για ασφαλή αποθήκευση αρχείου
    onoma = str(row.get("onomateponymo", f"arxeio_{index+1}")).strip()
    if not onoma:
        onoma = f"arxeio_{index+1}"
    safe_name = "".join(c for c in onoma if c.isalnum() or c in (" ", "_", "-")).strip()
    
    docx_path = os.path.join(output_folder, f"YD_{safe_name}.docx")
    pdf_path = os.path.join(output_folder, f"YD_{safe_name}.pdf")
    
    # Αποθήκευση Word και μετατροπή σε PDF
    doc.save(docx_path)
    convert(docx_path, pdf_path)
    print(f"Έτοιμο: YD_{safe_name}.pdf")

print("\nΟλοκληρώθηκε! Όλα τα αρχεία βρίσκονται στον φάκελο 'output'.")