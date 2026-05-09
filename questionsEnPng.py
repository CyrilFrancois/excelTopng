import os
import re
import ezodf
from pptx import Presentation
import win32com.client

# --- CONFIGURATION ---
SOURCE_ODS = "Questions.ods"
TEMPLATE_PPTX = "Template - 2 Verso.pptx"
OUT_PPTX_DIR = os.path.abspath("Liste question - pptx")
OUT_PNG_DIR = os.path.abspath("Liste question - png")

def process_shape(shape, q, r, n):
    replacements = 0
    if shape.has_text_frame:
        replacements += replace_in_text_frame(shape.text_frame, q, r, n)
    
    # GESTION DES TABLEAUX (Correction de l'itération sur les cellules)
    if shape.has_table:
        for row in shape.table.rows:
            for cell in row.cells: # .cells est indispensable ici
                replacements += replace_in_text_frame(cell.text_frame, q, r, n)
    return replacements

def replace_in_text_frame(tf, q, r, n):
    found_in_frame = 0
    for paragraph in tf.paragraphs:
        # On travaille sur le texte complet du paragraphe pour gérer les runs coupés
        full_text = "".join(run.text for run in paragraph.runs)
        
        # Dictionnaire des remplacements pour boucler proprement
        targets = {
            "[A REMPLACER PAR LA QUESTION]": q,
            "[A REMPLACER PAR LA REPONSE]": r,
            "NNN": n
        }
        
        for tag, value in targets.items():
            if tag in full_text:
                # Si la balise est présente, on nettoie les runs et on injecte le texte
                # Cela garantit le remplacement même si le tag était fractionné en interne[cite: 1]
                for i, run in enumerate(paragraph.runs):
                    if i == 0:
                        run.text = full_text.replace(tag, value)
                        full_text = run.text # Mise à jour pour le tag suivant si présent
                    else:
                        run.text = ""
                found_in_frame += 1
    return found_in_frame

def run_process():
    print("--- DÉMARRAGE DE LA GÉNÉRATION (Correction Tableaux) ---")
    count = 0
    os.makedirs(OUT_PPTX_DIR, exist_ok=True)
    os.makedirs(OUT_PNG_DIR, exist_ok=True)

    try:
        ods = ezodf.opendoc(SOURCE_ODS)
        sheet = ods.sheets[0]
        
        for row_ods in sheet.rows():
            for cell_ods in row_ods:
                content = cell_ods.value
                if content and isinstance(content, str) and "Réponse" in content:
                    match = re.search(r'(.*?)\s*Réponse\s*:\s*(.*?)\s*(\d+)$', content.strip(), re.DOTALL | re.IGNORECASE)
                    
                    if match:
                        q_val, r_val, n_raw = match.group(1).strip(), match.group(2).strip(), match.group(3).strip()
                        n_val = n_raw.zfill(3)
                        
                        prs = Presentation(TEMPLATE_PPTX)
                        total_found = 0
                        
                        for slide in prs.slides:
                            for shape in slide.shapes:
                                total_found += process_shape(shape, q_val, r_val, n_val)

                        prs.save(os.path.join(OUT_PPTX_DIR, f"{n_val}.pptx"))
                        print(f" -> Carte {n_val} : PPTX OK ({total_found}/3 remplacements)")
                        count += 1

        if count > 0:
            print(f"\n--- EXPORT PNG VIA POWERPOINT ---")
            export_png_windows(OUT_PPTX_DIR, OUT_PNG_DIR)

    except Exception as e:
        print(f"ERREUR : {e}")

def export_png_windows(pptx_folder, png_folder):
    try:
        app = win32com.client.Dispatch("PowerPoint.Application")
        for file in os.listdir(pptx_folder):
            if file.endswith(".pptx"):
                pres = app.Presentations.Open(os.path.join(pptx_folder, file), WithWindow=False)
                # Export 300 DPI approx pour format Poker[cite: 1]
                pres.Slides(1).Export(os.path.join(png_folder, file.replace(".pptx", ".png")), "PNG", 1050, 750)
                pres.Close()
                print(f" Image générée : {file.replace('.pptx', '.png')}")
        app.Quit()
    except Exception as e:
        print(f"Erreur Export : {e}")

if __name__ == "__main__":
    run_process()
    input("\nFini! Appuyez sur Entrée pour quitter...")