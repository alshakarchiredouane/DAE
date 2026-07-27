# -*- coding: utf-8 -*-
"""
Générateur de fiche, de note EIE, de Décision (Arabe) et Fiche d'envoi — CRI TTA
Inclut recherche dynamique, correction OCR, coordonnées X/Y globales, 
nettoyage du code projet, extraction intégrale depuis les tables du nouveau PV,
et compilation intelligente de l'historique CRUI (jusqu'à 6 passages).
"""

import os
import re
import sys
import datetime
import unicodedata
import tkinter as tk
from tkinter import ttk, filedialog, messagebox, scrolledtext

# --- Importation des modules ---
try:
    from docx import Document
    from docxtpl import DocxTemplate, InlineImage
    from docx.shared import Mm
    import pytesseract
    from pdf2image import convert_from_path
    from deep_translator import GoogleTranslator
except ImportError as e:
    r = tk.Tk(); r.withdraw()
    messagebox.showerror("Erreur de dépendance", f"Bibliothèque manquante.\nExécutez : python -m pip install python-docx docxtpl pytesseract pdf2image deep-translator\n\nErreur: {e}")
    sys.exit(1)

# --- Configuration OCR ---
pytesseract.pytesseract.tesseract_cmd = r'C:\Program Files\Tesseract-OCR\tesseract.exe'

# =========================================================================
#  CONFIGURATION
# =========================================================================
DEFAUT_LIEU        = "Tanger"
DEFAUT_DIRECTEUR   = "Yassine TAZI"
DEFAUT_ENVOI_NUM   = ""            
A_COMPLETER        = "[à compléter]"

SYNONYMES = {
    "acte_demande":       ["acte demande", "acte", "objet de la demande"],
    "petitionnaire":      ["petitionnaire", "demandeur", "investisseur", "promoteur", "maitre d ouvrage", "investisseur/société"],
    "code_projet":        ["code projet", "code du projet", "code", "n projet", "numero projet"],
    "id_projet":          ["id", "identifiant"],
    "consistance":        ["consistance", "consistance sommaire du projet", "nature du projet", "activite", "description du projet"],
    "situation_projet":   ["situation du projet", "situation", "localite", "localisation du projet", "localisation", "adresse", "lieu du projet"],
    "type_foncier":       ["type du foncier", "type foncier", "nature du foncier", "statut foncier", "type", "nature"],
    "ref_fonciere":       ["ref fonciere", "reference fonciere", "titre foncier", "requisition", "reference du titre", "référence", "reference"],
    "disp_urbanistiques": ["disp urbanistiques", "dispositions urbanistiques", "urbanisme", "documents d urbanisme"],
    "superficie":         ["superficie", "surface", "assiette fonciere"],
    "investissement":     ["investissement", "montant", "cout du projet", "montant d investissement", "cout global"],
    "nombre_emplois":     ["emploi direct", "emplois directs", "nombre d emplois", "emplois", "postes", "nombre d emploi", "emploi"],
    "delai_realisation":  ["delai de realisation", "delai", "duree", "planning de realisation"],
    "enquete_publique":   ["commission de l enquete publique", "enquete publique", "enquete"],
    "historique_crui":    ["historique de la crui", "historique crui", "crui", "avis crui", "historique du dossier", "historique", "passage en commission", "instruction"],
    "intitule_projet":    ["intitule", "intitule du projet", "objet du projet", "nom du projet", "projet"],
}

def dossier_app():
    if getattr(sys, "frozen", False): return os.path.dirname(sys.executable)
    return os.path.dirname(os.path.abspath(__file__))

BASE         = dossier_app()
DEF_FICHE    = os.path.join(BASE, "fiche_modele.docx")
DEF_NOTE     = os.path.join(BASE, "note_modele.docx")
DEF_DECISION = os.path.join(BASE, "decision_modele.docx")
DEF_ENVOI    = os.path.join(BASE, "Fiche d'envoi des notes_modele.docx")

# =========================================================================
#  OUTILS TEXTES & DATES
# =========================================================================
def formater_date_lettres(chaine):
    if not chaine or chaine == A_COMPLETER: return chaine
    m = re.search(r'(\d{1,2})[/-](\d{1,2})[/-](\d{4})', chaine.strip())
    if m:
        jour, mois, annee = m.groups()
        mois_fr = ["janvier", "février", "mars", "avril", "mai", "juin", 
                   "juillet", "août", "septembre", "octobre", "novembre", "décembre"]
        return f"{int(jour)} {mois_fr[int(mois)-1]} {annee}"
    return chaine

def date_lettres_vers_chiffres(date_str):
    if not date_str or date_str == A_COMPLETER: return date_str
    mois_fr = {
        "janvier": "01", "février": "02", "mars": "03", "avril": "04",
        "mai": "05", "juin": "06", "juillet": "07", "août": "08",
        "septembre": "09", "octobre": "10", "novembre": "11", "décembre": "12"
    }
    d_lower = date_str.lower()
    for m, num in mois_fr.items():
        if m in d_lower:
            match = re.search(r'(\d{1,2})\s+' + m + r'\s+(\d{4})', d_lower)
            if match:
                jour = match.group(1).zfill(2)
                annee = match.group(2)
                return f"{jour}/{num}/{annee}"
    return date_str

def sans_accents(txt):
    txt = unicodedata.normalize("NFD", txt)
    return "".join(c for c in txt if unicodedata.category(c) != "Mn")

def normaliser(txt):
    txt = sans_accents(txt or "").lower()
    txt = re.sub(r"[^a-z0-9]+", " ", txt)
    return re.sub(r"\s+", " ", txt).strip()

def trouver_balise(label):
    n = normaliser(label)
    if not n: return None
    for balise, motscles in SYNONYMES.items():
        for mc in motscles:
            if mc and mc in n: return balise
    return None

def premiere_minuscule(txt):
    txt = txt.strip()
    return txt[:1].lower() + txt[1:] if txt else txt

def elision(mot):
    m = premiere_minuscule(mot)
    if not m: return ""
    return ("d\u2019" + m) if sans_accents(m)[0] in "aeiouy" or m[0] in "hàâéèêîôûh" else ("de " + m)

def formater_situation_note(sit):
    if not sit or sit == A_COMPLETER: return A_COMPLETER
    sit_clean = sit.strip()
    sit_lower = sit_clean.lower()
    if sit_lower.startswith("commune"): return re.sub(r"(?i)^commune\s+(de\s+)?", "de la commune de ", sit_clean)
    elif sit_lower.startswith("lot "): return re.sub(r"(?i)^lot\s+", "du lot ", sit_clean)
    elif sit_lower.startswith("lots "): return re.sub(r"(?i)^lots\s+", "des lots ", sit_clean)
    elif sit_lower.startswith("de ") or sit_lower.startswith("d'"): return sit_clean
    else: return "de " + sit_clean

def date_en_arabe(chaine_date):
    if not chaine_date or chaine_date == A_COMPLETER: return A_COMPLETER
    mois_ar = {
        "janvier": "يناير", "février": "فبراير", "mars": "مارس", "avril": "أبريل",
        "mai": "ماي", "juin": "يونيو", "juillet": "يوليوز", "août": "غشت",
        "septembre": "شتنبر", "octobre": "أكتوبر", "novembre": "نونبر", "décembre": "دجنبر"
    }
    date_ar = chaine_date.lower()
    for fr, ar in mois_ar.items():
        if fr in date_ar:
            date_ar = date_ar.replace(fr, ar)
    return date_ar.title() if date_ar == chaine_date.lower() else date_ar

# =========================================================================
#  OCR, TRADUCTION & EXTRACTION PV WORD
# =========================================================================
def extraire_intitule_pv_ocr(chemin_pv, intitule_fr_fallback):
    if not chemin_pv or not os.path.isfile(chemin_pv): 
        return traduire_localisation(intitule_fr_fallback)
    try:
        images = convert_from_path(chemin_pv, first_page=1, last_page=1, poppler_path=r"C:\poppler\bin")
        if not images: raise Exception("Pas d'image PDF")
        
        texte_brut = pytesseract.image_to_string(images[0], lang='ara')
        texte_brut = re.sub(r"\s+", " ", texte_brut.replace("\n", " ").replace("\r", " "))
        
        m = re.search(r"المتعلق\s*بمشروع\s+(.*?)\s+(?:و\s*المتواجدة|تقدمت|بجماعة)", texte_brut)
        if m:
            intitule = m.group(1).strip()
            if intitule.endswith('،') or intitule.endswith(','): intitule = intitule[:-1].strip()
            return intitule
            
        raise Exception("Texte introuvable via Regex OCR")
        
    except Exception as e:
        if intitule_fr_fallback and intitule_fr_fallback != A_COMPLETER:
            try:
                return GoogleTranslator(source='fr', target='ar').translate(intitule_fr_fallback)
            except:
                pass
        return "[إسم المشروع بالعربية]"

def traduire_localisation(texte_fr):
    if not texte_fr or texte_fr == A_COMPLETER: return A_COMPLETER
    try: return GoogleTranslator(source='fr', target='ar').translate(texte_fr)
    except: return "[Erreur Traduction]"

def extraire_infos_pv_crui(chemin):
    res = {
        "passage": "", "date": "", "avis": "", "petitionnaire": "",
        "code_projet": "", "id_projet": "", "consistance": "", "intitule_projet": "",
        "situation_projet": "", "emploi_direct": "", "investissement": "",
        "delai_realisation": "", "type_foncier": "", "ref_fonciere": "",
        "superficie": "", "disp_urbanistiques": ""
    }
    if not chemin or not os.path.isfile(chemin): return res
    
    try:
        doc = Document(chemin)
        
        for t in doc.tables:
            for row in t.rows:
                cells = []
                for c in row.cells:
                    txt = c.text.strip()
                    if not cells or cells[-1] != txt:
                        cells.append(txt)
                        
                for i in range(len(cells)-1):
                    txt_left = re.sub(r'\s+', ' ', cells[i]).lower()
                    txt_right = cells[i+1].strip()
                    
                    if not txt_right: continue
                    
                    if "investisseur/société" in txt_left or "pétitionnaire" in txt_left:
                        if not res["petitionnaire"]: res["petitionnaire"] = txt_right
                    elif "décision de la commission" in txt_left:
                        if not res["avis"]: res["avis"] = re.sub(r'[\r\n]+', ' ', txt_right).strip()
                    elif txt_left == "date" or "date de la réunion" in txt_left:
                        if not res["date"]: res["date"] = formater_date_lettres(txt_right)
                    elif "passage en crui" in txt_left:
                        if not res["passage"]: res["passage"] = txt_right
                    elif txt_left == "code projet":
                        if not res["code_projet"]: res["code_projet"] = txt_right
                    elif "description du projet" in txt_left:
                        if not res["consistance"]: 
                            res["consistance"] = txt_right
                            res["intitule_projet"] = txt_right
                    elif "montant d’investissement" in txt_left or "montant d'investissement" in txt_left:
                        if not res["investissement"]: res["investissement"] = txt_right
                    elif "délai de réalisation" in txt_left or "delai de realisation" in txt_left:
                        if not res["delai_realisation"]: res["delai_realisation"] = txt_right
                    elif "dispositions urbanistiques" in txt_left:
                        if not res["disp_urbanistiques"]: res["disp_urbanistiques"] = txt_right

                txt_row_lower = [c.lower() for c in cells]
                
                if "commune" in txt_row_lower and ("province/préfecture" in txt_row_lower or "province" in txt_row_lower):
                    commune = ""
                    province = ""
                    for i in range(len(cells)-1):
                        if cells[i].lower() == "commune": commune = cells[i+1].strip()
                        if "province/préfecture" in cells[i].lower() or "province" in cells[i].lower(): province = cells[i+1].strip()
                    sit_parts = []
                    if commune: sit_parts.append(f"Commune {commune}")
                    if province: sit_parts.append(f"Province {province}")
                    if sit_parts and not res["situation_projet"]:
                        res["situation_projet"] = ", ".join(sit_parts)
                        
                if "emplois directs" in txt_row_lower:
                    for i in range(len(cells)-1):
                        if cells[i].lower() == "emplois directs":
                            if not res["emploi_direct"]: res["emploi_direct"] = cells[i+1].strip()
                            
                if "nature" in txt_row_lower or "référence" in txt_row_lower or "superficie" in txt_row_lower:
                    for i in range(len(cells)-1):
                        if cells[i].lower() == "nature": res["type_foncier"] = cells[i+1].strip()
                        if cells[i].lower() == "référence" or "réference" in cells[i].lower(): res["ref_fonciere"] = cells[i+1].strip()
                        if cells[i].lower() == "superficie": res["superficie"] = cells[i+1].strip()

        if res["code_projet"]:
            m = re.search(r"ID\s*:?\s*([0-9A-Za-z\-/]+)", res["code_projet"], re.IGNORECASE)
            if m:
                res["id_projet"] = m.group(1).strip()
                res["code_projet"] = re.split(r"(?i)\bID\b", res["code_projet"])[0].strip(" :\n\r-")

    except Exception as e:
        print(f"Erreur extraction PV CRUI Word: {e}")
        
    final_res = {k: v for k, v in res.items() if v}
    if "passage" not in final_res: final_res["passage"] = "Dernier passage"
    if "date" not in final_res: final_res["date"] = A_COMPLETER
    if "avis" not in final_res: final_res["avis"] = A_COMPLETER
    if "petitionnaire" not in final_res: final_res["petitionnaire"] = ""

    return final_res

def trouver_fiche_par_petitionnaire(dossier_fiches, nom_petitionnaire):
    if not os.path.exists(dossier_fiches): return None
    if not nom_petitionnaire: return None

    mots_pet = [m for m in re.split(r'\W+', sans_accents(nom_petitionnaire).lower()) 
                if len(m) > 2 and m not in ['ste', 'societe', 'sarl', 'sarlau', 'les', 'des', 'pour']]
    
    if not mots_pet: return None
    
    meilleur_fichier = None
    meilleur_score = 0
    
    for f in os.listdir(dossier_fiches):
        if not f.endswith('.docx') or f.startswith('~'): continue
        f_norm = sans_accents(f).lower()
        score = sum(1 for mot in mots_pet if mot in f_norm)
        if score > meilleur_score:
            meilleur_score = score
            meilleur_fichier = os.path.join(dossier_fiches, f)
            
    return meilleur_fichier

# =========================================================================
#  EXTRACTION FICHE PROJET (Fallback & Plan de Situation)
# =========================================================================
def extraire_fiche_projet(chemin):
    doc = Document(chemin)
    data = {}
    for t in doc.tables:
        for row in t.rows:
            cells = row.cells
            num_cells = len(cells)
            
            if num_cells >= 1:
                est_fusionnee = (num_cells == 1) or all(c._tc is cells[0]._tc for c in cells)
                if est_fusionnee:
                    txt = cells[0].text.strip()
                    if len(txt) > 15 and "intitule_projet" not in data:
                        if not re.match(r"^(royaume|wilaya|province|pr[eé]fecture|centre)", txt, re.IGNORECASE):
                            data["intitule_projet"] = txt
                    continue

            for i in range(num_cells):
                if i > 0 and cells[i]._tc is cells[i-1]._tc: continue
                label = cells[i].text.strip()
                if not label: continue
                balise = trouver_balise(label)
                
                if balise:
                    j = i + 1
                    while j < num_cells and cells[j]._tc is cells[i]._tc: j += 1 
                    if j < num_cells:
                        valeur = cells[j].text.strip()
                        if balise == "petitionnaire":
                            valeur = re.sub(r"(?i)\bICE\s*:?\s*\d+", "", valeur).strip()
                            valeur = re.sub(r"[\r\n]+$", "", valeur).strip()

                        val_actuelle = data.get(balise, "").strip()
                        if not val_actuelle or val_actuelle == "-":
                            if valeur: data[balise] = valeur

                        if balise == "situation_projet":
                            blips = cells[j]._element.xpath('.//a:blip')
                            if blips:
                                rId = blips[0].get('{http://schemas.openxmlformats.org/officeDocument/2006/relationships}embed')
                                data["image_blob"] = doc.part.related_parts[rId].blob
                                data["image_ext"] = doc.part.related_parts[rId].content_type.split('/')[-1]

    if "code_projet" in data:
        m = re.search(r"ID\s*:?\s*([0-9A-Za-z\-/]+)", data["code_projet"])
        if m and "id_projet" not in data:
            data["id_projet"] = m.group(1)
            data["code_projet"] = re.split(r"\bID\b", data["code_projet"])[0].strip(" :\n")

    return data

def extraire_societe(petitionnaire, intitule):
    source = petitionnaire or intitule or ""
    m = re.search(r"soci[ée]t[ée]\s+(.+)", source, re.IGNORECASE)
    nom = m.group(1) if m else source
    nom = re.split(r"\b(sarlau|sarl|s\.?a\.?r\.?l|s\.?a\b|sas|snc|scs|representee?|represente|-)\b", nom, flags=re.IGNORECASE)[0]
    return nom.strip(" .,-\u2013").upper() if nom else ""

def deriver_note(data):
    d = dict(data)
    hist = data.get("historique_crui", "")
    txt_enquete = data.get("enquete_publique", "")
    
    cons = data.get("consistance", "")
    d["objet_projet"] = elision(cons) if cons else A_COMPLETER
    d["situation_note"] = formater_situation_note(data.get("situation_projet", ""))
    d["societe"] = extraire_societe(data.get("petitionnaire", ""), data.get("intitule_projet", "")) or A_COMPLETER
    
    m_enq = re.search(r"(?:enqu[eê]te\s*publique).*?(?:le|du)\s*([0-9]{1,2}(?:er)?\s+[a-zA-Zûé]+\s+[0-9]{4}|[0-9]{1,2}[/.-][0-9]{1,2}[/.-][0-9]{4})", hist + " " + txt_enquete, re.IGNORECASE)
    if m_enq:
        date_brute = m_enq.group(1).strip()
        d["date_enquete_publique"] = formater_date_lettres(date_brute)
        d["enquete_publique"] = f"La Commission chargée de l'enquête publique s'est réunie le {d['date_enquete_publique']}, sans enregistrer aucune remarque ou doléance de la part du public."
    else:
        d["date_enquete_publique"] = A_COMPLETER
        d["enquete_publique"] = txt_enquete if txt_enquete else A_COMPLETER

    # Nouveau système d'extraction des anciens passages (jusqu'à 6)
    lignes_hist = [l.strip() for l in re.split(r"[\r\n]+", hist) if l.strip()]
    for p in ["1er", "2eme", "3eme", "4eme", "5eme", "6eme"]:
        d[f"date_{p}_passage"] = A_COMPLETER
        d[f"avis_{p}_passage"] = A_COMPLETER
        
    for ligne in lignes_hist:
        ligne_clean = ligne.strip(" -;")
        m_date = re.search(r"([0-9]{1,2}(?:er)?\s+[a-zA-Zûé]+\s+[0-9]{4}|[0-9]{1,2}[/.-][0-9]{1,2}[/.-][0-9]{4})", ligne_clean)
        
        p_match = None
        if re.search(r"\b1er\b", ligne_clean, re.IGNORECASE): p_match = "1er"
        elif re.search(r"\b2[eè]me\b", ligne_clean, re.IGNORECASE): p_match = "2eme"
        elif re.search(r"\b3[eè]me\b", ligne_clean, re.IGNORECASE): p_match = "3eme"
        elif re.search(r"\b4[eè]me\b", ligne_clean, re.IGNORECASE): p_match = "4eme"
        elif re.search(r"\b5[eè]me\b", ligne_clean, re.IGNORECASE): p_match = "5eme"
        elif re.search(r"\b6[eè]me\b", ligne_clean, re.IGNORECASE): p_match = "6eme"
        
        if p_match:
            if m_date:
                d[f"date_{p_match}_passage"] = m_date.group(1).strip()
                avis = ligne_clean.replace(m_date.group(0), "")
            else:
                avis = ligne_clean
                
            avis = re.sub(r"^(?:\s*(?:1er|2[eè]me|3[eè]me|4[eè]me|5[eè]me|6[eè]me)\s+passage.*?(?::|-)+)+", "", avis, flags=re.IGNORECASE)
            avis = re.sub(r"^(?:\s*(?:le|du|en commission|en CRUI|:|-)+)+", "", avis, flags=re.IGNORECASE)
            d[f"avis_{p_match}_passage"] = avis.strip(" -:;.")

    d["fait_a"] = DEFAUT_LIEU
    d["date_note"] = datetime.date.today().strftime("%d/%m/%Y")
    d["envoi_num"] = DEFAUT_ENVOI_NUM
    d["directeur_general"] = DEFAUT_DIRECTEUR
    return d

# =========================================================================
#  MOTEUR DE GÉNÉRATION
# =========================================================================
def generer_documents(chem_fiche, chem_pv_cloture, pv_crui_data, modeles, vars_manuelles, dossier_sortie, unique_suffix, callback_log):
    brut = extraire_fiche_projet(chem_fiche)
    
    for key, val in pv_crui_data.items():
        if val and val != A_COMPLETER:
            brut[key] = val
            
    ctx_base = deriver_note(brut)
    
    ctx_base["date_CRUI"] = pv_crui_data.get("date", A_COMPLETER)
    ctx_base["avis_CRUI"] = pv_crui_data.get("avis", A_COMPLETER)

    # --- INJECTION GLOBALE DES NOUVELLES VARIABLES ---
    ctx_base["coordonnes_x"] = vars_manuelles.get("coord_x", "")
    ctx_base["coordonnes_y"] = vars_manuelles.get("coord_y", "")
    
    petitionnaire_nom = str(pv_crui_data.get("petitionnaire", brut.get("petitionnaire", "")))
    ctx_base["PETITIONNAIRE"] = petitionnaire_nom.upper()
    ctx_base["date_aujourdhui"] = datetime.date.today().strftime("%d/%m/%Y")
    
    # -------------------------------------------------------------------------
    # CONSTRUCTION INTELLIGENTE DU BLOC "HISTORIQUE CRUI" (Pour la balise compilée)
    # -------------------------------------------------------------------------
    map_passages = {
        "premier": "1er", "deuxième": "2ème", "troisième": "3ème", 
        "quatrième": "4ème", "cinquième": "5ème", "sixième": "6ème"
    }
    passage_brut = pv_crui_data.get("passage", "").lower()
    curr_num_str = "Dernier"
    for k, v in map_passages.items():
        if k in passage_brut:
            curr_num_str = v
            break
    if curr_num_str == "Dernier":
        m_num = re.search(r"(1er|2[eè]me|3[eè]me|4[eè]me|5[eè]me|6[eè]me)", passage_brut)
        if m_num: curr_num_str = m_num.group(1)

    lignes_compil = []
    niveaux = ["1er", "2eme", "3eme", "4eme", "5eme", "6eme"]
    for p in niveaux:
        if curr_num_str.replace("è", "e") == p:
            break 
        
        d_val = ctx_base.get(f"date_{p}_passage", A_COMPLETER)
        a_val = ctx_base.get(f"avis_{p}_passage", A_COMPLETER)
        
        if d_val != A_COMPLETER or a_val != A_COMPLETER:
            p_display = "1er" if p == "1er" else p[0] + "ème"
            ligne = f"- {p_display} passage en commission"
            if d_val != A_COMPLETER: 
                ligne += f" le {d_val}"
            if a_val != A_COMPLETER:
                ligne += f" : {a_val}"
                if not ligne.endswith("."): ligne += "."
            lignes_compil.append(ligne)

    # Ajout du passage en cours depuis le PV avec formatage demandé
    avis_crui_clean = ctx_base['avis_CRUI'].strip(" -:;.")
    date_crui_chiffres = date_lettres_vers_chiffres(ctx_base['date_CRUI'])
    ligne_actuelle = f"- {curr_num_str} passage en commission le {date_crui_chiffres} : {avis_crui_clean}"
    if not ligne_actuelle.endswith("."): ligne_actuelle += "."
    lignes_compil.append(ligne_actuelle)

    ctx_base["historique_crui_compile"] = "\n".join(lignes_compil)
    # -------------------------------------------------------------------------

    callback_log("  -> Lecture OCR du PV d'enquête publique...")
    ctx_base["intitule_enquete"] = extraire_intitule_pv_ocr(chem_pv_cloture, ctx_base.get("intitule_projet", ""))
    
    callback_log("  -> Traduction de la localisation en arabe...")
    ctx_base["localisation_arabe"] = traduire_localisation(ctx_base.get("situation_projet", ""))
    
    annee = datetime.date.today().year
    num_brut = vars_manuelles.get("num_decision", "").strip()
    ctx_base["numero_décision"] = f"\u202A{num_brut}/EIE/{annee}\u202C" if num_brut else A_COMPLETER

    ctx_base["date_PSSE"] = formater_date_lettres(vars_manuelles.get("date_PSSE", ""))
    ctx_base["date_satisfaction"] = formater_date_lettres(vars_manuelles.get("date_satisfaction", ""))
    
    dept = vars_manuelles.get("dept_reserves", "").strip()
    if dept and ctx_base["date_satisfaction"]:
        vowels = "aeiouyh"
        dept_clean = dept
        if dept_clean.lower().startswith("le "): dept_str = "du " + dept_clean[3:]
        elif dept_clean.lower().startswith("la "): dept_str = "de " + dept_clean
        elif dept_clean.lower().startswith("l'"): dept_str = "de " + dept_clean
        elif dept_clean.lower().startswith("les "): dept_str = "des " + dept_clean[4:]
        else:
            dept_str = "de l'" + dept_clean if sans_accents(dept_clean)[0].lower() in vowels else "de " + dept_clean
        ctx_base["paragraphe_reserves"] = f"A cet effet, le département {dept_str} a levé ses réserves en date du {ctx_base['date_satisfaction']}."
    else:
        ctx_base["paragraphe_reserves"] = ""

    ctx_fr = dict(ctx_base)
    ctx_ar = dict(ctx_base)

    ctx_ar["date_CRUI"] = date_en_arabe(ctx_base["date_CRUI"])
    ctx_ar["date_satisfaction"] = date_en_arabe(ctx_base["date_satisfaction"])
    
    if "code_projet" in ctx_ar:
        ctx_ar["code_projet"] = re.sub(r'(?i)/C[1-4]\b', '', ctx_ar["code_projet"])

    fichiers_crees = []
    temp_img = None
    
    if "image_blob" in brut:
        temp_img = os.path.join(dossier_sortie, f"temp_map_{unique_suffix}.{brut.get('image_ext', 'png')}")
        with open(temp_img, "wb") as f: f.write(brut["image_blob"])

    for key, chemin_modele in modeles.items():
        if not chemin_modele or not os.path.isfile(chemin_modele): continue
        
        tpl = DocxTemplate(chemin_modele)
        
        if key == "decision":
            ctx_actif = ctx_ar
        else:
            ctx_actif = ctx_fr
            if temp_img and key == "fiche" and os.path.exists(temp_img):
                ctx_actif["plan_situation"] = InlineImage(tpl, image_descriptor=temp_img, width=Mm(150))
            else:
                ctx_actif["plan_situation"] = ""
            
        tpl.render(ctx_actif, autoescape=True)
        
        noms_fichiers = {
            "fiche": f"1_Fiche_{unique_suffix}.docx",
            "note":  f"2_Note_{unique_suffix}.docx",
            "decision": f"3_Decision_Arabe_{unique_suffix}.docx",
            "envoi": f"4_Fiche_Envoi_{unique_suffix}.docx"
        }
        sortie = os.path.join(dossier_sortie, noms_fichiers[key])
        tpl.save(sortie)
        fichiers_crees.append(sortie)

    if temp_img and os.path.exists(temp_img):
        try: os.remove(temp_img)
        except: pass

    return fichiers_crees, ctx_base

# =========================================================================
#  INTERFACE GRAPHIQUE (GUI)
# =========================================================================
class App(tk.Tk):
    def __init__(self):
        super().__init__()
        self.title("Générateur Automatisé (Fiche, Note & Décision OCR) — CRI TTA")
        self.geometry("820x900")
        self.configure(padx=16, pady=16)

        self.v_pv_crui = tk.StringVar() 
        self.v_pv_cloture = tk.StringVar() 
        self.v_fiche = tk.StringVar(value=DEF_FICHE if os.path.isfile(DEF_FICHE) else "")
        self.v_note  = tk.StringVar(value=DEF_NOTE if os.path.isfile(DEF_NOTE) else "")
        self.v_decision = tk.StringVar(value=DEF_DECISION if os.path.isfile(DEF_DECISION) else "")
        self.v_envoi = tk.StringVar(value=DEF_ENVOI if os.path.isfile(DEF_ENVOI) else "")
        self.v_out   = tk.StringVar(value=BASE)

        self.v_num_decision = tk.StringVar(value="43")
        self.v_date_psse = tk.StringVar(value="")
        self.v_dept_reserves = tk.StringVar(value="")
        self.v_date_satisfaction = tk.StringVar(value="")
        self.v_coord_x = tk.StringVar(value="")
        self.v_coord_y = tk.StringVar(value="")

        ttk.Label(self, text="Générateur de Documents (OCR & Extraction Master PV)", font=("Segoe UI", 14, "bold")).grid(row=0, column=0, columnspan=3, sticky="w", pady=(0, 10))

        self._ligne("1. PV de la CRUI (Word) :", self.v_pv_crui, 1, lambda: self._pick(self.v_pv_crui, [("Word", "*.docx")]))
        self._ligne("2. PV Enquête Clôture (PDF) :", self.v_pv_cloture, 2, lambda: self._pick(self.v_pv_cloture, [("Fichiers PDF", "*.pdf")]))
        
        ttk.Separator(self, orient='horizontal').grid(row=3, column=0, columnspan=3, sticky="ew", pady=10)
        self._ligne("Modèle de Fiche :", self.v_fiche, 4, lambda: self._pick(self.v_fiche, [("Word", "*.docx")]))
        self._ligne("Modèle de Note :", self.v_note, 5, lambda: self._pick(self.v_note, [("Word", "*.docx")]))
        self._ligne("Modèle Décision (Arabe) :", self.v_decision, 6, lambda: self._pick(self.v_decision, [("Word", "*.docx")]))
        self._ligne("Modèle Fiche d'envoi :", self.v_envoi, 7, lambda: self._pick(self.v_envoi, [("Word", "*.docx")]))
        
        self._ligne("Dossier de sortie :", self.v_out, 8, self._pick_out)

        lf = ttk.LabelFrame(self, text=" Données Manuelles Complémentaires ", padding=10)
        lf.grid(row=9, column=0, columnspan=3, sticky="ew", pady=15)
        lf.columnconfigure(1, weight=1)

        ttk.Label(lf, text="Numéro de décision (ex: 43) :").grid(row=0, column=0, sticky="w", pady=4)
        ttk.Entry(lf, textvariable=self.v_num_decision).grid(row=0, column=1, sticky="ew", padx=6, pady=4)

        ttk.Label(lf, text="Date de dépôt PSSE :").grid(row=1, column=0, sticky="w", pady=4)
        ttk.Entry(lf, textvariable=self.v_date_psse).grid(row=1, column=1, sticky="ew", padx=6, pady=4)
        
        ttk.Label(lf, text="Département levant réserves :").grid(row=2, column=0, sticky="w", pady=4)
        ttk.Entry(lf, textvariable=self.v_dept_reserves).grid(row=2, column=1, sticky="ew", padx=6, pady=4)

        ttk.Label(lf, text="Date levée réserves :").grid(row=3, column=0, sticky="w", pady=4)
        ttk.Entry(lf, textvariable=self.v_date_satisfaction).grid(row=3, column=1, sticky="ew", padx=6, pady=4)
        
        ttk.Label(lf, text="Coordonnée X :").grid(row=4, column=0, sticky="w", pady=4)
        ttk.Entry(lf, textvariable=self.v_coord_x).grid(row=4, column=1, sticky="ew", padx=6, pady=4)

        ttk.Label(lf, text="Coordonnée Y :").grid(row=5, column=0, sticky="w", pady=4)
        ttk.Entry(lf, textvariable=self.v_coord_y).grid(row=5, column=1, sticky="ew", padx=6, pady=4)

        self.btn = ttk.Button(self, text="Lancer la génération", command=self.lancer)
        self.btn.grid(row=10, column=0, columnspan=3, pady=10, ipady=5)

        self.log = scrolledtext.ScrolledText(self, height=8, wrap="word", font=("Consolas", 9))
        self.log.grid(row=11, column=0, columnspan=3, sticky="nsew")
        self.log.insert("end", "Prêt. En attente des fichiers...\n")
        self.log.configure(state="disabled")

        self.columnconfigure(1, weight=1)
        self.rowconfigure(11, weight=1)

    def _ligne(self, lib, var, row, cmd):
        ttk.Label(self, text=lib).grid(row=row, column=0, sticky="w", pady=4)
        ttk.Entry(self, textvariable=var).grid(row=row, column=1, sticky="ew", padx=6, pady=4)
        ttk.Button(self, text="Parcourir…", command=cmd, width=12).grid(row=row, column=2, pady=4)

    def _pick(self, var, f_types):
        c = filedialog.askopenfilename(filetypes=f_types)
        if c: var.set(c)

    def _pick_out(self):
        d = filedialog.askdirectory()
        if d: self.v_out.set(d)

    def ecrire_log(self, txt):
        self.log.configure(state="normal")
        self.log.insert("end", txt + "\n")
        self.log.see("end")
        self.log.configure(state="disabled")
        self.update_idletasks()

    def lancer(self):
        pv_crui_path = self.v_pv_crui.get().strip()
        if not pv_crui_path or not os.path.isfile(pv_crui_path):
            messagebox.showwarning("Erreur", "Veuillez sélectionner le PV de la CRUI (Word).")
            return
            
        dossier_pv = os.path.dirname(pv_crui_path)
        dossier_parent = os.path.dirname(dossier_pv)
        dossier_fiches = os.path.join(dossier_parent, "Fiches de projets")
        
        if not os.path.exists(dossier_fiches):
            messagebox.showerror("Erreur", f"Dossier introuvable :\n{dossier_fiches}\n\nVérifiez l'arborescence.")
            return

        self.ecrire_log("--- DÉBUT DE L'ANALYSE ---")
        self.ecrire_log("  -> Extraction Globale des données depuis le PV CRUI Word...")
        pv_crui_data = extraire_infos_pv_crui(pv_crui_path)
        pet_pv = pv_crui_data.get("petitionnaire", "")
        
        if not pet_pv:
            messagebox.showerror("Erreur", "Impossible de trouver l'Investisseur/Société dans le PV de la CRUI.")
            return
            
        self.ecrire_log(f"     [+] Investisseur trouvé : {pet_pv}")
        self.ecrire_log(f"     [+] {pv_crui_data['passage']} du {pv_crui_data['date']} : {pv_crui_data['avis'][:30]}...")

        # --- Filet de sécurité ---
        fiche_chemin = trouver_fiche_par_petitionnaire(dossier_fiches, pet_pv)
        
        if not fiche_chemin:
            self.ecrire_log(f"  ⚠️ Fiche introuvable automatiquement pour '{pet_pv}'. Ouverture de la sélection manuelle...")
            
            rep = messagebox.askyesno(
                "Fiche source introuvable", 
                f"Le script n'a pas réussi à identifier avec certitude la fiche source pour :\n\n'{pet_pv}'\n\nSouhaitez-vous la sélectionner manuellement avec votre souris ?"
            )
            
            if rep:
                fiche_chemin = filedialog.askopenfilename(
                    initialdir=dossier_fiches, 
                    title=f"Sélectionnez la fiche pour : {pet_pv}", 
                    filetypes=[("Fichiers Word", "*.docx")]
                )
                
            if not fiche_chemin:
                self.ecrire_log("❌ Opération annulée : Aucune fiche source n'a été sélectionnée.")
                return

        self.ecrire_log(f"  -> Fiche correspondante utilisée (Plan de situation) :\n     {os.path.basename(fiche_chemin)}")

        modeles = {
            "fiche": self.v_fiche.get().strip(),
            "note": self.v_note.get().strip(),
            "decision": self.v_decision.get().strip(),
            "envoi": self.v_envoi.get().strip()
        }
        vars_manu = {
            "num_decision": self.v_num_decision.get().strip(),
            "date_PSSE": self.v_date_psse.get().strip(),
            "dept_reserves": self.v_dept_reserves.get().strip(),
            "date_satisfaction": self.v_date_satisfaction.get().strip(),
            "coord_x": self.v_coord_x.get().strip(),
            "coord_y": self.v_coord_y.get().strip()
        }
        
        out = self.v_out.get().strip() or BASE
        pv_cloture_path = self.v_pv_cloture.get().strip()
        
        self.btn.config(state="disabled")
        
        try:
            base_name = os.path.splitext(os.path.basename(fiche_chemin))[0]
            fichiers, ctx = generer_documents(
                fiche_chemin, pv_cloture_path, pv_crui_data, modeles, vars_manu, out, base_name, self.ecrire_log
            )
            
            self.ecrire_log("  -> Fichiers générés avec succès :")
            for f in fichiers: self.ecrire_log("     • " + os.path.basename(f))
            
            if ctx.get("intitule_enquete") == "[إسم المشروع بالعربية]":
                self.ecrire_log("  ⚠️ Attention : Impossible de récupérer l'intitulé (OCR + Traduction ont échoué).")

            self.ecrire_log("\n✅ TERMINÉ AVEC SUCCÈS.")
            try: os.startfile(out)
            except: pass
            
        except Exception as e:
            self.ecrire_log(f"\n❌ ERREUR CRITIQUE: {e}")
            messagebox.showerror("Erreur", str(e))
        finally:
            self.btn.config(state="normal")

if __name__ == "__main__":
    App().mainloop()