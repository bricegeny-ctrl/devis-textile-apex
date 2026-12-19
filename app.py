from datetime import datetime
import json
import os
import re
import unicodedata
import urllib.parse
from google.oauth2.service_account import Credentials
import gspread
import pandas as pd
from reportlab.lib import colors
from reportlab.lib.pagesizes import A4
from reportlab.lib.styles import ParagraphStyle, getSampleStyleSheet
from reportlab.platypus import Image as RLImage, Paragraph, SimpleDocTemplate, Spacer, Table, TableStyle
import requests
import streamlit as st

CATALOGUE_FILE = "catalogue_print.xlsx"
COMPTEUR_FILE = "compteur_devis.json"
PDF_DIR = "devis_pdf"
RIB_APEX = (
    "RIB / IBAN : FR76 1027 8080 0400 0212 6910 264 — BIC : CMCIFR2A — Dom."
    " CCM Marnay — Tit. APEX BUSINESS & COM"
)
PENNYLANE_API_BASE = "https://app.pennylane.com/api/external/v2"

st.set_page_config(page_title="Gestionnaire de Devis - APEX", layout="wide")


def obtenir_utilisateur_et_role():
  email_connecte = ""
  nom_connecte = ""
  est_admin = False

  try:
    if getattr(st, "user", None) and getattr(st.user, "is_logged_in", False):
      email_connecte = (getattr(st.user, "email", "") or "").strip().lower()
      nom_connecte = (getattr(st.user, "name", "") or "").strip()
  except Exception:
    pass

  if email_connecte:
    est_admin = email_connecte in {
        "contact@apex-bc.fr",
        "brice.geny@apex-bc.fr",
    }
    return nom_connecte or email_connecte, email_connecte, est_admin

  # Mode sans authentification SSO : accès Admin protégé par mot de passe (st.secrets["ADMIN_PASSWORD"])
  st.sidebar.markdown("---")
  st.sidebar.subheader("🔐 Session & Droits")
  profil_choisi = st.sidebar.selectbox(
      "Mode d'accès",
      ["Utilisateur standard", "Brice Geny (Admin)"],
      key="select_profil_session",
  )

  if profil_choisi == "Brice Geny (Admin)":
    admin_pwd_secret = str(st.secrets.get("ADMIN_PASSWORD", "")).strip()
    if not admin_pwd_secret:
      st.sidebar.warning(
          "⚠️ Ajoutez `ADMIN_PASSWORD` dans les Secrets Streamlit pour activer"
          " la protection Admin."
      )
      nom_connecte = "Utilisateur standard"
      est_admin = False
    else:
      pwd_saisi = st.sidebar.text_input(
          "Mot de passe Admin",
          type="password",
          key="input_admin_password",
      )
      if pwd_saisi == admin_pwd_secret:
        nom_connecte = "Brice Geny"
        email_connecte = "contact@apex-bc.fr"
        est_admin = True
        st.sidebar.success("🔓 Accès Admin déverrouillé")
      else:
        if pwd_saisi:
          st.sidebar.error("Mot de passe incorrect.")
        else:
          st.sidebar.info("Saisissez le mot de passe pour accéder au profil Admin.")
        nom_connecte = "Utilisateur standard"
        est_admin = False
  else:
    nom_connecte = st.sidebar.text_input(
        "Nom / Identifiant utilisateur",
        value="Utilisateur standard",
        key="input_nom_utilisateur",
    ).strip()
    est_admin = False

  return nom_connecte, email_connecte, est_admin


utilisateur_nom, utilisateur_email, est_admin = obtenir_utilisateur_et_role()


# --- CONNEXION GOOGLE SHEETS DIRECTE (GSPREAD) ---
SCOPES = [
    "https://www.googleapis.com/auth/spreadsheets",
    "https://www.googleapis.com/auth/drive",
]


def obtenir_client_gspread():
  try:
    if "gcp_service_account" in st.secrets:
      creds_dict = dict(st.secrets["gcp_service_account"])
      creds = Credentials.from_service_account_info(creds_dict, scopes=SCOPES)
      return gspread.authorize(creds)
  except Exception as e:
    st.error(f"Erreur d'authentification Google Sheets : {e}")
  return None


@st.cache_data(ttl=60, show_spinner=False)
def _charger_crm_gsheets_cache():
  client = obtenir_client_gspread()
  if not client:
    return pd.DataFrame()
  try:
    sh = client.open("CRM_Apex")
    sheet = sh.sheet1
    data = sheet.get_all_records(value_render_option="UNFORMATTED_VALUE")
    if not data:
      return pd.DataFrame()

    df = pd.DataFrame(data)

    for col in ["Total_HT", "Total_TTC"]:
      if col in df.columns:
        df[col] = (
            df[col]
            .astype(str)
            .str.replace("€", "", regex=False)
            .str.replace("\xa0", "", regex=False)
            .str.replace(" ", "", regex=False)
            .str.replace(",", ".", regex=False)
        )
        df[col] = pd.to_numeric(df[col], errors="coerce").fillna(0.0)

    return df
  except Exception as e:
    st.error(f"❌ Erreur lors du chargement du CRM : {e}")
    return pd.DataFrame()


def charger_crm_gsheets():
  return _charger_crm_gsheets_cache().copy()


def _extraire_sequence_prefixe(num_str, prefix):
  s = str(num_str or "").strip()
  if "_" in s and s.startswith(prefix):
    parts = s.split("_", 1)
    if parts[1].isdigit():
      return int(parts[1])
  return 0


def obtenir_prochain_numero_devis():
  annee = datetime.now().strftime("%Y")
  mois = datetime.now().strftime("%m")
  jour = datetime.now().strftime("%d")
  prefix = f"{annee}/{mois}/{jour}"
  max_seq = 0

  if os.path.exists(COMPTEUR_FILE):
    try:
      with open(COMPTEUR_FILE, "r") as f:
        data = json.load(f)
        max_seq = max(
            max_seq, _extraire_sequence_prefixe(data.get("dernier_num", ""), prefix)
        )
    except Exception:
      pass

  try:
    df_crm = charger_crm_gsheets()
    if not df_crm.empty and "Numero_Devis" in df_crm.columns:
      for val in df_crm["Numero_Devis"].tolist():
        max_seq = max(max_seq, _extraire_sequence_prefixe(val, prefix))
  except Exception:
    pass

  nouveau = f"{prefix}_{max_seq + 1:08d}"
  try:
    with open(COMPTEUR_FILE, "w") as f:
      json.dump({"dernier_num": nouveau}, f)
  except Exception:
    pass
  return nouveau


def _trouver_ligne_numero_devis(sheet, num_devis):
  cible = str(num_devis or "").strip()
  if not cible:
    return None
  entetes = sheet.row_values(1)
  if "Numero_Devis" not in entetes:
    return None
  col_idx = entetes.index("Numero_Devis") + 1
  valeurs = sheet.col_values(col_idx)
  for idx_row in range(2, len(valeurs) + 1):
    if str(valeurs[idx_row - 1]).strip() == cible:
      return idx_row
  return None


def enregistrer_dans_crm_gsheets(devis_data, autoriser_ecrasement=False):
  devis_data_propre = {
      k: ("" if pd.isna(v) else v) for k, v in devis_data.items()
  }

  client = obtenir_client_gspread()
  if not client:
    st.error("❌ Erreur : Impossible de se connecter à Google Sheets.")
    return

  try:
    sh = client.open("CRM_Apex")
    sheet = sh.sheet1

    entetes_actuels = sheet.row_values(1)

    if not entetes_actuels or "Lignes_Articles" not in entetes_actuels:
      entetes_actuels = list(devis_data_propre.keys())
      sheet.update("A1", [entetes_actuels])

    num_devis = str(devis_data_propre.get("Numero_Devis", "")).strip()
    ligne_existante = _trouver_ligne_numero_devis(sheet, num_devis)

    if ligne_existante and not autoriser_ecrasement:
      # Sécurité anti-écrasement : alloue un numéro suivant plutôt que d'écraser un devis existant
      num_devis = obtenir_prochain_numero_devis()
      devis_data_propre["Numero_Devis"] = num_devis
      if devis_data_propre.get("Entreprise"):
        devis_data_propre["Deal_ID"] = ""
      ligne_existante = None

    ligne_a_ecrire = [devis_data_propre.get(col, "") for col in entetes_actuels]

    if ligne_existante:
      sheet.update(f"A{ligne_existante}", [ligne_a_ecrire])
    else:
      sheet.append_row(ligne_a_ecrire)

    _charger_crm_gsheets_cache.clear()
  except Exception as e:
    st.error(f"❌ Erreur lors de l'enregistrement CRM : {e}")


def mettre_a_jour_statut_gsheets(num_devis, nouveau_statut):
  client = obtenir_client_gspread()
  if client:
    try:
      sheet = client.open("CRM_Apex").sheet1
      ligne_num = _trouver_ligne_numero_devis(sheet, num_devis)
      if ligne_num:
        entetes = sheet.row_values(1)
        col_idx = (
            entetes.index("Statut") + 1
            if "Statut" in entetes
            else (
                entetes.index("Statut du Devis") + 1
                if "Statut du Devis" in entetes
                else 12
            )
        )
        sheet.update_cell(ligne_num, col_idx, nouveau_statut)
        _charger_crm_gsheets_cache.clear()
    except Exception as e:
      st.error(f"❌ Erreur lors de la mise à jour du statut dans GSheets : {e}")


# --- GRILLES TARIFAIRES OFFICIELLES ---
def obtenir_tarif_dtf_unitaire(type_textile, emplacement, qte_totale):
  grille_fin = {
      "Cœur (13x9 cm)": [
          (5, 6.00),
          (9, 4.50),
          (19, 3.60),
          (29, 2.81),
          (39, 2.50),
          (49, 2.40),
          (99, 2.00),
          (249, 1.80),
          (499, 1.60),
          (999, 1.40),
          (5000, 1.20),
          (float("inf"), 0.70),
      ],
      "Dos D10 (20x13 cm)": [
          (5, 7.92),
          (9, 6.50),
          (19, 5.50),
          (29, 5.00),
          (39, 4.20),
          (49, 4.00),
          (99, 3.50),
          (249, 3.00),
          (499, 2.70),
          (999, 2.50),
          (5000, 2.00),
          (float("inf"), 1.00),
      ],
      "Dos D20 (28x20 cm)": [
          (5, 13.67),
          (9, 10.00),
          (19, 9.00),
          (29, 6.90),
          (39, 6.30),
          (49, 6.00),
          (99, 5.50),
          (249, 4.60),
          (499, 4.00),
          (999, 3.50),
          (5000, 2.50),
          (float("inf"), 1.50),
      ],
      "Format P (37x27 cm)": [
          (5, 17.00),
          (9, 13.00),
          (19, 12.00),
          (29, 10.00),
          (39, 9.00),
          (49, 8.00),
          (99, 7.50),
          (249, 6.50),
          (499, 6.00),
          (999, 5.00),
          (5000, 4.00),
          (float("inf"), 2.50),
      ],
      "Manche (9x8 cm)": [
          (5, 7.20),
          (9, 5.40),
          (19, 4.32),
          (29, 3.37),
          (39, 3.00),
          (49, 2.88),
          (99, 2.40),
          (249, 2.16),
          (499, 1.92),
          (999, 1.68),
          (5000, 1.44),
          (float("inf"), 0.84),
      ],
      "+ Personnalisation Nom": [
          (5, 4.39),
          (9, 3.50),
          (19, 2.50),
          (29, 2.20),
          (39, 1.90),
          (49, 1.80),
          (99, 1.70),
          (249, 1.50),
          (499, 1.30),
          (999, 0.80),
          (5000, 0.30),
          (float("inf"), 0.20),
      ],
      "Casquettes (9*6cm)": [
          (5, 7.20),
          (9, 5.40),
          (19, 4.32),
          (29, 3.37),
          (39, 3.00),
          (49, 2.64),
          (99, 2.40),
          (249, 2.16),
          (499, 1.92),
          (999, 1.68),
          (5000, 1.20),
          (float("inf"), 1.20),
      ],
      "Bagagerie 20*15cm ou parapluie 9x8 cm ou poche pantalon 9*8cm": [
          (5, 9.54),
          (9, 7.50),
          (19, 6.13),
          (29, 5.20),
          (39, 4.59),
          (49, 3.95),
          (99, 3.59),
          (249, 3.28),
          (499, 3.03),
          (999, 2.82),
          (float("inf"), 2.69),
      ],
  }
  cle = emplacement if emplacement in grille_fin else "Cœur (13x9 cm)"
  paliers = grille_fin[cle]
  prix = paliers[-1][1]
  for limite, p in paliers:
    if qte_totale <= limite:
      prix = p
      break
  if "Épais" in str(type_textile):
    prix = round(prix * 1.10, 2)
  return prix


def obtenir_tarif_broderie_unitaire(emplacement, qte_totale):
  grille_brod = {
      "Poitrine (9x8 cm)": [
          (3, 9.21),
          (11, 8.23),
          (23, 7.91),
          (47, 7.35),
          (95, 5.3),
          (251, 5.23),
          (503, 4.51),
          (1007, 3.91),
          (1511, 3.43),
          (2015, 3.16),
          (float("inf"), 2.87),
      ],
      "Dos D10 (25x10 cm)": [
          (3, 11.35),
          (11, 10.44),
          (23, 9.99),
          (47, 9.46),
          (95, 8.86),
          (251, 7.68),
          (503, 6.45),
          (1007, 5.23),
          (1511, 4.42),
          (2015, 4.10),
          (float("inf"), 3.78),
      ],
      "Dos Large D20 (25x20 cm)": [
          (3, 14.21),
          (11, 13.61),
          (23, 13.24),
          (47, 11.85),
          (95, 11.10),
          (251, 10.01),
          (503, 8.22),
          (1007, 6.55),
          (1511, 5.54),
          (2015, 5.15),
          (float("inf"), 4.75),
      ],
      "Col / Signature (7x2 cm)": [
          (3, 6.5),
          (11, 5.63),
          (23, 5.10),
          (47, 4.75),
          (95, 4.48),
          (251, 3.95),
          (503, 3.6),
          (1007, 3.19),
          (1511, 2.85),
          (2015, 2.60),
          (float("inf"), 2.41),
      ],
      "Casquettes / Bonnets": [
          (3, 10.47),
          (11, 9.54),
          (23, 8.57),
          (47, 7.71),
          (95, 6.55),
          (251, 5.35),
          (503, 4.61),
          (1007, 4.00),
          (1511, 3.54),
          (2015, 3.27),
          (float("inf"), 3.01),
      ],
      "Manche (8x5 cm)": [
          (3, 10.47),
          (11, 9.54),
          (23, 8.57),
          (47, 7.71),
          (95, 6.55),
          (251, 5.35),
          (503, 4.61),
          (1007, 4.00),
          (1511, 3.54),
          (2015, 3.27),
          (float("inf"), 3.01),
      ],
      "Pantalon / Poche": [
          (3, 11.07),
          (11, 10.71),
          (23, 10.25),
          (47, 8.78),
          (95, 7.61),
          (251, 6.28),
          (503, 5.35),
          (1007, 4.69),
          (1511, 4.14),
          (2015, 3.88),
          (float("inf"), 3.54),
      ],
      "+ Perso. Nom (Cœur)": [
          (3, 4.39),
          (11, 4.20),
          (23, 3.95),
          (47, 3.76),
          (95, 3.67),
          (251, 3.60),
          (float("inf"), 3.40),
      ],
  }
  cle = emplacement if emplacement in grille_brod else "Poitrine (9x8 cm)"
  paliers = grille_brod[cle]
  prix = paliers[-1][1]
  for limite, p in paliers:
    if qte_totale <= limite:
      prix = p
      break
  return prix


def calculer_frais_port(montant_base, zone):
  if zone == "France Continentale":
    if montant_base < 99.99:
      return 14.95
    elif montant_base < 499.99:
      return 20.95
    elif montant_base < 999.99:
      return 24.95
    else:
      return 0.0
  elif zone == "Livraison Corse, Monaco ou Andorre":
    if montant_base < 99.99:
      return 19.95
    elif montant_base < 499.99:
      return 25.95
    elif montant_base < 999.99:
      return 29.95
    else:
      return 0.0
  else:
    if montant_base < 99.99:
      return 25.95
    elif montant_base < 499.99:
      return 39.0
    elif montant_base < 999.99:
      return 60.0
    elif montant_base < 1500.0:
      return 90.0
    else:
      return 0.0


# --- INTÉGRATION PENNYLANE (PROFORMA / DEVIS) ---
def _normaliser_nom_pennylane(texte: str) -> str:
  texte = unicodedata.normalize("NFKD", str(texte or ""))
  texte = "".join(ch for ch in texte if not unicodedata.combining(ch))
  texte = re.sub(r"[^a-zA-Z0-9]+", " ", texte.lower()).strip()
  return re.sub(r"\s+", " ", texte)


def _extraire_champ(ligne_devis, cles):
  for cle in cles:
    val = ligne_devis.get(cle)
    if val is not None and str(val).strip() and str(val).strip().lower() != "nan":
      return str(val).strip()
  return ""


def _obtenir_hubspot_token() -> str:
  return (
      st.secrets.get("HUBSPOT_TOKEN")
      or st.secrets.get("HUBSPOT_API_KEY")
      or st.secrets.get("HUBSPOT_ACCESS_TOKEN")
      or ""
  )


def _recuperer_infos_hubspot(entreprise: str, siret_ou_siren: str = "", email: str = "") -> dict:
  hs_token = _obtenir_hubspot_token()
  if not hs_token:
    return {}

  headers_hs = {
      "Authorization": f"Bearer {hs_token}",
      "Content-Type": "application/json",
  }
  props_demandees = [
      "name", "address", "city", "zip", "country",
      "siret", "siren", "numero_siret", "phone", "website", "domain",
  ]

  if siret_ou_siren:
    for prop_siret in ["siret", "siren", "numero_siret"]:
      for op in ("EQ", "CONTAINS_TOKEN"):
        try:
          resp = requests.post(
              "https://api.hubapi.com/crm/v3/objects/companies/search",
              headers=headers_hs,
              json={
                  "filterGroups": [{
                      "filters": [{
                          "propertyName": prop_siret,
                          "operator": op,
                          "value": siret_ou_siren,
                      }]
                  }],
                  "properties": props_demandees,
                  "limit": 1,
              },
              timeout=10,
          )
          if resp.status_code == 200:
            results = resp.json().get("results") or []
            if results:
              return results[0].get("properties") or {}
        except Exception:
          pass

  if entreprise:
    try:
      resp = requests.post(
          "https://api.hubapi.com/crm/v3/objects/companies/search",
          headers=headers_hs,
          json={
              "filterGroups": [{
                  "filters": [{
                      "propertyName": "name",
                      "operator": "CONTAINS_TOKEN",
                      "value": entreprise.strip(),
                  }]
              }],
              "properties": props_demandees,
              "limit": 5,
          },
          timeout=10,
      )
      if resp.status_code == 200:
        results = resp.json().get("results") or []
        cible = _normaliser_nom_pennylane(entreprise)
        for r in results:
          props = r.get("properties") or {}
          if _normaliser_nom_pennylane(props.get("name", "")) == cible:
            return props
        if results:
          return results[0].get("properties") or {}
    except Exception:
      pass

  if email and "@" in email:
    try:
      resp_c = requests.post(
          "https://api.hubapi.com/crm/v3/objects/contacts/search",
          headers=headers_hs,
          json={
              "filterGroups": [{
                  "filters": [{
                      "propertyName": "email",
                      "operator": "EQ",
                      "value": email.strip(),
                  }]
              }],
              "properties": ["email", "address", "city", "zip", "company"],
              "limit": 1,
          },
          timeout=10,
      )
      if resp_c.status_code == 200:
        contacts = resp_c.json().get("results") or []
        if contacts:
          contact_id = contacts[0].get("id")
          contact_props = contacts[0].get("properties") or {}
          resp_assoc = requests.get(
              f"https://api.hubapi.com/crm/v4/objects/contacts/{contact_id}/associations/companies",
              headers=headers_hs,
              timeout=10,
          )
          if resp_assoc.status_code == 200:
            assocs = resp_assoc.json().get("results") or []
            if assocs:
              comp_id = assocs[0].get("toObjectId")
              resp_comp = requests.get(
                  f"https://api.hubapi.com/crm/v3/objects/companies/{comp_id}",
                  headers=headers_hs,
                  params={"properties": ",".join(props_demandees)},
                  timeout=10,
              )
              if resp_comp.status_code == 200:
                return resp_comp.json().get("properties") or {}
          return contact_props
    except Exception:
      pass

  return {}


def _trouver_ou_creer_client_pennylane(headers, ligne_devis, entreprise):
  nom_cible = _normaliser_nom_pennylane(entreprise)
  siret_brut = _extraire_champ(
      ligne_devis, ["SIRET_9", "SIRET", "Siret", "siret", "SIREN", "Siren", "siren"]
  )
  siret_cible = re.sub(r"\D+", "", siret_brut)
  email_val = _extraire_champ(ligne_devis, ["Email", "email", "E-mail"])
  tel_val = _extraire_champ(ligne_devis, ["Telephone", "Téléphone", "telephone", "Phone"])

  page = 1
  while True:
    resp_cust = requests.get(
        f"{PENNYLANE_API_BASE}/customers",
        headers=headers,
        params={"limit": 100, "page": page},
        timeout=10,
    )
    if resp_cust.status_code != 200:
      return (
          None,
          f"Erreur lecture clients Pennylane ({resp_cust.status_code})"
          f" : {resp_cust.text}",
      )

    data_c = resp_cust.json()
    customers = (
        data_c.get("items")
        or data_c.get("customers")
        or data_c.get("data")
        or []
    )
    if not customers:
      break

    for c in customers:
      nom_existant = _normaliser_nom_pennylane(c.get("name", ""))
      siret_existant = re.sub(
          r"\D+",
          "",
          str(c.get("reg_no") or c.get("siret") or c.get("registration_number") or ""),
      )

      if siret_cible and siret_existant and siret_cible[:9] == siret_existant[:9]:
        return c.get("id"), None
      if nom_cible and nom_existant and nom_existant == nom_cible:
        return c.get("id"), None

    has_more = data_c.get("has_more")
    if has_more is False or len(customers) < 100:
      break
    page += 1

  if not entreprise:
    return None, "Nom d'entreprise manquant pour créer le client dans Pennylane."

  hs_props = _recuperer_infos_hubspot(entreprise, siret_cible, email_val)

  adresse_val = (
      _extraire_champ(ligne_devis, ["Adresse", "adresse", "Adresse_Facturation"])
      or str(hs_props.get("address") or "").strip()
  )
  cp_val = (
      _extraire_champ(ligne_devis, ["Code_Postal", "code_postal", "CP", "cp"])
      or str(hs_props.get("zip") or "").strip()
  )
  ville_val = (
      _extraire_champ(ligne_devis, ["Ville", "ville"])
      or str(hs_props.get("city") or "").strip()
  )
  siret_hs = re.sub(
      r"\D+",
      "",
      str(hs_props.get("siret") or hs_props.get("numero_siret") or ""),
  )
  siret_14 = siret_hs if len(siret_hs) == 14 else (siret_cible if len(siret_cible) == 14 else "")

  tel_brut = tel_val or str(hs_props.get("phone") or "").strip()
  tel_final = ""
  if tel_brut:
    digits_tel = re.sub(r"\D+", "", tel_brut)
    if digits_tel:
      tel_final = f"+{digits_tel}" if tel_brut.strip().startswith("+") or len(digits_tel) >= 10 else digits_tel

  adresse_propre = adresse_val or "Adresse à compléter"
  if cp_val and ville_val:
    suffixe = f", {cp_val} {ville_val}"
    if adresse_propre.endswith(suffixe):
      adresse_propre = adresse_propre[: -len(suffixe)].strip()

  siren_9 = (siret_14 or siret_cible)[:9] if (siret_14 or siret_cible) else ""

  payload_company = {
      "name": entreprise.strip(),
      "customer_type": "company",
      "billing_address": {
          "address": adresse_propre,
          "postal_code": cp_val or "00000",
          "city": ville_val or "À compléter",
          "country_alpha2": "FR",
      },
  }
  if len(siren_9) == 9:
    payload_company["reg_no"] = siren_9
  if email_val:
    payload_company["emails"] = [email_val]
  if tel_final:
    payload_company["phone"] = tel_final

  resp_create_c = requests.post(
      f"{PENNYLANE_API_BASE}/customers",
      headers=headers,
      json=payload_company,
      timeout=10,
  )
  if resp_create_c.status_code in [200, 201]:
    c_data = resp_create_c.json()
    c_obj = c_data.get("customer") or c_data.get("data") or c_data
    return c_obj.get("id"), None

  return (
      None,
      f"Impossible de créer le client '{entreprise}' dans Pennylane"
      f" ({resp_create_c.status_code}) : {resp_create_c.text}",
  )


def _construire_lignes_proforma_exactes(ligne_devis, num_devis, total_ht):
  lignes_payload = []
  lignes_json = ligne_devis.get("Lignes_Articles", "")
  items = []
  if pd.notna(lignes_json) and str(lignes_json).strip():
    try:
      parsed = json.loads(lignes_json)
      if isinstance(parsed, list):
        items = [x for x in parsed if isinstance(x, dict)]
    except Exception:
      items = []

  if not items:
    return [{
        "label": f"PROFORMA — Devis {num_devis}",
        "quantity": 1,
        "unit": "piece",
        "raw_currency_unit_price": f"{float(total_ht or 0):.2f}",
        "vat_rate": "FR_200",
    }]

  cumul_marquages = {}
  for item in items:
    if item.get("type_univers", "textile") == "textile" and not item.get("sans_marquage", False):
      q_item = int(item.get("quantite", 0) or 0)
      for m in (item.get("marquages") or []):
        if isinstance(m, dict):
          cle = (str(m.get("technique") or "").strip(), str(m.get("emplacement") or "").strip())
          cumul_marquages[cle] = cumul_marquages.get(cle, 0) + q_item

  total_lignes_ht = 0.0
  frais_prog_broderie_item = 0.0

  for item in items:
    q = int(item.get("quantite", 0) or 0)
    if q <= 0:
      continue

    nom_art = str(item.get("nom_article", "Article")).strip() or "Article"
    univers = item.get("type_univers", "textile")
    sans_marq = bool(item.get("sans_marquage", False))
    taux_remise = float(item.get("remise_fidelite", 0.0) or 0.0) / 100.0

    if "prix_original" in item and item.get("prix_original") is not None:
      px_support = float(item.get("prix_vet_unit", 0.0) or 0.0)
    else:
      px_support = round(float(item.get("prix_vet_unit", 0.0) or 0.0) * (1.0 - taux_remise), 4)

    lignes_payload.append({
        "label": nom_art,
        "quantity": q,
        "unit": "piece",
        "raw_currency_unit_price": f"{px_support:.2f}",
        "vat_rate": "FR_200",
    })
    total_lignes_ht += q * px_support

    if univers == "textile" and not sans_marq:
      marqs_calcules = item.get("marquages_calcules")
      if isinstance(marqs_calcules, list) and marqs_calcules:
        for mc in marqs_calcules:
          if not isinstance(mc, dict):
            continue
          lib_m = str(mc.get("nom") or "Marquage / Broderie").strip()
          tarif_m = float(mc.get("tarif", 0.0) or 0.0)
          lignes_payload.append({
              "label": f"{lib_m} — {nom_art}",
              "quantity": q,
              "unit": "piece",
              "raw_currency_unit_price": f"{tarif_m:.2f}",
              "vat_rate": "FR_200",
          })
          total_lignes_ht += q * tarif_m
      else:
        for m in (item.get("marquages") or []):
          if not isinstance(m, dict):
            continue
          tech = str(m.get("technique") or "").strip()
          empl = str(m.get("emplacement") or "").strip()
          cle = (tech, empl)
          qte_ref = cumul_marquages.get(cle, q)
          if "broderie" in tech.lower():
            tarif_brut = obtenir_tarif_broderie_unitaire(empl, qte_ref)
          else:
            tarif_brut = obtenir_tarif_dtf_unitaire(tech, empl, qte_ref)
          tarif_m = round(float(tarif_brut) * (1.0 - taux_remise), 2)
          lib_m = " - ".join([p for p in [tech, empl] if p]) or "Marquage / Broderie"
          lignes_payload.append({
              "label": f"{lib_m} — {nom_art}",
              "quantity": q,
              "unit": "piece",
              "raw_currency_unit_price": f"{tarif_m:.2f}",
              "vat_rate": "FR_200",
          })
          total_lignes_ht += q * tarif_m

    if item.get("option_ensachage", False):
      px_ens = float(item.get("coût_ensachage_unit", 0.0) or 0.0)
      if px_ens > 0:
        lignes_payload.append({
            "label": f"{item.get('type_sachet') or 'Ensachage individuel'} — {nom_art}",
            "quantity": q,
            "unit": "piece",
            "raw_currency_unit_price": f"{px_ens:.2f}",
            "vat_rate": "FR_200",
        })
        total_lignes_ht += q * px_ens

    if item.get("option_assurance", False):
      px_ass = float(item.get("coût_assurance_unit", 0.0) or 0.0)
      if px_ass > 0:
        lignes_payload.append({
            "label": f"Assurance MHC (Garantie textile) — {nom_art}",
            "quantity": q,
            "unit": "piece",
            "raw_currency_unit_price": f"{px_ass:.2f}",
            "vat_rate": "FR_200",
        })
        total_lignes_ht += q * px_ass

    if item.get("option_stockage", False):
      px_stock = float(item.get("coût_stockage_unit", 0.0) or 0.0)
      if px_stock > 0:
        lignes_payload.append({
            "label": f"Mise en stockage + picking — {nom_art}",
            "quantity": q,
            "unit": "piece",
            "raw_currency_unit_price": f"{px_stock:.2f}",
            "vat_rate": "FR_200",
        })
        total_lignes_ht += q * px_stock

    if float(item.get("frais_prog_broderie", 0.0) or 0.0) > 0:
      frais_prog_broderie_item = max(
          frais_prog_broderie_item, float(item.get("frais_prog_broderie", 0.0))
      )

  cible_ht = round(float(total_ht or 0.0), 2)
  if frais_prog_broderie_item > 0 and round(total_lignes_ht + frais_prog_broderie_item, 2) <= cible_ht + 0.05:
    lignes_payload.append({
        "label": "Frais de technique & programme Broderie",
        "quantity": 1,
        "unit": "piece",
        "raw_currency_unit_price": f"{frais_prog_broderie_item:.2f}",
        "vat_rate": "FR_200",
    })

  return lignes_payload


def envoyer_proforma_pennylane(ligne_devis, echeancier_note=""):
  api_key = st.secrets.get("PENNYLANE_API_KEY", "")
  num_devis = str(ligne_devis.get("Numero_Devis", "")).strip()
  entreprise = str(
      ligne_devis.get("Entreprise", "") or ligne_devis.get("Client", "Client")
  ).strip()
  total_ht = float(ligne_devis.get("Total_HT", 0) or 0)
  reglement = str(
      ligne_devis.get("Mode_Reglement", "Virement bancaire 30 jours")
  ).strip()

  if not api_key:
    return (
        False,
        "Clé `PENNYLANE_API_KEY` absente dans `st.secrets`.",
    )

  headers = {
      "Authorization": f"Bearer {api_key}",
      "Content-Type": "application/json",
  }

  try:
    customer_id, err_client = _trouver_ou_creer_client_pennylane(
        headers, ligne_devis, entreprise
    )
  except Exception as exc:
    return False, f"Erreur technique lors de la gestion client Pennylane : {exc}"

  if err_client or not customer_id:
    return (
        False,
        err_client
        or f"Aucun `customer_id` trouvé ou créé pour le devis {num_devis}"
        f" (client lu : '{entreprise}').",
    )

  lignes_payload = _construire_lignes_proforma_exactes(
      ligne_devis, num_devis, total_ht
  )

  note_reglement = (echeancier_note or reglement or "").strip()
  today_str = datetime.now().strftime("%Y-%m-%d")
  objet_proforma = f"PROFORMA — Devis {num_devis}" if num_devis else "PROFORMA"
  pied_page = f"Conditions / Échéancier : {note_reglement}" if note_reglement else ""

  payload = {
      "date": today_str,
      "deadline": today_str,
      "pdf_invoice_subject": objet_proforma,
      "invoice_lines": lignes_payload,
      "customer_id": customer_id,
  }
  if pied_page:
    payload["pdf_invoice_free_text"] = pied_page

  try:
    resp = requests.post(
        f"{PENNYLANE_API_BASE}/quotes",
        headers=headers,
        json=payload,
        timeout=10,
    )
    if resp.status_code in [200, 201]:
      data_resp = resp.json()
      quote_obj = data_resp.get("quote") or data_resp.get("data") or data_resp
      quote_id = quote_obj.get("id") or "créé"
      return (
          True,
          f"Proforma créé dans Pennylane (Réf. {quote_id}) pour le devis"
          f" {num_devis}.",
      )
    return (
        False,
        f"Erreur API Pennylane ({resp.status_code}) : {resp.text}",
    )
  except Exception as exc:
    return False, f"Erreur technique lors de l'appel Pennylane : {exc}"


# --- MOTEUR DE LECTURE EXCEL INTELLIGENT ---
@st.cache_data(show_spinner=False)
def _charger_catalogue_print_cache(mtime: float):
  try:
    df_all = pd.read_excel(CATALOGUE_FILE, sheet_name=0, header=0)
    for col in [0, 1, 2]:
      if col < df_all.shape[1]:
        df_all.iloc[:, col] = (
            df_all.iloc[:, col].astype(str).str.replace("\n", " ").str.strip()
        )
    return df_all
  except Exception as e:
    st.error(f"Erreur lors de la lecture du catalogue Excel : {e}")
    return None


def charger_catalogue_print():
  if not os.path.exists(CATALOGUE_FILE):
    return None
  try:
    mtime = os.path.getmtime(CATALOGUE_FILE)
  except Exception:
    mtime = 0.0
  return _charger_catalogue_print_cache(mtime)


def parse_fourchette_quantite(texte_entete):
  texte = str(texte_entete).strip()
  if "à" in texte:
    parts = texte.split("à")
    try:
      return float(parts[0].strip()), float(parts[1].strip())
    except Exception:
      return None, None
  elif "et plus" in texte:
    num_str = texte.replace("et plus", "").strip()
    try:
      return float(num_str), float("inf")
    except Exception:
      return None, None
  else:
    try:
      val = float(texte)
      return val, val
    except Exception:
      return None, None


def obtenir_prix_catalogue_exact_robuste(
    cat_choisie, sub_choisie, ref_choisie, qte
):
  df_all = charger_catalogue_print()
  if df_all is None:
    return 0.15

  col_ranges = {}
  for c in range(3, df_all.shape[1]):
    r_min, r_max = parse_fourchette_quantite(df_all.columns[c])
    if r_min is not None:
      col_ranges[c] = (r_min, r_max)

  best_row = -1
  for r in range(len(df_all)):
    c_val = str(df_all.iloc[r, 0]).strip()
    s_val = str(df_all.iloc[r, 1]).strip()
    r_val = str(df_all.iloc[r, 2]).strip()

    if (
        c_val.lower() == str(cat_choisie).lower().strip()
        and s_val.lower() == str(sub_choisie).lower().strip()
        and r_val.lower() == str(ref_choisie).lower().strip()
    ):
      best_row = r
      break

  if best_row == -1:
    for r in range(len(df_all)):
      if (
          str(cat_choisie).lower().strip()
          in str(df_all.iloc[r, 0]).lower().strip()
      ):
        best_row = r
        break

  if best_row == -1 or not col_ranges:
    return 0.15

  premier_col_valide = None
  palier_min_qte = 0
  prix_palier_min = 0.15

  cols_tries = sorted(col_ranges.keys(), key=lambda x: col_ranges[x][0])

  for c in cols_tries:
    val = df_all.iloc[best_row, c]
    if pd.notna(val) and float(val) > 0:
      premier_col_valide = c
      palier_min_qte, _ = col_ranges[c]
      prix_palier_min = float(val)
      break

  if premier_col_valide is None:
    return 0.15

  if qte < palier_min_qte and qte > 0:
    prix_ajuste = (palier_min_qte * prix_palier_min) / qte
    return round(prix_ajuste, 4)

  target_col = None
  for c, (r_min, r_max) in col_ranges.items():
    if r_min <= qte <= r_max:
      target_col = c
      break

  if target_col is None and cols_tries:
    max_col = cols_tries[-1]
    if qte >= col_ranges[max_col][0]:
      target_col = max_col

  if target_col is None:
    return round(prix_palier_min, 4)

  try:
    val_prix = df_all.iloc[best_row, target_col]
    if pd.notna(val_prix) and float(val_prix) > 0:
      return round(float(val_prix), 4)
    else:
      return round(prix_palier_min, 4)
  except Exception:
    return round(prix_palier_min, 4)


# --- SYNCHRONISATION HUBSPOT & RECHERCHE PAR SIRET ---
def _enrichir_contact_hubspot(entreprise, headers, props):
  company_id = entreprise.get("id")
  contact_id = None
  contacts_associes = (
      entreprise.get("associations", {}).get("contacts", {}).get("results", [])
  )
  if contacts_associes:
    contact_id = contacts_associes[0].get("id")

  if not contact_id and company_id:
    assoc_url = f"https://api.hubapi.com/crm/v4/objects/companies/{company_id}/associations/contacts"
    try:
      resp_assoc = requests.get(assoc_url, headers=headers, timeout=5)
      if resp_assoc.status_code == 200:
        assoc_results = resp_assoc.json().get("results", [])
        if assoc_results:
          contact_id = assoc_results[0].get("toObjectId")
    except Exception:
      pass

  if contact_id:
    contact_url = (
        f"https://api.hubapi.com/crm/v3/objects/contacts/{contact_id}"
        "?properties=firstname,lastname,email,phone"
    )
    try:
      resp_contact = requests.get(contact_url, headers=headers, timeout=5)
      if resp_contact.status_code == 200:
        c_props = resp_contact.json().get("properties", {})
        prenom = c_props.get("firstname", "")
        nom = c_props.get("lastname", "")
        props["contact_nom"] = f"{prenom} {nom}".strip()
        props["contact_email"] = c_props.get("email", "")
        props["contact_phone"] = c_props.get("phone", "")
    except Exception:
      pass

  return props


def _repli_crm_gsheets_par_siren(siren_9):
  df_crm = charger_crm_gsheets()
  if df_crm.empty:
    return {}

  col_siret = next(
      (c for c in ["SIRET_9", "SIRET", "SIREN"] if c in df_crm.columns),
      None,
  )
  if not col_siret:
    return {}

  masque = (
      df_crm[col_siret]
      .astype(str)
      .str.replace(r"\D+", "", regex=True)
      .str.startswith(siren_9)
  )
  matches = df_crm[masque]
  if matches.empty:
    return {}

  ligne = matches.iloc[-1]
  return {
      "name": str(ligne.get("Entreprise") or ligne.get("Client") or "").strip(),
      "contact_nom": str(ligne.get("Client") or "").strip(),
      "contact_email": str(ligne.get("Email") or "").strip(),
      "contact_phone": str(ligne.get("Telephone") or "").strip(),
  }


def chercher_entreprise_hubspot_par_siret(siret):
  siret_nettoye = "".join(filter(str.isdigit, str(siret)))
  if not siret_nettoye:
    return None

  hubspot_token = _obtenir_hubspot_token()
  if not hubspot_token:
    st.error("❌ Token HubSpot manquant dans st.secrets.")
    return None

  headers = {
      "Authorization": f"Bearer {hubspot_token}",
      "Content-Type": "application/json",
  }
  url = "https://api.hubapi.com/crm/v3/objects/companies/search"
  props_demandees = [
      "name",
      "address",
      "city",
      "zip",
      "phone",
      "siret",
      "siren",
      "numero_siret",
  ]

  candidats = []
  if len(siret_nettoye) == 14:
    candidats.append(("siret", "EQ", siret_nettoye))
  if len(siret_nettoye) >= 9:
    siren_9 = siret_nettoye[:9]
    for prop in ("siren", "siret", "numero_siret"):
      candidats.append((prop, "EQ", siren_9))
    for prop in ("siret", "siren", "numero_siret"):
      candidats.append((prop, "CONTAINS_TOKEN", siren_9))
  else:
    siren_9 = siret_nettoye

  entreprise = None
  for prop, op, val in candidats:
    payload = {
        "filterGroups": [{
            "filters": [{"propertyName": prop, "operator": op, "value": val}]
        }],
        "properties": props_demandees,
        "associations": ["contacts"],
        "limit": 1,
    }
    try:
      response = requests.post(url, headers=headers, json=payload, timeout=5)
      if response.status_code == 200:
        results = response.json().get("results", [])
        if results:
          entreprise = results[0]
          break
      else:
        st.error(
            f"❌ Erreur recherche HubSpot ({response.status_code}) : {response.text}"
        )
        return None
    except Exception as e:
      st.error(f"❌ Exception technique : {e}")
      return None

  if entreprise:
    props = dict(entreprise.get("properties", {}))
    return _enrichir_contact_hubspot(entreprise, headers, props)

  # Repli via CRM_Apex (SIRET_9 -> Entreprise / Email -> HubSpot)
  infos_crm = _repli_crm_gsheets_par_siren(siren_9)
  entreprise_crm = infos_crm.get("name", "")
  email_crm = infos_crm.get("contact_email", "")

  if entreprise_crm:
    try:
      resp_name = requests.post(
          url,
          headers=headers,
          json={
              "filterGroups": [{
                  "filters": [{
                      "propertyName": "name",
                      "operator": "CONTAINS_TOKEN",
                      "value": entreprise_crm,
                  }]
              }],
              "properties": props_demandees,
              "associations": ["contacts"],
              "limit": 5,
          },
          timeout=5,
      )
      if resp_name.status_code == 200:
        results = resp_name.json().get("results", [])
        cible = _normaliser_nom_pennylane(entreprise_crm)
        choisie = next(
            (
                r
                for r in results
                if _normaliser_nom_pennylane(
                    (r.get("properties") or {}).get("name", "")
                )
                == cible
            ),
            results[0] if results else None,
        )
        if choisie:
          props = dict(choisie.get("properties") or {})
          props = _enrichir_contact_hubspot(choisie, headers, props)
          props.setdefault("contact_nom", infos_crm.get("contact_nom", ""))
          props.setdefault("contact_email", email_crm)
          props.setdefault("contact_phone", infos_crm.get("contact_phone", ""))
          props["_source_repli"] = "CRM_Apex -> HubSpot (nom)"
          return props
    except Exception:
      pass

  if email_crm and "@" in email_crm:
    try:
      resp_c = requests.post(
          "https://api.hubapi.com/crm/v3/objects/contacts/search",
          headers=headers,
          json={
              "filterGroups": [{
                  "filters": [{
                      "propertyName": "email",
                      "operator": "EQ",
                      "value": email_crm,
                  }]
              }],
              "properties": ["firstname", "lastname", "email", "phone", "company"],
              "limit": 1,
          },
          timeout=5,
      )
      if resp_c.status_code == 200:
        contacts = resp_c.json().get("results", [])
        if contacts:
          c_props = contacts[0].get("properties") or {}
          props = {
              "name": entreprise_crm or c_props.get("company", ""),
              "contact_nom": (
                  f"{c_props.get('firstname', '')} {c_props.get('lastname', '')}".strip()
                  or infos_crm.get("contact_nom", "")
              ),
              "contact_email": c_props.get("email") or email_crm,
              "contact_phone": c_props.get("phone") or infos_crm.get("contact_phone", ""),
              "_source_repli": "CRM_Apex -> HubSpot (contact)",
          }
          return props
    except Exception:
      pass

  if entreprise_crm or email_crm:
    infos_crm["_source_repli"] = "CRM_Apex"
    return infos_crm

  return None


def _rechercher_deal_hubspot(headers, dealname):
  if not dealname:
    return None
  search_url = "https://api.hubapi.com/crm/v3/objects/deals/search"
  payload = {
      "filterGroups": [{
          "filters": [{
              "propertyName": "dealname",
              "operator": "EQ",
              "value": dealname,
          }]
      }],
      "properties": ["dealname", "amount", "dealstage"],
      "limit": 1,
  }
  try:
    resp = requests.post(search_url, headers=headers, json=payload, timeout=5)
    if resp.status_code == 200:
      results = resp.json().get("results", [])
      if results:
        return results[0].get("id")
  except Exception:
    pass
  return None


def synchroniser_avec_hubspot(client_data):
  hubspot_token = _obtenir_hubspot_token()
  if not hubspot_token:
    return None

  headers = {
      "Authorization": f"Bearer {hubspot_token}",
      "Content-Type": "application/json",
  }

  siret_brut = str(client_data.get("SIRET_9", "") or "")
  siret_9 = "".join(filter(str.isdigit, siret_brut))[:9]
  entreprise_nom = str(client_data.get("Entreprise", "") or "").strip()
  nom_client = str(client_data.get("Client", "") or "").strip()
  email = str(client_data.get("Email", "") or "").strip()
  telephone = str(client_data.get("Telephone", "") or "").strip()
  commercial = str(client_data.get("Commercial", "") or "").strip()
  num_devis = str(client_data.get("Numero_Devis", "") or "").strip()
  montant_ht = str(client_data.get("Total_HT", 0))

  company_id = None
  search_url = "https://api.hubapi.com/crm/v3/objects/companies/search"

  # 1. Recherche par SIRET / SIREN (exact puis token)
  if siret_9:
    for prop in ("siret", "siren", "numero_siret"):
      for op in ("EQ", "CONTAINS_TOKEN"):
        search_payload = {
            "filterGroups": [{
                "filters": [{
                    "propertyName": prop,
                    "operator": op,
                    "value": siret_9,
                }]
            }],
            "properties": ["name", "siret"],
            "limit": 5,
        }
        try:
          response = requests.post(
              search_url, headers=headers, json=search_payload, timeout=5
          )
          if response.status_code == 200:
            results = response.json().get("results", [])
            if results:
              company_id = results[0]["id"]
              break
        except Exception as e:
          st.warning(f"Recherche entreprise {prop} ({op}) : {e}")
      if company_id:
        break

  # 2. Fallback par nom normalisé (anti-doublon si SIRET absent ou différent)
  if not company_id and entreprise_nom:
    cible_norm = _normaliser_nom_pennylane(entreprise_nom)
    search_payload = {
        "filterGroups": [{
            "filters": [{
                "propertyName": "name",
                "operator": "CONTAINS_TOKEN",
                "value": entreprise_nom,
            }]
        }],
        "properties": ["name", "siret"],
        "limit": 10,
    }
    try:
      response = requests.post(
          search_url, headers=headers, json=search_payload, timeout=5
      )
      if response.status_code == 200:
        for r in response.json().get("results", []):
          nom_hs = _normaliser_nom_pennylane(
              (r.get("properties") or {}).get("name", "")
          )
          if nom_hs == cible_norm:
            company_id = r["id"]
            break
    except Exception as e:
      st.warning(f"Recherche entreprise nom : {e}")

  # 3. Création uniquement si introuvable
  if not company_id and entreprise_nom:
    create_company_url = "https://api.hubapi.com/crm/v3/objects/companies"
    company_payload = {
        "properties": {
            "name": entreprise_nom,
            **({"siret": siret_9} if siret_9 else {}),
            "description": f"Propriétaire / Commercial : {commercial}",
        }
    }
    try:
      resp_comp = requests.post(
          create_company_url,
          headers=headers,
          json=company_payload,
          timeout=5,
      )
      if resp_comp.status_code in [200, 201]:
        company_id = resp_comp.json().get("id")
      else:
        st.error(
            f"Erreur création entreprise HubSpot ({resp_comp.status_code}) :"
            f" {resp_comp.text}"
        )
    except Exception as e:
      st.error(f"Erreur exception création entreprise : {e}")

  contact_id = None
  if email:
    contact_search_url = "https://api.hubapi.com/crm/v3/objects/contacts/search"
    contact_search_payload = {
        "filterGroups": [{
            "filters": [{
                "propertyName": "email",
                "operator": "EQ",
                "value": email,
            }]
        }]
    }
    try:
      resp_c_search = requests.post(
          contact_search_url,
          headers=headers,
          json=contact_search_payload,
          timeout=5,
      )
      if resp_c_search.status_code == 200:
        c_results = resp_c_search.json().get("results", [])
        if c_results:
          contact_id = c_results[0]["id"]
    except Exception as e:
      st.error(f"Erreur recherche contact : {e}")

  parts_nom = nom_client.split(" ", 1)
  prenom = parts_nom[0]
  nom_famille = parts_nom[1] if len(parts_nom) > 1 else ""

  if not contact_id:
    create_contact_url = "https://api.hubapi.com/crm/v3/objects/contacts"
    contact_payload = {
        "properties": {
            "firstname": prenom,
            "lastname": nom_famille,
            "email": email,
            "phone": telephone,
        }
    }
    try:
      resp_contact = requests.post(
          create_contact_url, headers=headers, json=contact_payload, timeout=5
      )
      if resp_contact.status_code in [200, 201]:
        contact_id = resp_contact.json().get("id")
      else:
        st.error(
            f"Erreur création contact HubSpot ({resp_contact.status_code}) :"
            f" {resp_contact.text}"
        )
    except Exception as e:
      st.error(f"Erreur exception création contact : {e}")

  if contact_id and company_id:
    assoc_url = f"https://api.hubapi.com/crm/v3/objects/contacts/{contact_id}/associations/companies/{company_id}/contact_to_company"
    try:
      requests.put(assoc_url, headers=headers, timeout=5)
    except Exception as e:
      st.error(f"Erreur association contact/entreprise : {e}")

  deal_id = str(client_data.get("Deal_ID", "") or "").strip() or None
  dealname = f"Devis {num_devis} - {entreprise_nom or nom_client}".strip()

  if not deal_id and num_devis:
    deal_id = _rechercher_deal_hubspot(headers, dealname)

  if deal_id:
    # Mise à jour du deal existant sans créer de doublon
    deal_patch_url = f"https://api.hubapi.com/crm/v3/objects/deals/{deal_id}"
    try:
      requests.patch(
          deal_patch_url,
          headers=headers,
          json={"properties": {"dealname": dealname, "amount": montant_ht}},
          timeout=5,
      )
      if company_id:
        assoc_deal_url = f"https://api.hubapi.com/crm/v3/objects/deals/{deal_id}/associations/companies/{company_id}/deal_to_company"
        requests.put(assoc_deal_url, headers=headers, timeout=5)
    except Exception as e:
      st.error(f"Erreur mise à jour deal existant : {e}")
    return deal_id

  if company_id:
    deal_url = "https://api.hubapi.com/crm/v3/objects/deals"
    deal_payload = {
        "properties": {
            "dealname": dealname,
            "amount": montant_ht,
            "dealstage": "appointmentscheduled",
            "pipeline": "default",
        }
    }
    try:
      resp_deal = requests.post(
          deal_url, headers=headers, json=deal_payload, timeout=5
      )
      if resp_deal.status_code in [200, 201]:
        deal_id = resp_deal.json().get("id")
        assoc_deal_url = f"https://api.hubapi.com/crm/v3/objects/deals/{deal_id}/associations/companies/{company_id}/deal_to_company"
        requests.put(assoc_deal_url, headers=headers, timeout=5)
      else:
        st.error(
            f"Erreur création transaction (Deal) HubSpot ({resp_deal.status_code})"
            f" : {resp_deal.text}"
        )
    except Exception as e:
      st.error(f"Erreur exception création deal : {e}")

  return deal_id


def mettre_a_jour_statut_deal_hubspot(deal_id, statut_str):
  if not deal_id or pd.isna(deal_id) or str(deal_id).strip() == "":
    return
  hubspot_token = _obtenir_hubspot_token()
  if not hubspot_token:
    return

  mapping_stages = {
      "En cours": "appointmentscheduled",
      "Envoyé": "qualifiedtobuy",
      "Accepté (Gagné)": "closedwon",
      "Refusé (Perdu)": "closedlost",
  }
  stage_hs = mapping_stages.get(statut_str, "appointmentscheduled")

  url = f"https://api.hubapi.com/crm/v3/objects/deals/{deal_id}"
  headers = {
      "Authorization": f"Bearer {hubspot_token}",
      "Content-Type": "application/json",
  }
  payload = {"properties": {"dealstage": stage_hs}}
  try:
    response = requests.patch(url, headers=headers, json=payload, timeout=5)
    if response.status_code != 200:
      st.error(
          f"Erreur mise à jour statut Deal HubSpot ({response.status_code}) :"
          f" {response.text}"
      )
  except Exception as e:
    st.error(f"Erreur exception mise à jour statut Deal : {e}")


# Initialisation propre des valeurs par défaut dans le session_state
for k, default_val in [
    ("client_entreprise_val", ""),
    ("client_contact_val", ""),
    ("client_adresse_val", ""),
    ("client_tel_val", ""),
    ("client_nom_val", "Client Exemple"),
    ("client_email_val", "client@exemple.com"),
]:
  if k not in st.session_state:
    st.session_state[k] = default_val

for champ in [
    "client_entreprise_val",
    "client_contact_val",
    "client_adresse_val",
    "client_tel_val",
    "client_nom_val",
    "client_email_val",
]:
  pending_key = f"pending_{champ}"
  if pending_key in st.session_state:
    st.session_state[champ] = st.session_state.pop(pending_key)

if "pending_articles_dupliques" in st.session_state:
  items_a_charger = st.session_state.pop("pending_articles_dupliques")
  for idx_art in range(10):
    if idx_art < len(items_a_charger):
      art = items_a_charger[idx_art]
      univers = art.get("type_univers", "textile")
      qte_val = int(art.get("quantite", 0))
      px_val = float(art.get("prix_original", art.get("prix_vet_unit", 0.0)))
      rem_val = float(art.get("remise_fidelite", 0.0))
      nom_val = str(art.get("nom_article", f"Article {idx_art + 1}"))

      if univers == "print":
        st.session_state[f"metier_{idx_art}"] = (
            "📄 Print, Papeterie & Signalétique (Catalogue APEX)"
        )
        st.session_state[f"cat_print_{idx_art}"] = (
            "➕ Autre / Produit hors catalogue (Saisie libre)"
        )
        st.session_state[f"ref_libre_{idx_art}"] = nom_val
        st.session_state[f"qte_print_{idx_art}"] = qte_val
        st.session_state[f"px_libre_{idx_art}"] = px_val
        st.session_state[f"rem_print_{idx_art}"] = rem_val
      else:
        st.session_state[f"metier_{idx_art}"] = (
            "👕 Textile & Marquage (DTF / Broderie)"
        )
        sans_m = bool(art.get("sans_marquage", False))
        marqs = art.get("marquages", [])
        st.session_state[f"sans_marq_{idx_art}"] = sans_m
        st.session_state[f"nom_textile_{idx_art}"] = nom_val
        st.session_state[f"qte_textile_{idx_art}"] = qte_val
        st.session_state[f"px_textile_{idx_art}"] = px_val
        st.session_state[f"rem_{idx_art}"] = rem_val

        if not sans_m and marqs:
          nb_m = max(1, min(4, len(marqs)))
          st.session_state[f"nb_m_textile_{idx_art}"] = nb_m
          for m_idx in range(nb_m):
            m_info = marqs[m_idx]
            if "technique" in m_info:
              st.session_state[f"t_marq_{idx_art}_{m_idx}"] = m_info[
                  "technique"
              ]
            if "emplacement" in m_info:
              st.session_state[f"emp_{idx_art}_{m_idx}"] = m_info[
                  "emplacement"
              ]

        ens_opt = bool(art.get("option_ensachage", False))
        st.session_state[f"ens_{idx_art}"] = ens_opt
        if ens_opt and art.get("type_sachet"):
          st.session_state[f"tsach_{idx_art}"] = art.get("type_sachet")
        st.session_state[f"ass_{idx_art}"] = bool(
            art.get("option_assurance", False)
        )
        st.session_state[f"stock_{idx_art}"] = bool(
            art.get("option_stockage", False)
        )
    else:
      st.session_state[f"metier_{idx_art}"] = (
          "👕 Textile & Marquage (DTF / Broderie)"
      )
      st.session_state[f"qte_textile_{idx_art}"] = 0
      st.session_state[f"qte_print_{idx_art}"] = 0
      st.session_state[f"rem_{idx_art}"] = 0.0
      st.session_state[f"ens_{idx_art}"] = False
      st.session_state[f"ass_{idx_art}"] = False
      st.session_state[f"stock_{idx_art}"] = False

st.sidebar.title("📋 Infos Client & Expédition")

client_siret = st.sidebar.text_input("SIRET", "")

if st.sidebar.button("🔍 Rechercher le client via le SIRET"):
  if client_siret:
    infos_hs = chercher_entreprise_hubspot_par_siret(client_siret)
    if infos_hs:
      source_repli = infos_hs.get("_source_repli")
      if source_repli:
        st.sidebar.success(f"✅ Infos trouvées via repli ({source_repli}) !")
      else:
        st.sidebar.success("✅ Entreprise et contact trouvés !")
      st.session_state["client_entreprise_val"] = infos_hs.get("name", "")

      adresse_ligne = infos_hs.get("address", "")
      ville = infos_hs.get("city", "")
      cp = infos_hs.get("zip", "")
      adresse_composee = f"{adresse_ligne}\n{cp} {ville}".strip()
      if adresse_composee:
        st.session_state["client_adresse_val"] = adresse_composee

      tel_final = infos_hs.get("contact_phone") or infos_hs.get("phone", "")
      if tel_final:
        st.session_state["client_tel_val"] = tel_final

      if infos_hs.get("contact_nom"):
        st.session_state["client_nom_val"] = infos_hs.get("contact_nom")
      if infos_hs.get("contact_email"):
        st.session_state["client_email_val"] = infos_hs.get("contact_email")

      st.rerun()
    else:
      st.sidebar.warning(
          "⚠️ Aucun client trouvé dans HubSpot ni dans le CRM avec ce SIRET."
      )

client_nom = st.sidebar.text_input("Nom du Client", key="client_nom_val")
client_entreprise = st.sidebar.text_input(
    "Société / Entreprise", key="client_entreprise_val"
)
client_contact = st.sidebar.text_input("Nom de contact", key="client_contact_val")
client_adresse = st.sidebar.text_area(
    "Adresse complète", key="client_adresse_val"
)
client_email = st.sidebar.text_input("Email", key="client_email_val")
client_contact_tel = st.sidebar.text_input("Téléphone", key="client_tel_val")

logo_file = st.sidebar.file_uploader(
    "Logo entreprise (PNG/JPG)", type=["png", "jpg", "jpeg"]
)
st.sidebar.markdown("---")
zone_livraison = st.sidebar.selectbox(
    "Zone de Livraison",
    [
        "France Continentale",
        "Livraison Corse, Monaco ou Andorre",
        "Espace UE",
    ],
)
offrir_port = st.sidebar.checkbox("🎁 Offrir les frais de port", value=False)
conseiller_nom = st.sidebar.selectbox(
    "Commercial / Conseiller (HubSpot Owner)",
    ["Brice Geny", "Brice Bugna", "Jonathan Marchandot"],
)
mode_reglement = st.sidebar.selectbox(
    "Mode de Règlement",
    [
        "Virement bancaire 30 jours",
        "Comptant à la commande",
        "50% à la commande, 50% à la livraison",
        "100% à la livraison",
        "___ mensualités de ___",
    ],
)

# --- INTERFACE PRINCIPALE ---
noms_onglets = [f"Article {i+1}" for i in range(10)] + [
    "📊 Général & Devis",
    "📈 Suivi CRM",
]
onglets = st.tabs(noms_onglets)

articles_saisis = []
total_textile_brut = 0.0
df_catalogue = charger_catalogue_print()

if df_catalogue is None:
  st.warning(
      "⚠️ Le fichier catalogue (`catalogue_print.xlsx`) est introuvable dans le"
      " dossier."
  )

for i in range(10):
  with onglets[i]:
    st.subheader(f"Configuration de l'Article {i+1}")

    metier_type = st.radio(
        f"Univers / Métier pour l'Article {i+1}",
        [
            "👕 Textile & Marquage (DTF / Broderie)",
            "📄 Print, Papeterie & Signalétique (Catalogue APEX)",
        ],
        key=f"metier_{i}",
    )
    st.markdown("---")

    if "Textile" in metier_type:
      sans_marquage = st.checkbox(
          f"Vêtement sans marquage (fourniture seule) {i+1}",
          value=False,
          key=f"sans_marq_{i}",
      )
      col1, col2 = st.columns(2)
      with col1:
        nom_article = st.text_input(
            f"Référence / Nom du vêtement {i+1}",
            value="T-Shirt 100% coton bio" if i == 0 else f"Vêtement {i+1}",
            key=f"nom_textile_{i}",
        )
        qte = st.number_input(
            f"Quantité (pcs) {i+1}",
            min_value=0,
            value=10 if i == 0 else 0,
            key=f"qte_textile_{i}",
        )
        prix_vetement_ht = st.number_input(
            f"Prix unitaire HT support (€) {i+1}",
            min_value=0.0,
            value=4.92,
            format="%.2f",
            key=f"px_textile_{i}",
        )
      with col2:
        if not sans_marquage:
          nb_marquages = st.selectbox(
              f"Nombre de marquages {i+1}",
              [1, 2, 3, 4],
              key=f"nb_m_textile_{i}",
          )
        else:
          nb_marquages = 0

      marquages = []
      if not sans_marquage:
        for m in range(nb_marquages):
          mc1, mc2 = st.columns(2)
          with mc1:
            t_marq = st.selectbox(
                f"Technique M{m+1}",
                ["DTF Textile Fin", "DTF Textile Épais", "Broderie HD"],
                key=f"t_marq_{i}_{m}",
            )
          with mc2:
            if "Broderie" in t_marq:
              emp = st.selectbox(
                  f"Emplacement M{m+1}",
                  [
                      "Poitrine (9x8 cm)",
                      "Dos D10 (25x10 cm)",
                      "Dos Large D20 (25x20 cm)",
                      "Col / Signature (7x2 cm)",
                      "Casquettes / Bonnets",
                      "Manche (8x5 cm)",
                      "Pantalon / Poche",
                      "+ Perso. Nom (Cœur)",
                  ],
                  key=f"emp_{i}_{m}",
              )
            else:
              emp = st.selectbox(
                  f"Emplacement M{m+1}",
                  [
                      "Cœur (13x9 cm)",
                      "Dos D10 (20x13 cm)",
                      "Dos D20 (28x20 cm)",
                      "Format P (37x27 cm)",
                      "Manche (9x8 cm)",
                      "+ Personnalisation Nom",
                      "Casquettes (9*6cm)",
                      (
                          "Bagagerie 20*15cm ou parapluie 9x8 cm ou poche"
                          " pantalon 9*8cm"
                      ),
                  ],
                  key=f"emp_{i}_{m}",
              )
          marquages.append({"technique": t_marq, "emplacement": emp})

      option_ensachage = st.checkbox(
          f"Option ensachage individuel {i+1}",
          value=False,
          key=f"ens_{i}",
      )
      type_sachet = (
          st.selectbox(
              f"Type de sachet {i+1}",
              ["Sachet (T-shirt/Polo)", "Sachet (Veste/Sweat)"],
              key=f"tsach_{i}",
          )
          if option_ensachage
          else ""
      )
      option_assurance = st.checkbox(
          f"Option assurance garantie textile {i+1}",
          value=False,
          key=f"ass_{i}",
      )
      option_stockage = st.checkbox(
          f"Option stockage + picking {i+1}",
          value=False,
          key=f"stock_{i}",
      )
      remise_fidelite = st.number_input(
          f"Réduction fidélité (%) {i+1}",
          min_value=0.0,
          max_value=100.0,
          value=0.0,
          key=f"rem_{i}",
      )

      if qte > 0:
        articles_saisis.append({
            "type_univers": "textile",
            "nom_article": nom_article,
            "quantite": qte,
            "prix_vet_unit": prix_vetement_ht,
            "sans_marquage": sans_marquage,
            "marquages": marquages,
            "option_ensachage": option_ensachage,
            "type_sachet": type_sachet,
            "option_assurance": option_assurance,
            "option_stockage": option_stockage,
            "remise_fidelite": remise_fidelite,
        })
        total_textile_brut += qte * prix_vetement_ht
    else:
      cats_disponibles = (
          df_catalogue.iloc[:, 0]
          .dropna()
          .astype(str)
          .str.strip()
          .unique()
          .tolist()
          if df_catalogue is not None
          else []
      )
      cat_print = st.selectbox(
          f"Catégorie Print & Signalétique {i+1}",
          cats_disponibles
          + ["➕ Autre / Produit hors catalogue (Saisie libre)"],
          key=f"cat_print_{i}",
      )

      if "Autre" in cat_print:
        choix_ref = st.text_input(
            f"Nom / Désignation du produit libre {i+1}",
            value="Produit personnalisé",
            key=f"ref_libre_{i}",
        )
        col1, col2 = st.columns(2)
        with col1:
          qte = st.number_input(
              f"Quantité (exemplaires) {i+1}",
              min_value=0,
              value=1 if i == 0 else 0,
              key=f"qte_print_{i}",
          )
          prix_vetement_ht = st.number_input(
              f"Prix unitaire HT (€) {i+1} (Saisie libre)",
              min_value=0.0,
              value=10.00,
              format="%.4f",
              key=f"px_libre_{i}",
          )
        with col2:
          remise_fidelite = st.number_input(
              f"Remise commerciale (%) {i+1}",
              min_value=0.0,
              max_value=100.0,
              value=0.0,
              key=f"rem_print_{i}",
          )
      else:
        sub_cats = (
            df_catalogue[
                df_catalogue.iloc[:, 0].astype(str).str.strip() == cat_print
            ]
            .iloc[:, 1]
            .dropna()
            .astype(str)
            .str.strip()
            .unique()
            .tolist()
            if df_catalogue is not None
            else []
        )
        choix_sub = st.selectbox(
            f"Sous-catégorie {i+1}", sub_cats, key=f"sub_print_{i}"
        )

        refs_exactes = (
            df_catalogue[
                (
                    df_catalogue.iloc[:, 0].astype(str).str.strip()
                    == cat_print
                )
                & (
                    df_catalogue.iloc[:, 1].astype(str).str.strip()
                    == choix_sub
                )
            ]
            .iloc[:, 2]
            .dropna()
            .astype(str)
            .str.strip()
            .unique()
            .tolist()
            if df_catalogue is not None
            else []
        )
        choix_ref = st.selectbox(
            f"Modèle / Référence exacte {i+1}",
            refs_exactes,
            key=f"ref_print_{i}",
        )

        col1, col2 = st.columns(2)
        with col1:
          qte = st.number_input(
              f"Quantité (exemplaires) {i+1}",
              min_value=0,
              value=100 if i == 0 else 0,
              key=f"qte_print_{i}",
          )
          prix_vetement_ht = obtenir_prix_catalogue_exact_robuste(
              cat_print, choix_sub, choix_ref, qte
          )
          st.metric(
              label=f"Prix unitaire HT (€) {i+1} (Catalogue auto)",
              value=f"{prix_vetement_ht:.4f} €",
          )
        with col2:
          st.success(
              f"✅ Tarif appliqué ({qte} ex) : **{prix_vetement_ht:.4f} € HT**"
          )
          remise_fidelite = st.number_input(
              f"Remise commerciale (%) {i+1}",
              min_value=0.0,
              max_value=100.0,
              value=0.0,
              key=f"rem_print_{i}",
          )

      if qte > 0:
        articles_saisis.append({
            "type_univers": "print",
            "nom_article": (
                f"{cat_print} - {choix_sub} - {choix_ref}"
                if "Autre" not in cat_print
                else choix_ref
            ),
            "quantite": qte,
            "prix_vet_unit": prix_vetement_ht,
            "sans_marquage": True,
            "marquages": [],
            "option_ensachage": False,
            "type_sachet": "",
            "option_assurance": False,
            "option_stockage": False,
            "remise_fidelite": remise_fidelite,
        })

# --- CALCUL DES QUANTITÉS CUMULÉES ---
quantites_cumulees_marquages = {}
for item in articles_saisis:
  if item["type_univers"] == "textile" and not item["sans_marquage"]:
    q = item["quantite"]
    for m in item["marquages"]:
      cle = (m["technique"], m["emplacement"])
      quantites_cumulees_marquages[cle] = (
          quantites_cumulees_marquages.get(cle, 0) + q
      )

frais_tech_auto = 19.80 if total_textile_brut > 0 else 0.0

# --- ONGLET GÉNÉRAL & DEVIS ---
with onglets[10]:
  st.subheader(
      "📊 Récapitulatif Général & Génération du Devis Professionnel"
  )
  if not articles_saisis:
    st.warning(
        "Veuillez renseigner au moins un article avec une quantité supérieure à"
        " 0."
    )
  else:
    supprimer_frais_tech = st.checkbox(
        "⚙️ Supprimer / Offrir les frais techniques de dossier", value=False
    )
    frais_techniques_dossier = (
        0.0 if supprimer_frais_tech else frais_tech_auto
    )

    offrir_frais_broderie = st.checkbox(
        "Supprimer / Offrir les frais techniques de broderie",
        value=False,
        key="cb_offrir_frais_broderie",
    )

    lignes_devis_global = []
    has_broderie_global = False
    quantite_totale_broderie = 0

    for item in articles_saisis:
      q = item["quantite"]
      taux_remise = item["remise_fidelite"] / 100.0
      prix_original = item["prix_vet_unit"]

      px_support = prix_original * (1.0 - taux_remise)
      tot_support = q * px_support

      marquages_calcules = []
      tot_marquages = 0.0

      if item["type_univers"] == "textile" and not item["sans_marquage"]:
        for m in item["marquages"]:
          cle = (m["technique"], m["emplacement"])
          qte_tot_ref = quantites_cumulees_marquages.get(cle, q)
          if "Broderie" in m["technique"]:
            tarif_m_brut = obtenir_tarif_broderie_unitaire(
                m["emplacement"], qte_tot_ref
            )
            has_broderie_global = True
            quantite_totale_broderie += q
          else:
            tarif_m_brut = obtenir_tarif_dtf_unitaire(
                m["technique"], m["emplacement"], qte_tot_ref
            )

          tarif_m = tarif_m_brut * (1.0 - taux_remise)
          tot_marquages += tarif_m * q
          marquages_calcules.append({
              "nom": f"{m['technique']} ({m['emplacement']})",
              "tarif": tarif_m,
              "tarif_brut": tarif_m_brut,
          })

      frais_prog_broderie_calcule = (
          41.0
          if (has_broderie_global and 2 <= quantite_totale_broderie <= 3)
          else (
              23.0
              if (has_broderie_global and 4 <= quantite_totale_broderie <= 11)
              else 0.0
          )
      )

      frais_prog_broderie = (
          0.0 if offrir_frais_broderie else frais_prog_broderie_calcule
      )

      coût_ens_unit = (
          (
              1.38
              if q <= 11
              else (
                  1.24
                  if q <= 24
                  else (
                      1.17
                      if q <= 49
                      else (
                          1.11
                          if q <= 99
                          else (
                              1.08 if q <= 249 else (1.06 if q <= 499 else 1.00)
                          )
                      )
                  )
              )
          )
          if item["option_ensachage"]
          else 0.0
      )
      tot_ens = coût_ens_unit * q

      coût_ass_unit = (
          (
              3.08
              if q <= 11
              else (
                  2.38
                  if q <= 24
                  else (
                      1.83
                      if q <= 49
                      else (
                          1.25
                          if q <= 99
                          else (
                              0.98
                              if q <= 249
                              else (
                                  0.70
                                  if q <= 499
                                  else (0.64 if q <= 999 else 0.61)
                              )
                          )
                      )
                  )
              )
          )
          if item["option_assurance"]
          else 0.0
      )
      tot_ass = coût_ass_unit * q

      coût_stock_unit = (
          (
              1.00
              if q <= 99
              else (
                  0.56
                  if q <= 249
                  else (0.50 if q <= 499 else (0.43 if q <= 999 else 0.30))
              )
          )
          if item["option_stockage"]
          else 0.0
      )
      tot_stock = coût_stock_unit * q

      tot_ligne = tot_support + tot_marquages + tot_ens + tot_ass + tot_stock
      lignes_devis_global.append({
          **item,
          "prix_vet_unit": px_support,
          "prix_original": prix_original,
          "marquages_calcules": marquages_calcules,
          "frais_prog_broderie": frais_prog_broderie,
          "coût_ensachage_unit": coût_ens_unit,
          "coût_assurance_unit": coût_ass_unit,
          "coût_stockage_unit": coût_stock_unit,
          "total_ligne_ht": tot_ligne,
      })

    sous_total_articles = sum(
        [item["total_ligne_ht"] for item in lignes_devis_global]
    )
    frais_prog_total = (
        lignes_devis_global[-1]["frais_prog_broderie"]
        if lignes_devis_global
        else 0.0
    )
    montant_base_port = (
        sous_total_articles + frais_prog_total + frais_techniques_dossier
    )
    frais_port = (
        0.0
        if offrir_port
        else calculer_frais_port(montant_base_port, zone_livraison)
    )
    total_general_ht = montant_base_port + frais_port
    tva = total_general_ht * 0.20
    total_ttc = total_general_ht + tva
    quantite_globale_totale = sum(
        [item["quantite"] for item in lignes_devis_global]
    )
    cout_unitaire_moyen = (
        total_general_ht / quantite_globale_totale
        if quantite_globale_totale > 0
        else 0
    )

    st.write(f"**Quantité globale pièces :** {quantite_globale_totale}")
    st.write(f"**Sous-Total Articles HT :** {sous_total_articles:.2f} €")
    if frais_prog_total > 0:
      st.write(
          f"**Frais de technique & programme Broderie :**"
          f" {frais_prog_total:.2f} € HT"
      )
    st.write(
        f"**Frais techniques de dossier :** {frais_techniques_dossier:.2f} € HT"
    )
    st.write(
        f"**Frais de port ({zone_livraison}) :** {frais_port:.2f} € HT"
        if not offrir_port
        else "**Frais de port :** Offerts (0.00 €)"
    )
    st.markdown(
        f"### **Total Général HT : {total_general_ht:.2f} €** | **TOTAL TTC"
        f" (20%) : {total_ttc:.2f} €**"
    )

    if st.button("📄 Générer le numéro de devis et le PDF"):
      num_devis = obtenir_prochain_numero_devis()

      if not os.path.exists(PDF_DIR):
        os.makedirs(PDF_DIR)

      pdf_filename = os.path.join(
          PDF_DIR, f"Devis_{num_devis.replace('/', '_')}.pdf"
      )
      st.session_state["dernier_pdf"] = pdf_filename
      st.session_state["dernier_num"] = num_devis

      siret_clean = (
          "".join(filter(str.isdigit, client_siret))[:9]
          if client_siret
          else ""
      )

      lignes_export_str = json.dumps(lignes_devis_global, ensure_ascii=False)

      data_crm = {
          "Date": datetime.now().strftime("%Y-%m-%d %H:%M"),
          "Numero_Devis": num_devis,
          "Commercial": conseiller_nom,
          "Client": client_nom,
          "Entreprise": client_entreprise,
          "SIRET_9": siret_clean,
          "Email": client_email,
          "Telephone": client_contact_tel,
          "Quantite_Totale": quantite_globale_totale,
          "Total_HT": round(total_general_ht, 2),
          "Total_TTC": round(total_ttc, 2),
          "Statut": "En cours",
          "Mode_Reglement": mode_reglement,
          "PDF_Path": pdf_filename,
          "Deal_ID": "",
          "Lignes_Articles": lignes_export_str,
      }

      deal_id = synchroniser_avec_hubspot(data_crm)
      if deal_id:
        data_crm["Deal_ID"] = deal_id

      enregistrer_dans_crm_gsheets(data_crm, autoriser_ecrasement=False)

      try:
        doc = SimpleDocTemplate(
            pdf_filename,
            pagesize=A4,
            rightMargin=30,
            leftMargin=30,
            topMargin=30,
            bottomMargin=30,
        )
        story = []
        styles = getSampleStyleSheet()
        style_sub = ParagraphStyle(
            "SubStyle",
            parent=styles["Normal"],
            fontSize=8.5,
            leading=11,
            textColor=colors.HexColor("#4a5568"),
        )
        style_cell = ParagraphStyle(
            "Cell", parent=styles["Normal"], fontSize=9, leading=11
        )
        style_cell_bold = ParagraphStyle(
            "CellBold",
            parent=styles["Normal"],
            fontSize=9,
            leading=11,
            fontName="Helvetica-Bold",
        )
        style_right_bold = ParagraphStyle(
            "RightBold",
            parent=styles["Normal"],
            fontSize=9,
            leading=11,
            fontName="Helvetica-Bold",
            alignment=2,
        )
        style_right_normal = ParagraphStyle(
            "RightNormal",
            parent=styles["Normal"],
            fontSize=9,
            leading=11,
            alignment=2,
        )

        logo_path = (
            "temp_logo.png"
            if logo_file
            else (
                "logo.png"
                if os.path.exists("logo.png")
                else ("logo.jpg" if os.path.exists("logo.jpg") else None)
            )
        )
        if logo_file and logo_path == "temp_logo.png":
          with open(logo_path, "wb") as f:
            f.write(logo_file.getbuffer())

        header_text = Paragraph(
            "<b>APEX Business & Com - SOLUTIONS VISUELLES, PRINT & TEXTILE,"
            " EPI</b><br/>"
            "RCS Vesoul 133 310 086 00011 - Société au capital de 1000"
            " €<br/>"
            "1 Grande Rue 70150 Marnay - Antenne Jura : 39800 Plasne<br/>"
            "Tél (Brice Geny) : 06 32 69 73 28 &nbsp;|&nbsp; Email :"
            " contact@apex-bc.fr",
            style_sub,
        )
        if logo_path and os.path.exists(logo_path):
          img_logo = RLImage(logo_path, width=120, height=50)
          t_header = Table([[img_logo, header_text]], colWidths=[130, 410])
          t_header.setStyle(
              TableStyle([("VALIGN", (0, 0), (-1, -1), "MIDDLE")])
          )
          story.append(t_header)
        else:
          story.append(header_text)

        story.append(Spacer(1, 10))
        story.append(
            Paragraph(
                f"<b>N° Devis :</b> {num_devis} &nbsp;&nbsp;|&nbsp;&nbsp;"
                f" <b>Date :</b> {datetime.now().strftime('%d/%m/%Y')}"
                " &nbsp;&nbsp;|&nbsp;&nbsp; <b>Validité :</b> 30 Jours",
                style_sub,
            )
        )
        story.append(Spacer(1, 10))

        siret_txt = f"<br/>SIRET : {client_siret}" if client_siret else ""
        contact_txt = (
            f"<br/>Contact : {client_contact}" if client_contact else ""
        )
        nom_aff_client = (
            f"<b>{client_entreprise}</b><br/>À l'attention de : {client_nom}"
            if client_entreprise
            else f"<b>{client_nom or 'Client'}</b>"
        )
        client_info_text = (
            f"<b>CLIENT / DESTINATAIRE :</b><br/>{nom_aff_client}<br/>{client_adresse.replace(chr(10), '<br/>')}{siret_txt}{contact_txt}<br/>Email"
            f" : {client_email}"
        )
        order_info_text = (
            f"<b>DÉTAILS DE LA COMMANDE :</b><br/>Quantité globale :"
            f" {quantite_globale_totale} pièces<br/>Délai estimé : 8 à 10 jours"
            f" ouvrés, sauf broderie, 3 à 4 semaines <br/>Commercial :"
            f" {conseiller_nom}"
        )

        t_info = Table(
            [[
                Paragraph(client_info_text, style_cell),
                Paragraph(order_info_text, style_cell),
            ]],
            colWidths=[270, 270],
        )
        t_info.setStyle(
            TableStyle([
                ("BACKGROUND", (0, 0), (-1, -1), colors.HexColor("#f7fafc")),
                ("BOX", (0, 0), (-1, -1), 0.5, colors.HexColor("#cbd5e0")),
                ("VALIGN", (0, 0), (-1, -1), "TOP"),
                ("PADDING", (0, 0), (-1, -1), 8),
            ])
        )
        story.append(t_info)
        story.append(Spacer(1, 15))

        table_data = [[
            Paragraph(
                "<b>DÉSIGNATION & CARACTÉRISTIQUES</b>", style_cell_bold
            ),
            Paragraph("<b>QTÉ</b>", style_cell_bold),
            Paragraph("<b>PRIX UNIT. HT</b>", style_cell_bold),
            Paragraph("<b>TOTAL HT</b>", style_cell_bold),
        ]]

        for item in lignes_devis_global:
          libelle_support = (
              f"<b>Support (Sans marquage) : {item['nom_article']}</b>"
              if item["sans_marquage"]
              else f"<b>Support : {item['nom_article']}</b>"
          )
          table_data.append([
              Paragraph(libelle_support, style_cell),
              str(item["quantite"]),
              f"{item['prix_vet_unit']:.3f} €",
              f"{item['prix_vet_unit']*item['quantite']:.2f} €",
          ])

          if item["remise_fidelite"] > 0:
            table_data.append([
                Paragraph(
                    "&nbsp;&nbsp;&bull; Réduction commerciale / fidélité :"
                    f" -{item['remise_fidelite']}% (appliquée sur référence et"
                    " marquages)",
                    style_cell,
                ),
                "",
                "",
                "",
            ])

          for m in item["marquages_calcules"]:
            table_data.append([
                Paragraph(
                    f"&nbsp;&nbsp;&bull; Marquage : {m['nom']}", style_cell
                ),
                str(item["quantite"]),
                f"{m['tarif']:.2f} €",
                f"{m['tarif']*item['quantite']:.2f} €",
            ])
          if item["option_ensachage"]:
            table_data.append([
                Paragraph(
                    f"&nbsp;&nbsp;&bull; Option : {item['type_sachet']}",
                    style_cell,
                ),
                str(item["quantite"]),
                f"{item['coût_ensachage_unit']:.2f} €",
                f"{item['coût_ensachage_unit']*item['quantite']:.2f} €",
            ])
          if item["option_assurance"]:
            table_data.append([
                Paragraph(
                    "&nbsp;&nbsp;&bull; Option : Assurance MHC (Garantie"
                    " textile)",
                    style_cell,
                ),
                str(item["quantite"]),
                f"{item['coût_assurance_unit']:.2f} €",
                f"{item['coût_assurance_unit']*item['quantite']:.2f} €",
            ])
          if item["option_stockage"]:
            table_data.append([
                Paragraph(
                    "&nbsp;&nbsp;&bull; Option : Mise en stockage + picking",
                    style_cell,
                ),
                str(item["quantite"]),
                f"{item['coût_stockage_unit']:.2f} €",
                f"{item['coût_stockage_unit']*item['quantite']:.2f} €",
            ])

          table_data.append(["", "", "", ""])

        if frais_prog_total > 0:
          table_data.append([
              Paragraph(
                  "Frais de technique & programme Broderie", style_cell
              ),
              "1",
              f"{frais_prog_total:.2f} €",
              f"{frais_prog_total:.2f} €",
          ])
        if frais_techniques_dossier > 0:
          table_data.append([
              Paragraph("Frais techniques de dossier", style_cell),
              "1",
              f"{frais_techniques_dossier:.2f} €",
              f"{frais_techniques_dossier:.2f} €",
          ])
        if frais_port > 0 or offrir_port:
          port_libelle = (
              f"Frais d'envoi ({zone_livraison})"
              if not offrir_port
              else f"Frais d'envoi ({zone_livraison}) - Offerts"
          )
          port_val = f"{frais_port:.2f} €"
          table_data.append(
              [Paragraph(port_libelle, style_cell), "1", port_val, port_val]
          )

        t_main = Table(table_data, colWidths=[260, 45, 115, 120])
        t_main.setStyle(
            TableStyle([
                ("BACKGROUND", (0, 0), (-1, 0), colors.HexColor("#edf2f7")),
                ("GRID", (0, 0), (-1, -1), 0.5, colors.HexColor("#e2e8f0")),
                ("VALIGN", (0, 0), (-1, -1), "MIDDLE"),
                ("PADDING", (0, 0), (-1, -1), 6),
            ])
        )
        story.append(t_main)
        story.append(Spacer(1, 10))

        totaux_data = [
            [
                "",
                Paragraph("Sous-Total HT :", style_right_normal),
                Paragraph(f"{total_general_ht:.2f} €", style_right_normal),
            ],
            [
                "",
                Paragraph("TVA (20%) :", style_right_normal),
                Paragraph(f"{tva:.2f} €", style_right_normal),
            ],
            [
                "",
                Paragraph("TOTAL TTC :", style_right_bold),
                Paragraph(f"{total_ttc:.2f} €", style_right_bold),
            ],
            [
                "",
                Paragraph("Coût unitaire HT / pièce :", style_right_normal),
                Paragraph(f"{cout_unitaire_moyen:.3f} €", style_right_normal),
            ],
        ]
        t_totaux = Table(totaux_data, colWidths=[240, 160, 140])
        t_totaux.setStyle(
            TableStyle([
                ("VALIGN", (0, 0), (-1, -1), "MIDDLE"),
                ("LINEABOVE", (1, 2), (-1, 2), 1, colors.black),
                ("PADDING", (0, 0), (-1, -1), 4),
            ])
        )
        story.append(t_totaux)
        story.append(Spacer(1, 15))

        conditions_text = (
            "<b>Conditions de règlement & Bon pour accord :</b><br/>•"
            f" Règlement : {mode_reglement}<br/>&nbsp;&nbsp;<i>{RIB_APEX}</i><br/>•"
            " Fichiers vectoriels fournis (.AI, .EPS, .PDF).<br/>• Bon pour"
            " accord daté et signé requis."
        )
        story.append(Paragraph(conditions_text, style_sub))

        doc.build(story)
        st.success(
            "✅ Devis PDF professionnel généré avec succès sous le numéro :"
            f" **{num_devis}**"
        )
        st.rerun()
      except Exception as e_pdf:
        st.error(f"❌ Erreur lors de la génération du PDF : {e_pdf}")

if "dernier_pdf" in st.session_state:
  pdf_filename = st.session_state["dernier_pdf"]
  if os.path.exists(pdf_filename):
    with open(pdf_filename, "rb") as f:
      st.download_button(
          "📥 Télécharger le PDF du devis",
          f,
          file_name=os.path.basename(pdf_filename),
          mime="application/pdf",
      )
    st.markdown("---")
    st.subheader("✉️ Envoi direct du devis par e-mail en 1 clic")
    email_dest = st.text_input("Destinataire de l'e-mail", value=client_email)
    sujet_mail = st.text_input(
        "Objet de l'e-mail",
        value=f"Devis {st.session_state.get('dernier_num', '')} - APEX",
    )
    corps_mail = st.text_area(
        "Message",
        value=(
            f"Bonjour {client_nom},\n\nVeuillez trouver ci-joint votre devis"
            f" établi par APEX.\n\nCordialement,\n{conseiller_nom}\nAPEX"
        ),
    )
    mailto_link = f"mailto:{email_dest}?subject={urllib.parse.quote(sujet_mail)}&body={urllib.parse.quote(corps_mail)}"
    st.markdown(
        f'<a href="{mailto_link}" target="_blank"><button'
        ' style="background-color:#2b6cb0; color:white; border:none;'
        " padding:10px 20px; border-radius:5px; cursor:pointer;"
        ' font-weight:bold; width:100%;">📧 Ouvrir dans le client mail'
        " (Secours)</button></a>",
        unsafe_allow_html=True,
    )

# --- ONGLET SUIVI CRM ---
with onglets[11]:
  st.header("📈 Suivi CRM & Duplication Devis (Google Sheets)")
  df_crm = charger_crm_gsheets()

  if not df_crm.empty:
    colonne_statut = (
        "Statut" if "Statut" in df_crm.columns else "Statut du Devis"
    )

    if est_admin:
      st.write(
          "Modifiez le statut d'un devis pour synchroniser automatiquement avec"
          " HubSpot et Google Sheets :"
      )

      column_config_dict = {
          colonne_statut: st.column_config.SelectboxColumn(
              "Statut du Devis",
              help="Statut synchronisé avec HubSpot et Google Sheets",
              options=[
                  "En cours",
                  "Envoyé",
                  "Accepté (Gagné)",
                  "Refusé (Perdu)",
              ],
              required=False,
          )
      }

      if "Total_HT" in df_crm.columns:
        column_config_dict["Total_HT"] = st.column_config.NumberColumn(
            "Total_HT", format="%.2f €"
        )
      if "Total_TTC" in df_crm.columns:
        column_config_dict["Total_TTC"] = st.column_config.NumberColumn(
            "Total_TTC", format="%.2f €"
        )

      if st.session_state.get("crm_sync_report"):
        with st.expander("📋 Dernier rapport de synchronisation", expanded=True):
          for ligne_rep in st.session_state["crm_sync_report"]:
            st.write(ligne_rep)

      edited_df = st.data_editor(
          df_crm,
          column_config=column_config_dict,
          disabled=[
              col
              for col in df_crm.columns
              if col not in [colonne_statut, "Commercial"]
          ],
          use_container_width=True,
          key="crm_editor",
      )

      if st.button("💾 Enregistrer et synchroniser HubSpot"):
        rapport_sync = []
        for _, row in edited_df.iterrows():
          num_dv = str(row.get("Numero_Devis", "")).strip()
          mask = df_crm["Numero_Devis"].astype(str).str.strip() == num_dv
          if not mask.any():
            continue
          base_row = df_crm.loc[mask].iloc[0]
          ancien_statut = str(base_row.get(colonne_statut, "")).strip()
          nouveau_statut = str(row.get(colonne_statut, "")).strip()
          ancien_comm = str(base_row.get("Commercial", "")).strip()
          nouveau_comm = str(row.get("Commercial", "")).strip()
          deal_id = str(row.get("Deal_ID", "") or base_row.get("Deal_ID", "")).strip()

          if ancien_statut != nouveau_statut:
            if deal_id:
              mettre_a_jour_statut_deal_hubspot(deal_id, nouveau_statut)
            mettre_a_jour_statut_gsheets(num_dv, nouveau_statut)
            rapport_sync.append(f"{num_dv} : statut {ancien_statut} -> {nouveau_statut}")

          if nouveau_comm and ancien_comm != nouveau_comm:
            mettre_a_jour_commercial_gsheets_et_hubspot(num_dv, deal_id, nouveau_comm)
            rapport_sync.append(f"{num_dv} : commercial -> {nouveau_comm}")

        st.session_state["crm_sync_report"] = rapport_sync or ["Aucun changement détecté."]
        _charger_crm_gsheets_cache.clear()
    else:
      df_crm_limite = df_crm.iloc[:, :13].copy()
      st.info(
          "🔒 Accès standard : affichage limité aux colonnes A à M du tableau"
          " CRM."
      )
      st.dataframe(df_crm_limite, use_container_width=True)

    st.markdown("---")
    st.subheader("🔁 Actions sur un devis (Duplication & Téléchargement PDF)")

    col_sel1, col_sel2 = st.columns(2)
    with col_sel1:
      devis_a_dupliquer = st.selectbox(
          "Sélectionner un devis",
          df_crm["Numero_Devis"].tolist(),
          key="select_dupli",
      )

    ligne_selectionnee = df_crm[
        df_crm["Numero_Devis"] == devis_a_dupliquer
    ].iloc[0]
    pdf_path_crm = ligne_selectionnee.get("PDF_Path", "")

    with col_sel2:
      st.write("&nbsp;")
      chemin_pdf_final = None
      if pdf_path_crm:
        if os.path.exists(str(pdf_path_crm)):
          chemin_pdf_final = str(pdf_path_crm)
        else:
          nom_fichier_pdf = os.path.basename(str(pdf_path_crm))
          tentative_dossier = os.path.join("devis_pdf", nom_fichier_pdf)
          if os.path.exists(tentative_dossier):
            chemin_pdf_final = tentative_dossier

      if chemin_pdf_final:
        with open(chemin_pdf_final, "rb") as f_pdf:
          st.download_button(
              label="📥 Télécharger le PDF de ce devis",
              data=f_pdf,
              file_name=os.path.basename(chemin_pdf_final),
              mime="application/pdf",
              key="btn_dl_crm",
          )
      else:
        st.warning("⚠️ Fichier PDF physique introuvable sur le disque.")
        if st.button("🔄 Régénérer ce devis PDF"):
          if not os.path.exists(PDF_DIR):
            os.makedirs(PDF_DIR)
          nouveau_chemin = os.path.join(
              PDF_DIR, f"Devis_{str(devis_a_dupliquer).replace('/', '_')}.pdf"
          )

          try:
            doc = SimpleDocTemplate(
                nouveau_chemin,
                pagesize=A4,
                rightMargin=30,
                leftMargin=30,
                topMargin=30,
                bottomMargin=30,
            )
            story = []
            styles = getSampleStyleSheet()
            style_sub = ParagraphStyle(
                "SubStyle",
                parent=styles["Normal"],
                fontSize=8.5,
                leading=11,
                textColor=colors.HexColor("#4a5568"),
            )
            style_cell = ParagraphStyle(
                "Cell", parent=styles["Normal"], fontSize=9, leading=11
            )
            style_cell_bold = ParagraphStyle(
                "CellBold",
                parent=styles["Normal"],
                fontSize=9,
                leading=11,
                fontName="Helvetica-Bold",
            )
            style_right_bold = ParagraphStyle(
                "RightBold",
                parent=styles["Normal"],
                fontSize=9,
                leading=11,
                fontName="Helvetica-Bold",
                alignment=2,
            )
            style_right_normal = ParagraphStyle(
                "RightNormal",
                parent=styles["Normal"],
                fontSize=9,
                leading=11,
                alignment=2,
            )

            logo_path = (
                "logo.png"
                if os.path.exists("logo.png")
                else ("logo.jpg" if os.path.exists("logo.jpg") else None)
            )
            header_text = Paragraph(
                "<b>APEX Business & Com - SOLUTIONS VISUELLES, PRINT &"
                " TEXTILE, EPI</b><br/>"
                "RCS Vesoul 133 310 086 00011 - Société au capital de 1000"
                " €<br/>"
                "1 Grande Rue 70150 Marnay - Antenne Jura : 39800 Plasne<br/>"
                "Tél (Brice Geny) : 06 32 69 73 28 &nbsp;|&nbsp; Email :"
                " contact@apex-bc.fr",
                style_sub,
            )
            if logo_path and os.path.exists(logo_path):
              img_logo = RLImage(logo_path, width=120, height=50)
              t_header = Table([[img_logo, header_text]], colWidths=[130, 410])
              t_header.setStyle(
                  TableStyle([("VALIGN", (0, 0), (-1, -1), "MIDDLE")])
              )
              story.append(t_header)
            else:
              story.append(header_text)

            story.append(Spacer(1, 10))
            story.append(
                Paragraph(
                    f"<b>N° Devis :</b> {devis_a_dupliquer}"
                    f" &nbsp;&nbsp;|&nbsp;&nbsp; <b>Date :</b>"
                    f" {ligne_selectionnee.get('Date', datetime.now().strftime('%d/%m/%Y'))}"
                    " &nbsp;&nbsp;|&nbsp;&nbsp; <b>Validité :</b> 30 Jours",
                    style_sub,
                )
            )
            story.append(Spacer(1, 10))

            client_nom_val = ligne_selectionnee.get("Client", "")
            client_ent_val = ligne_selectionnee.get("Entreprise", "")
            client_email_val = ligne_selectionnee.get("Email", "")
            client_tel_val = ligne_selectionnee.get("Telephone", "")

            nom_aff_client = (
                f"<b>{client_ent_val}</b><br/>À l'attention de :"
                f" {client_nom_val}"
                if client_ent_val
                else f"<b>{client_nom_val or 'Client'}</b>"
            )
            client_info_text = (
                f"<b>CLIENT / DESTINATAIRE :</b><br/>{nom_aff_client}<br/>Email"
                f" : {client_email_val}<br/>Tél : {client_tel_val}"
            )
            order_info_text = (
                f"<b>DÉTAILS DE LA COMMANDE :</b><br/>Quantité globale :"
                f" {ligne_selectionnee.get('Quantite_Totale', '')}"
                " pièces<br/>Commercial (Owner) :"
                f" {ligne_selectionnee.get('Commercial', '')}"
            )

            t_info = Table(
                [[
                    Paragraph(client_info_text, style_cell),
                    Paragraph(order_info_text, style_cell),
                ]],
                colWidths=[270, 270],
            )
            t_info.setStyle(
                TableStyle([
                    ("BACKGROUND", (0, 0), (-1, -1), colors.HexColor("#f7fafc")),
                    ("BOX", (0, 0), (-1, -1), 0.5, colors.HexColor("#cbd5e0")),
                    ("VALIGN", (0, 0), (-1, -1), "TOP"),
                    ("PADDING", (0, 0), (-1, -1), 8),
                ])
            )
            story.append(t_info)
            story.append(Spacer(1, 15))

            table_data = [[
                Paragraph(
                    "<b>DÉSIGNATION & CARACTÉRISTIQUES</b>", style_cell_bold
                ),
                Paragraph("<b>QTÉ</b>", style_cell_bold),
                Paragraph("<b>PRIX UNIT. HT</b>", style_cell_bold),
                Paragraph("<b>TOTAL HT</b>", style_cell_bold),
            ]]

            lignes_json = ligne_selectionnee.get("Lignes_Articles", "")
            has_items = False
            if pd.notna(lignes_json) and str(lignes_json).strip():
              try:
                items_restores = json.loads(lignes_json)
                for item in items_restores:
                  q = item.get("quantite", 0)
                  px_support = item.get("prix_vet_unit", 0)
                  nom = item.get("nom_article", "Article")
                  sans_marquage = item.get("sans_marquage", False)

                  libelle_support = (
                      f"<b>Support (Sans marquage) : {nom}</b>"
                      if sans_marquage
                      else f"<b>Support : {nom}</b>"
                  )
                  table_data.append([
                      Paragraph(libelle_support, style_cell),
                      str(q),
                      f"{px_support:.3f} €",
                      f"{px_support * q:.2f} €",
                  ])

                  remise = item.get("remise_fidelite", 0)
                  if remise > 0:
                    prix_orig = item.get("prix_original", px_support)
                    table_data.append([
                        Paragraph(
                            "&nbsp;&nbsp;&bull; Réduction commerciale /"
                            f" fidélité : -{remise}% (Prix de base :"
                            f" {prix_orig:.3f} € HT)",
                            style_cell,
                        ),
                        "",
                        "",
                        "",
                    ])

                  marquages_restores = item.get("marquages_calcules", [])
                  for m in marquages_restores:
                    table_data.append([
                        Paragraph(
                            f"&nbsp;&nbsp;&bull; Marquage : {m.get('nom', '')}",
                            style_cell,
                        ),
                        str(q),
                        f"{float(m.get('tarif', 0)):.2f} €",
                        f"{float(m.get('tarif', 0)) * q:.2f} €",
                    ])

                  if item.get("option_ensachage", False):
                    table_data.append([
                        Paragraph(
                            "&nbsp;&nbsp;&bull; Option :"
                            f" {item.get('type_sachet', 'Ensachage')}",
                            style_cell,
                        ),
                        str(q),
                        f"{item.get('coût_ensachage_unit', 0):.2f} €",
                        f"{item.get('coût_ensachage_unit', 0) * q:.2f} €",
                    ])
                  if item.get("option_assurance", False):
                    table_data.append([
                        Paragraph(
                            "&nbsp;&nbsp;&bull; Option : Assurance MHC (Garantie"
                            " textile)",
                            style_cell,
                        ),
                        str(q),
                        f"{item.get('coût_assurance_unit', 0):.2f} €",
                        f"{item.get('coût_assurance_unit', 0) * q:.2f} €",
                    ])
                  if item.get("option_stockage", False):
                    table_data.append([
                        Paragraph(
                            "&nbsp;&nbsp;&bull; Option : Mise en stockage +"
                            " picking",
                            style_cell,
                        ),
                        str(q),
                        f"{item.get('coût_stockage_unit', 0):.2f} €",
                        f"{item.get('coût_stockage_unit', 0) * q:.2f} €",
                    ])

                  table_data.append(["", "", "", ""])
                has_items = True
              except Exception as e_json:
                print(f"Erreur lecture JSON: {e_json}")

            if not has_items:
              table_data.append([
                  Paragraph(
                      "<b>Prestation globale / Devis enregistré</b>",
                      style_cell,
                  ),
                  str(ligne_selectionnee.get("Quantite_Totale", "1")),
                  f"{float(ligne_selectionnee.get('Total_HT', 0)):.2f} €",
                  f"{float(ligne_selectionnee.get('Total_HT', 0)):.2f} €",
              ])

            t_main = Table(table_data, colWidths=[260, 45, 115, 120])
            t_main.setStyle(
                TableStyle([
                    ("BACKGROUND", (0, 0), (-1, 0), colors.HexColor("#edf2f7")),
                    ("GRID", (0, 0), (-1, -1), 0.5, colors.HexColor("#e2e8f0")),
                    ("VALIGN", (0, 0), (-1, -1), "MIDDLE"),
                    ("PADDING", (0, 0), (-1, -1), 6),
                ])
            )
            story.append(t_main)
            story.append(Spacer(1, 10))

            total_ht_val = float(ligne_selectionnee.get("Total_HT", 0))
            total_ttc_val = float(ligne_selectionnee.get("Total_TTC", 0))
            tva_val = total_ttc_val - total_ht_val

            totaux_data = [
                [
                    "",
                    Paragraph("Sous-Total HT :", style_right_normal),
                    Paragraph(f"{total_ht_val:.2f} €", style_right_normal),
                ],
                [
                    "",
                    Paragraph("TVA (20%) :", style_right_normal),
                    Paragraph(f"{tva_val:.2f} €", style_right_normal),
                ],
                [
                    "",
                    Paragraph("TOTAL TTC :", style_right_bold),
                    Paragraph(f"{total_ttc_val:.2f} €", style_right_bold),
                ],
            ]
            t_totaux = Table(totaux_data, colWidths=[240, 160, 140])
            t_totaux.setStyle(
                TableStyle([
                    ("VALIGN", (0, 0), (-1, -1), "MIDDLE"),
                    ("LINEABOVE", (1, 2), (-1, 2), 1, colors.black),
                    ("PADDING", (0, 0), (-1, -1), 4),
                ])
            )
            story.append(t_totaux)
            story.append(Spacer(1, 15))

            reglement_crm = ligne_selectionnee.get(
                "Mode_Reglement", "Virement bancaire 30 jours"
            )
            conditions_text = (
                "<b>Conditions de règlement & Bon pour accord :</b><br/>•"
                f" Règlement : {reglement_crm}<br/>&nbsp;&nbsp;<i>{RIB_APEX}</i><br/>•"
                " Fichiers vectoriels fournis (.AI, .EPS, .PDF).<br/>• Bon pour"
                " accord daté et signé requis."
            )
            story.append(Paragraph(conditions_text, style_sub))

            doc.build(story)
            st.success(
                "✅ PDF régénéré avec le design exact et les articles d'origine !"
            )
            st.rerun()
          except Exception as e_reg:
            st.error(f"❌ Erreur lors de la régénération : {e_reg}")

    if st.button("🚀 Charger ce devis dans les articles"):
      st.session_state["pending_client_entreprise_val"] = str(
          ligne_selectionnee.get("Entreprise", "")
      )
      st.session_state["pending_client_nom_val"] = str(
          ligne_selectionnee.get("Client", "")
      )
      st.session_state["pending_client_email_val"] = str(
          ligne_selectionnee.get("Email", "")
      )
      st.session_state["pending_client_tel_val"] = str(
          ligne_selectionnee.get("Telephone", "")
      )

      lignes_json = ligne_selectionnee.get("Lignes_Articles", "")
      if pd.notna(lignes_json) and str(lignes_json).strip():
        try:
          st.session_state["pending_articles_dupliques"] = json.loads(
              lignes_json
          )
        except Exception:
          pass

      st.success(
          f"✅ Devis {devis_a_dupliquer} chargé avec succès ! Redirection..."
      )
      st.rerun()

    st.markdown("---")
    st.subheader("🧾 Facture Proforma Pennylane (Réservé Admin)")

    if not est_admin:
      st.info(
          "🔒 La génération d'une proforma depuis un devis Accepté (Gagné)"
          " est réservée à l'administrateur (Brice Geny)."
      )
    else:
      devis_gagnes = df_crm[df_crm[colonne_statut] == "Accepté (Gagné)"]
      if devis_gagnes.empty:
        st.info(
            "Aucun devis au statut 'Accepté (Gagné)' disponible pour générer"
            " une proforma."
        )
      else:
        devis_proforma_sel = st.selectbox(
            "Sélectionner un devis Accepté (Gagné)",
            devis_gagnes["Numero_Devis"].tolist(),
            key="select_proforma_admin",
        )
        ligne_proforma = devis_gagnes[
            devis_gagnes["Numero_Devis"] == devis_proforma_sel
        ].iloc[0]
        echeancier_note = st.text_input(
            "Note d'échéancier / acompte (modifiable dans Pennylane)",
            value=str(ligne_proforma.get("Mode_Reglement", "")),
            key="input_echeancier_proforma",
        )
        if st.button("🧾 Générer la proforma dans Pennylane"):
          if not est_admin:
            st.error("⛔ Action refusée : droits administrateur requis.")
          else:
            ok_pl, msg_pl = envoyer_proforma_pennylane(
                ligne_proforma, echeancier_note=echeancier_note
            )
            if ok_pl:
              st.success(f"✅ {msg_pl}")
            else:
              st.warning(f"⚠️ {msg_pl}")
  else:
    st.info(
        "Aucun devis dans le CRM pour le moment. Générez votre premier devis"
        " depuis l'onglet Général."
    )
