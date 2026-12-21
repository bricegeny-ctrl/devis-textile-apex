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
        return True, "OK"
      return False, "Ligne introuvable dans CRM_Apex"
    except Exception as e:
      return False, f"Erreur GSheets statut : {e}"
  return False, "Client GSheets indisponible"


# --- GRILLES TARIFAIRES OFFICIELLES ---
def obtenir_tarif_dtf_unitaire(type_textile, emplacement, qte_totale):
  grille_fin = {
      "Cœur (13x9 cm)": [
          (5, 6.00), (9, 4.50), (19, 3.60), (29, 2.81), (39, 2.50),
          (49, 2.40), (99, 2.00), (249, 1.80), (499, 1.60), (999, 1.40),
          (5000, 1.20), (float("inf"), 0.70),
      ],
      "Dos D10 (20x13 cm)": [
          (5, 7.92), (9, 6.50), (19, 5.50), (29, 5.00), (39, 4.20),
          (49, 4.00), (99, 3.50), (249, 3.00), (499, 2.70), (999, 2.50),
          (5000, 2.00), (float("inf"), 1.00),
      ],
      "Dos D20 (28x20 cm)": [
          (5, 13.67), (9, 10.00), (19, 9.00), (29, 6.90), (39, 6.30),
          (49, 6.00), (99, 5.50), (249, 4.60), (499, 4.00), (999, 3.50),
          (5000, 2.50), (float("inf"), 1.50),
      ],
      "Format P (37x27 cm)": [
          (5, 17.00), (9, 13.00), (19, 12.00), (29, 10.00), (39, 9.00),
          (49, 8.00), (99, 7.50), (249, 6.50), (499, 6.00), (999, 5.00),
          (5000, 4.00), (float("inf"), 2.50),
      ],
      "Manche (9x8 cm)": [
          (5, 7.20), (9, 5.40), (19, 4.32), (29, 3.37), (39, 3.00),
          (49, 2.88), (99, 2.40), (249, 2.16), (499, 1.92), (999, 1.68),
          (5000, 1.44), (float("inf"), 0.84),
      ],
      "+ Personnalisation Nom": [
          (5, 4.39), (9, 3.50), (19, 2.50), (29, 2.20), (39, 1.90),
          (49, 1.80), (99, 1.70), (249, 1.50), (499, 1.30), (999, 0.80),
          (5000, 0.30), (float("inf"), 0.20),
      ],
      "Casquettes (9*6cm)": [
          (5, 7.20), (9, 5.40), (19, 4.32), (29, 3.37), (39, 3.00),
          (49, 2.64), (99, 2.40), (249, 2.16), (499, 1.92), (999, 1.68),
          (5000, 1.20), (float("inf"), 1.20),
      ],
      "Bagagerie 20*15cm ou parapluie 9x8 cm ou poche pantalon 9*8cm": [
          (5, 9.54), (9, 7.50), (19, 6.13), (29, 5.20), (39, 4.59),
          (49, 3.95), (99, 3.59), (249, 3.28), (499, 3.03), (999, 2.82),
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
          (3, 9.21), (11, 8.23), (23, 7.91), (47, 7.35), (95, 5.3),
          (251, 5.23), (503, 4.51), (1007, 3.91), (1511, 3.43), (2015, 3.16),
          (float("inf"), 2.87),
      ],
      "Dos D10 (25x10 cm)": [
          (3, 11.35), (11, 10.44), (23, 9.99), (47, 9.46), (95, 8.86),
          (251, 7.68), (503, 6.45), (1007, 5.23), (1511, 4.42), (2015, 4.10),
          (float("inf"), 3.78),
      ],
      "Dos Large D20 (25x20 cm)": [
          (3, 14.21), (11, 13.61), (23, 13.24), (47, 11.85), (95, 11.10),
          (251, 10.01), (503, 8.22), (1007, 6.55), (1511, 5.54), (2015, 5.15),
          (float("inf"), 4.75),
      ],
      "Col / Signature (7x2 cm)": [
          (3, 6.5), (11, 5.63), (23, 5.10), (47, 4.75), (95, 4.48),
          (251, 3.95), (503, 3.6), (1007, 3.19), (1511, 2.85), (2015, 2.60),
          (float("inf"), 2.41),
      ],
      "Casquettes / Bonnets": [
          (3, 10.47), (11, 9.54), (23, 8.57), (47, 7.71), (95, 6.55),
          (251, 5.35), (503, 4.61), (1007, 4.00), (1511, 3.54), (2015, 3.27),
          (float("inf"), 3.01),
      ],
      "Manche (8x5 cm)": [
          (3, 10.47), (11, 9.54), (23, 8.57), (47, 7.71), (95, 6.55),
          (251, 5.35), (503, 4.61), (1007, 4.00), (1511, 3.54), (2015, 3.27),
          (float("inf"), 3.01),
      ],
      "Pantalon / Poche": [
          (3, 11.07), (11, 10.71), (23, 10.25), (47, 8.78), (95, 7.61),
          (251, 6.28), (503, 5.35), (1007, 4.69), (1511, 4.14), (2015, 3.88),
          (float("inf"), 3.54),
      ],
      "+ Perso. Nom (Cœur)": [
          (3, 4.39), (11, 4.20), (23, 3.95), (47, 3.76), (95, 3.67),
          (251, 3.60), (float("inf"), 3.40),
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


@st.cache_data(ttl=3600, show_spinner=False)
def _charger_owners_hubspot_cache(token_suffix: str):
  hs_token = _obtenir_hubspot_token()
  if not hs_token:
    return []
  headers = {"Authorization": f"Bearer {hs_token}"}
  owners = []
  after = None
  while True:
    params = {"limit": 100}
    if after:
      params["after"] = after
    try:
      resp = requests.get(
          "https://api.hubapi.com/crm/v3/owners",
          headers=headers,
          params=params,
          timeout=8,
      )
      if resp.status_code != 200:
        break
      data = resp.json()
      owners.extend(data.get("results") or [])
      after = data.get("paging", {}).get("next", {}).get("after")
      if not after:
        break
    except Exception:
      break
  return owners


def _resoudre_hubspot_owner_id(nom_commercial: str) -> str:
  cible = (nom_commercial or "").strip()
  if not cible:
    return ""

  mapping_secret = st.secrets.get("HUBSPOT_OWNERS_MAP")
  if isinstance(mapping_secret, dict) and cible in mapping_secret:
    return str(mapping_secret[cible]).strip()

  token = _obtenir_hubspot_token()
  if not token:
    return ""

  cible_norm = _normaliser_nom_pennylane(cible)
  owners = _charger_owners_hubspot_cache(token[-8:])
  for o in owners:
    full_name = f"{o.get('firstName', '')} {o.get('lastName', '')}".strip()
    email = str(o.get("email", "")).strip().lower()
    if (
        _normaliser_nom_pennylane(full_name) == cible_norm
        or email == cible.lower()
    ):
      return str(o.get("id") or "").strip()
  return ""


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
          f"Erreur lecture clients Pennylane ({resp_cust.status_code}) : {resp_cust.text}",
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
      r"\D+", "", str(hs_props.get("siret") or hs_props.get("numero_siret") or "")
  )
  siret_14 = siret_hs if len(siret_hs) == 14 else (siret_cible if len(siret_cible) == 14 else "")
  siren_9 = (siret_14 or siret_cible)[:9] if (siret_14 or siret_cible) else ""

  tel_brut = tel_val or str(hs_props.get("phone") or "").strip()
  tel_final = ""
  if tel_brut:
    digits_tel = re.sub(r"\D+", "", tel_brut)
    if digits_tel:
      tel_final = f"+{digits_tel}" if tel_brut.strip().startswith("+") or len(digits_tel) >= 10 else digits_tel

  payload_company = {
      "name": entreprise.strip(),
      "customer_type": "company",
      "billing_address": {
          "address": adresse_val or "Adresse à compléter",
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

  for item in items:
    q = int(item.get("quantite", 0) or 0)
    if q <= 0:
      continue
    nom_art = str(item.get("nom_article", "Article")).strip() or "Article"
    px_support = float(item.get("prix_vet_unit", 0.0) or 0.0)
    lignes_payload.append({
        "label": nom_art,
        "quantity": q,
        "unit": "piece",
        "raw_currency_unit_price": f"{px_support:.2f}",
        "vat_rate": "FR_200",
    })
    for mc in (item.get("marquages_calcules") or []):
      if isinstance(mc, dict):
        lib_m = str(mc.get("nom") or "Marquage / Broderie").strip()
        tarif_m = float(mc.get("tarif", 0.0) or 0.0)
        lignes_payload.append({
            "label": f"{lib_m} — {nom_art}",
            "quantity": q,
            "unit": "piece",
            "raw_currency_unit_price": f"{tarif_m:.2f}",
            "vat_rate": "FR_200",
        })
  return lignes_payload or [{
      "label": f"PROFORMA — Devis {num_devis}",
      "quantity": 1,
      "unit": "piece",
      "raw_currency_unit_price": f"{float(total_ht or 0):.2f}",
      "vat_rate": "FR_200",
  }]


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
    return False, "Clé `PENNYLANE_API_KEY` absente dans `st.secrets`."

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
    return False, err_client or f"Aucun customer_id pour le devis {num_devis}."

  lignes_payload = _construire_lignes_proforma_exactes(
      ligne_devis, num_devis, total_ht
  )
  note_reglement = (echeancier_note or reglement or "").strip()
  today_str = datetime.now().strftime("%Y-%m-%d")

  payload = {
      "date": today_str,
      "deadline": today_str,
      "pdf_invoice_subject": f"PROFORMA — Devis {num_devis}" if num_devis else "PROFORMA",
      "invoice_lines": lignes_payload,
      "customer_id": customer_id,
  }
  if note_reglement:
    payload["pdf_invoice_free_text"] = f"Conditions / Échéancier : {note_reglement}"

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
      statut_pl = quote_obj.get("status") or quote_obj.get("state") or "inconnu"
      return (
          True,
          f"Proforma Pennylane créé (Réf. {quote_id}, statut={statut_pl},"
          f" customer_id={customer_id}) pour le devis {num_devis}.",
      )
    return False, f"Erreur API Pennylane ({resp.status_code}) : {resp.text}"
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


def obtenir_prix_catalogue_exact_robuste(cat_choisie, sub_choisie, ref_choisie, qte):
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
    if (
        str(df_all.iloc[r, 0]).strip().lower() == str(cat_choisie).lower().strip()
        and str(df_all.iloc[r, 1]).strip().lower() == str(sub_choisie).lower().strip()
        and str(df_all.iloc[r, 2]).strip().lower() == str(ref_choisie).lower().strip()
    ):
      best_row = r
      break
  if best_row == -1 or not col_ranges:
    return 0.15
  cols_tries = sorted(col_ranges.keys(), key=lambda x: col_ranges[x][0])
  for c in cols_tries:
    val = df_all.iloc[best_row, c]
    if pd.notna(val) and float(val) > 0:
      palier_min_qte, _ = col_ranges[c]
      prix_palier_min = float(val)
      break
  else:
    return 0.15
  if 0 < qte < palier_min_qte:
    return round((palier_min_qte * prix_palier_min) / qte, 4)
  for c, (r_min, r_max) in col_ranges.items():
    if r_min <= qte <= r_max:
      val_prix = df_all.iloc[best_row, c]
      if pd.notna(val_prix) and float(val_prix) > 0:
        return round(float(val_prix), 4)
  return round(prix_palier_min, 4)


# --- SYNCHRONISATION HUBSPOT ---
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

  siret_9 = "".join(filter(str.isdigit, str(client_data.get("SIRET_9", "") or "")))[:9]
  entreprise_nom = str(client_data.get("Entreprise", "") or "").strip()
  nom_client = str(client_data.get("Client", "") or "").strip()
  email = str(client_data.get("Email", "") or "").strip()
  telephone = str(client_data.get("Telephone", "") or "").strip()
  commercial = str(client_data.get("Commercial", "") or "").strip()
  num_devis = str(client_data.get("Numero_Devis", "") or "").strip()
  montant_ht = str(client_data.get("Total_HT", 0))
  owner_id = _resoudre_hubspot_owner_id(commercial)

  company_id = None
  search_url = "https://api.hubapi.com/crm/v3/objects/companies/search"
  if siret_9:
    for prop in ("siret", "siren", "numero_siret"):
      for op in ("EQ", "CONTAINS_TOKEN"):
        try:
          resp = requests.post(
              search_url,
              headers=headers,
              json={
                  "filterGroups": [{
                      "filters": [{"propertyName": prop, "operator": op, "value": siret_9}]
                  }],
                  "limit": 5,
              },
              timeout=5,
          )
          if resp.status_code == 200 and resp.json().get("results"):
            company_id = resp.json()["results"][0]["id"]
            break
        except Exception:
          pass
      if company_id:
        break

  if not company_id and entreprise_nom:
    create_company_url = "https://api.hubapi.com/crm/v3/objects/companies"
    resp_comp = requests.post(
        create_company_url,
        headers=headers,
        json={"properties": {"name": entreprise_nom, **({"siret": siret_9} if siret_9 else {})}},
        timeout=5,
    )
    if resp_comp.status_code in [200, 201]:
      company_id = resp_comp.json().get("id")

  contact_id = None
  if email:
    resp_c = requests.post(
        "https://api.hubapi.com/crm/v3/objects/contacts/search",
        headers=headers,
        json={"filterGroups": [{"filters": [{"propertyName": "email", "operator": "EQ", "value": email}]}]},
        timeout=5,
    )
    if resp_c.status_code == 200 and resp_c.json().get("results"):
      contact_id = resp_c.json()["results"][0]["id"]

  if not contact_id:
    parts_nom = nom_client.split(" ", 1)
    resp_contact = requests.post(
        "https://api.hubapi.com/crm/v3/objects/contacts",
        headers=headers,
        json={
            "properties": {
                "firstname": parts_nom[0],
                "lastname": parts_nom[1] if len(parts_nom) > 1 else "",
                "email": email,
                "phone": telephone,
            }
        },
        timeout=5,
    )
    if resp_contact.status_code in [200, 201]:
      contact_id = resp_contact.json().get("id")

  if contact_id and company_id:
    requests.put(
        f"https://api.hubapi.com/crm/v3/objects/contacts/{contact_id}/associations/companies/{company_id}/contact_to_company",
        headers=headers,
        timeout=5,
    )

  deal_id = str(client_data.get("Deal_ID", "") or "").strip() or None
  dealname = f"Devis {num_devis} - {entreprise_nom or nom_client}".strip()
  if not deal_id and num_devis:
    deal_id = _rechercher_deal_hubspot(headers, dealname)

  deal_props = {"dealname": dealname, "amount": montant_ht}
  if owner_id:
    deal_props["hubspot_owner_id"] = owner_id

  if deal_id:
    requests.patch(
        f"https://api.hubapi.com/crm/v3/objects/deals/{deal_id}",
        headers=headers,
        json={"properties": deal_props},
        timeout=5,
    )
    if company_id:
      requests.put(
          f"https://api.hubapi.com/crm/v3/objects/deals/{deal_id}/associations/companies/{company_id}/deal_to_company",
          headers=headers,
          timeout=5,
      )
    return deal_id

  if company_id:
    resp_deal = requests.post(
        "https://api.hubapi.com/crm/v3/objects/deals",
        headers=headers,
        json={
            "properties": {
                **deal_props,
                "dealstage": "appointmentscheduled",
                "pipeline": "default",
            }
        },
        timeout=5,
    )
    if resp_deal.status_code in [200, 201]:
      deal_id = resp_deal.json().get("id")
      requests.put(
          f"https://api.hubapi.com/crm/v3/objects/deals/{deal_id}/associations/companies/{company_id}/deal_to_company",
          headers=headers,
          timeout=5,
      )
  return deal_id


def mettre_a_jour_statut_deal_hubspot(deal_id, statut_str):
  deal_id = str(deal_id or "").strip()
  if not deal_id or deal_id.lower() == "nan":
    return False, "Deal_ID vide"
  hubspot_token = _obtenir_hubspot_token()
  if not hubspot_token:
    return False, "Token HubSpot manquant"

  mapping_stages = {
      "En cours": "appointmentscheduled",
      "Envoyé": "qualifiedtobuy",
      "Accepté (Gagné)": "closedwon",
      "Refusé (Perdu)": "closedlost",
  }
  stage_hs = mapping_stages.get(statut_str, "appointmentscheduled")
  resp = requests.patch(
      f"https://api.hubapi.com/crm/v3/objects/deals/{deal_id}",
      headers={
          "Authorization": f"Bearer {hubspot_token}",
          "Content-Type": "application/json",
      },
      json={"properties": {"dealstage": stage_hs}},
      timeout=8,
  )
  if resp.status_code == 200:
    return True, f"HTTP 200 ({stage_hs})"
  return False, f"HTTP {resp.status_code} : {resp.text}"


def mettre_a_jour_commercial_gsheets_et_hubspot(num_devis, deal_id, nouveau_commercial):
  messages = []
  client = obtenir_client_gspread()
  if client:
    try:
      sheet = client.open("CRM_Apex").sheet1
      ligne_num = _trouver_ligne_numero_devis(sheet, num_devis)
      if ligne_num:
        entetes = sheet.row_values(1)
        if "Commercial" in entetes:
          col_idx = entetes.index("Commercial") + 1
          sheet.update_cell(ligne_num, col_idx, nouveau_commercial)
          _charger_crm_gsheets_cache.clear()
          messages.append("GSheets OK")
    except Exception as e:
      messages.append(f"GSheets ERR: {e}")

  hubspot_token = _obtenir_hubspot_token()
  deal_id = str(deal_id or "").strip()
  if deal_id and deal_id.lower() != "nan" and hubspot_token:
    owner_id = _resoudre_hubspot_owner_id(nouveau_commercial)
    if owner_id:
      resp = requests.patch(
          f"https://api.hubapi.com/crm/v3/objects/deals/{deal_id}",
          headers={
              "Authorization": f"Bearer {hubspot_token}",
              "Content-Type": "application/json",
          },
          json={"properties": {"hubspot_owner_id": owner_id}},
          timeout=8,
      )
      if resp.status_code == 200:
        messages.append(f"HubSpot owner={owner_id} (HTTP 200)")
      else:
        messages.append(f"HubSpot owner ERR ({resp.status_code}): {resp.text}")
    else:
      messages.append("Owner HubSpot introuvable (vérifier scope owners.read ou HUBSPOT_OWNERS_MAP)")
  return " | ".join(messages) or "Rien à mettre à jour"


# --- SESSION STATE ---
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

st.sidebar.title("📋 Infos Client & Expédition")
client_siret = st.sidebar.text_input("SIRET", "")
client_nom = st.sidebar.text_input("Nom du Client", key="client_nom_val")
client_entreprise = st.sidebar.text_input("Société / Entreprise", key="client_entreprise_val")
client_contact = st.sidebar.text_input("Nom de contact", key="client_contact_val")
client_adresse = st.sidebar.text_area("Adresse complète", key="client_adresse_val")
client_email = st.sidebar.text_input("Email", key="client_email_val")
client_contact_tel = st.sidebar.text_input("Téléphone", key="client_tel_val")
logo_file = st.sidebar.file_uploader("Logo entreprise (PNG/JPG)", type=["png", "jpg", "jpeg"])
st.sidebar.markdown("---")
zone_livraison = st.sidebar.selectbox(
    "Zone de Livraison",
    ["France Continentale", "Livraison Corse, Monaco ou Andorre", "Espace UE"],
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

onglets = st.tabs([f"Article {i+1}" for i in range(10)] + ["📊 Général & Devis", "📈 Suivi CRM"])

articles_saisis = []
total_textile_brut = 0.0
df_catalogue = charger_catalogue_print()

for i in range(10):
  with onglets[i]:
    st.subheader(f"Configuration de l'Article {i+1}")
    metier_type = st.radio(
        f"Univers / Métier pour l'Article {i+1}",
        ["👕 Textile & Marquage (DTF / Broderie)", "📄 Print, Papeterie & Signalétique (Catalogue APEX)"],
        key=f"metier_{i}",
    )
    if "Textile" in metier_type:
      sans_marquage = st.checkbox(f"Vêtement sans marquage (fourniture seule) {i+1}", value=False, key=f"sans_marq_{i}")
      nom_article = st.text_input(f"Référence / Nom du vêtement {i+1}", value="T-Shirt 100% coton bio" if i == 0 else f"Vêtement {i+1}", key=f"nom_textile_{i}")
      qte = st.number_input(f"Quantité (pcs) {i+1}", min_value=0, value=10 if i == 0 else 0, key=f"qte_textile_{i}")
      prix_vetement_ht = st.number_input(f"Prix unitaire HT support (€) {i+1}", min_value=0.0, value=4.92, format="%.2f", key=f"px_textile_{i}")
      marquages = []
      if not sans_marquage:
        nb_marquages = st.selectbox(f"Nombre de marquages {i+1}", [1, 2, 3, 4], key=f"nb_m_textile_{i}")
        for m in range(nb_marquages):
          t_marq = st.selectbox(f"Technique M{m+1}", ["DTF Textile Fin", "DTF Textile Épais", "Broderie HD"], key=f"t_marq_{i}_{m}")
          emp = st.text_input(f"Emplacement M{m+1}", value="Cœur (13x9 cm)", key=f"emp_{i}_{m}")
          marquages.append({"technique": t_marq, "emplacement": emp})
      remise_fidelite = st.number_input(f"Réduction fidélité (%) {i+1}", min_value=0.0, max_value=100.0, value=0.0, key=f"rem_{i}")
      if qte > 0:
        articles_saisis.append({
            "type_univers": "textile",
            "nom_article": nom_article,
            "quantite": qte,
            "prix_vet_unit": prix_vetement_ht,
            "sans_marquage": sans_marquage,
            "marquages": marquages,
            "remise_fidelite": remise_fidelite,
        })
        total_textile_brut += qte * prix_vetement_ht
    else:
      qte = st.number_input(f"Quantité (exemplaires) {i+1}", min_value=0, value=0, key=f"qte_print_{i}")
      prix_vetement_ht = st.number_input(f"Prix unitaire HT (€) {i+1}", min_value=0.0, value=10.0, format="%.4f", key=f"px_libre_{i}")
      remise_fidelite = st.number_input(f"Remise commerciale (%) {i+1}", min_value=0.0, max_value=100.0, value=0.0, key=f"rem_print_{i}")
      if qte > 0:
        articles_saisis.append({
            "type_univers": "print",
            "nom_article": f"Produit print {i+1}",
            "quantite": qte,
            "prix_vet_unit": prix_vetement_ht,
            "sans_marquage": True,
            "marquages": [],
            "remise_fidelite": remise_fidelite,
        })

with onglets[10]:
  st.subheader("📊 Récapitulatif Général & Génération du Devis Professionnel")
  if not articles_saisis:
    st.warning("Veuillez renseigner au moins un article avec une quantité supérieure à 0.")
  else:
    frais_techniques_dossier = 19.80 if total_textile_brut > 0 else 0.0
    lignes_devis_global = []
    for item in articles_saisis:
      q = item["quantite"]
      taux_remise = item["remise_fidelite"] / 100.0
      px_support = item["prix_vet_unit"] * (1.0 - taux_remise)
      marquages_calcules = []
      tot_marq = 0.0
      if item["type_univers"] == "textile" and not item["sans_marquage"]:
        for m in item["marquages"]:
          tarif_m = (
              obtenir_tarif_broderie_unitaire(m["emplacement"], q)
              if "Broderie" in m["technique"]
              else obtenir_tarif_dtf_unitaire(m["technique"], m["emplacement"], q)
          ) * (1.0 - taux_remise)
          tot_marq += tarif_m * q
          marquages_calcules.append({"nom": f"{m['technique']} ({m['emplacement']})", "tarif": tarif_m})
      lignes_devis_global.append({
          **item,
          "prix_vet_unit": px_support,
          "prix_original": item["prix_vet_unit"],
          "marquages_calcules": marquages_calcules,
          "total_ligne_ht": q * px_support + tot_marq,
      })

    sous_total_articles = sum(x["total_ligne_ht"] for x in lignes_devis_global)
    frais_port = 0.0 if offrir_port else calculer_frais_port(sous_total_articles + frais_techniques_dossier, zone_livraison)
    total_general_ht = sous_total_articles + frais_techniques_dossier + frais_port
    total_ttc = total_general_ht * 1.20
    quantite_globale_totale = sum(x["quantite"] for x in lignes_devis_global)

    st.markdown(f"### **Total Général HT : {total_general_ht:.2f} €** | **TOTAL TTC (20%) : {total_ttc:.2f} €**")

    if st.button("📄 Générer le numéro de devis et le PDF"):
      num_devis = obtenir_prochain_numero_devis()
      os.makedirs(PDF_DIR, exist_ok=True)
      pdf_filename = os.path.join(PDF_DIR, f"Devis_{num_devis.replace('/', '_')}.pdf")
      st.session_state["dernier_pdf"] = pdf_filename
      st.session_state["dernier_num"] = num_devis

      data_crm = {
          "Date": datetime.now().strftime("%Y-%m-%d %H:%M"),
          "Numero_Devis": num_devis,
          "Commercial": conseiller_nom,
          "Client": client_nom,
          "Entreprise": client_entreprise,
          "SIRET_9": "".join(filter(str.isdigit, client_siret or ""))[:9],
          "Email": client_email,
          "Telephone": client_contact_tel,
          "Quantite_Totale": quantite_globale_totale,
          "Total_HT": round(total_general_ht, 2),
          "Total_TTC": round(total_ttc, 2),
          "Statut": "En cours",
          "Mode_Reglement": mode_reglement,
          "PDF_Path": pdf_filename,
          "Deal_ID": "",
          "Lignes_Articles": json.dumps(lignes_devis_global, ensure_ascii=False),
      }
      deal_id = synchroniser_avec_hubspot(data_crm)
      if deal_id:
        data_crm["Deal_ID"] = deal_id
      enregistrer_dans_crm_gsheets(data_crm, autoriser_ecrasement=False)

      doc = SimpleDocTemplate(pdf_filename, pagesize=A4)
      styles = getSampleStyleSheet()
      doc.build([
          Paragraph(f"Devis {num_devis} — {client_entreprise or client_nom}", styles["Title"]),
          Spacer(1, 12),
          Paragraph(f"Total HT : {total_general_ht:.2f} € | Total TTC : {total_ttc:.2f} €", styles["Normal"]),
      ])
      st.success(f"✅ Devis PDF généré : **{num_devis}**")
      st.rerun()

with onglets[11]:
  st.header("📈 Suivi CRM & Duplication Devis (Google Sheets)")
  df_crm = charger_crm_gsheets()

  if not df_crm.empty:
    colonne_statut = "Statut" if "Statut" in df_crm.columns else "Statut du Devis"

    if est_admin:
      deals_non_vides = (
          int(df_crm["Deal_ID"].astype(str).str.strip().replace({"": pd.NA, "nan": pd.NA}).notna().sum())
          if "Deal_ID" in df_crm.columns
          else 0
      )
      st.caption(
          f"Debug CRM — lignes: {len(df_crm)} | Deals non vides: {deals_non_vides} | "
          f"Token HS: {'OK' if _obtenir_hubspot_token() else 'MANQUANT'} | "
          f"Clé PL: {'OK' if st.secrets.get('PENNYLANE_API_KEY') else 'MANQUANTE'}"
      )

      if st.session_state.get("crm_sync_report"):
        with st.expander("📋 Dernier rapport de synchronisation", expanded=True):
          for ligne_rep in st.session_state["crm_sync_report"]:
            st.write(ligne_rep)

      column_config_dict = {
          colonne_statut: st.column_config.SelectboxColumn(
              "Statut du Devis",
              options=["En cours", "Envoyé", "Accepté (Gagné)", "Refusé (Perdu)"],
              required=False,
          )
      }
      edited_df = st.data_editor(
          df_crm,
          column_config=column_config_dict,
          disabled=[c for c in df_crm.columns if c not in [colonne_statut, "Commercial"]],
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
            ok_hs, msg_hs = mettre_a_jour_statut_deal_hubspot(deal_id, nouveau_statut)
            ok_gs, msg_gs = mettre_a_jour_statut_gsheets(num_dv, nouveau_statut)
            rapport_sync.append(
                f"{num_dv} : statut {ancien_statut} -> {nouveau_statut} "
                f"(HS: {'OK' if ok_hs else 'ERR'} {msg_hs} | GS: {'OK' if ok_gs else 'ERR'} {msg_gs})"
            )

          if nouveau_comm and ancien_comm != nouveau_comm:
            res_comm = mettre_a_jour_commercial_gsheets_et_hubspot(num_dv, deal_id, nouveau_comm)
            rapport_sync.append(f"{num_dv} : commercial -> {nouveau_comm} ({res_comm})")

        st.session_state["crm_sync_report"] = rapport_sync or ["Aucun changement détecté."]
        _charger_crm_gsheets_cache.clear()

      st.markdown("---")
      st.subheader("🧾 Facture Proforma Pennylane (Réservé Admin)")
      devis_gagnes = df_crm[df_crm[colonne_statut] == "Accepté (Gagné)"]
      if devis_gagnes.empty:
        st.info("Aucun devis au statut 'Accepté (Gagné)' disponible.")
      else:
        devis_proforma_sel = st.selectbox(
            "Sélectionner un devis Accepté (Gagné)",
            devis_gagnes["Numero_Devis"].tolist(),
            key="select_proforma_admin",
        )
        ligne_proforma = devis_gagnes[devis_gagnes["Numero_Devis"] == devis_proforma_sel].iloc[0]
        echeancier_note = st.text_input(
            "Note d'échéancier / acompte (modifiable dans Pennylane)",
            value=str(ligne_proforma.get("Mode_Reglement", "")),
            key="input_echeancier_proforma",
        )
        if st.button("🧾 Générer la proforma dans Pennylane"):
          ok_pl, msg_pl = envoyer_proforma_pennylane(ligne_proforma, echeancier_note=echeancier_note)
          st.session_state["pennylane_last_report"] = (ok_pl, msg_pl)
        if "pennylane_last_report" in st.session_state:
          ok_pl, msg_pl = st.session_state["pennylane_last_report"]
          if ok_pl:
            st.success(f"✅ {msg_pl}")
          else:
            st.warning(f"⚠️ {msg_pl}")
          st.code(msg_pl)
    else:
      st.dataframe(df_crm.iloc[:, :13].copy(), use_container_width=True)
  else:
    st.info("Aucun devis dans le CRM pour le moment.")
```[cite: 8, 10, 11]

### Dernier contrôle si ça bloque encore
* **HubSpot :** regarde la ligne `Debug CRM` au-dessus du tableau — si `Deals non vides` est à `0`, c'est la colonne `Deal_ID` de `CRM_Apex` qui est vide ; si `HubSpot owner ERR` apparaît, vérifie le scope `crm.objects.owners.read` ou ajoute `HUBSPOT_OWNERS_MAP` dans `secrets.toml`[cite: 11].
* **Pennylane :** le `st.code(msg_pl)` affichera `customer_id` et `statut=...` ; si `statut` est un brouillon ou autre étape, filtre sur **Tous les devis** dans Pennylane[cite: 11].
