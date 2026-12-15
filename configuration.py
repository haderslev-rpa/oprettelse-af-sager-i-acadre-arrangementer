"""Konfiguration til processen for Acadre-arrangementssager."""
import os
from pathlib import Path
from dotenv import load_dotenv
# ------------------------------------------------------------
# PROJEKT
# ------------------------------------------------------------
PROJECT_ROOT = Path(
    __file__
).resolve().parent
ENV_FILE = (
    PROJECT_ROOT
    / ".env"
)
# ------------------------------------------------------------
# .ENV
# ------------------------------------------------------------
load_dotenv(
    dotenv_path=ENV_FILE,
    override=False,
)
# ------------------------------------------------------------
# PLAYWRIGHT
# ------------------------------------------------------------
HEADLESS = (
    os.getenv(
        "HEADLESS",
        "true",
    )
    .strip()
    .lower()
    == "true"
)
# ------------------------------------------------------------
# NFOA OUTPUT
# ------------------------------------------------------------
NFOA_OUTPUT_ROOT = Path(
    os.getenv(
        "NFOA_OUTPUT_ROOT",
        str(
            PROJECT_ROOT
            / "nfoa_output"
        ),
    )
).expanduser().resolve()
# ------------------------------------------------------------
# PRODUCER
# ------------------------------------------------------------
NFOA_DEDUPLICATION_ENABLED = (
    os.getenv(
        "NFOA_DEDUPLICATION_ENABLED",
        "true",
    )
    .strip()
    .lower()
    == "true"
)
# ------------------------------------------------------------
# SHAREPOINT
# ------------------------------------------------------------
SHAREPOINT_SITE_NAME = (
    "Automatisering"
)
SHAREPOINT_LIST_NAME = (
    "Oprettelse af sager i Acadre - Arrangementer"
)
# ------------------------------------------------------------
# ACADRE - faste arrangementskoder
# ------------------------------------------------------------
ACADRE_CREDENTIAL_NAME = "DIRXHP"
ACADRE_CASE_TYPE = "EMSAG"
ACADRE_SUBJECT_CODE = "20.15.00"
ACADRE_FACET_CODE = "G01"
ACADRE_RESPONSIBLE_EMPLOYEE = "dihluj - Heidi Lundø Jensen"
ACADRE_TIMEOUT_MS = 120_000
# ------------------------------------------------------------
# FORDELINGSARK - kopi paa Automatisering
# ------------------------------------------------------------
FORDELINGSARK_SITE_NAME = "EB_Byggeri_og_Sekretariat"
FORDELINGSARK_DRIVE_ID = "b!vb9qZjXlVUGAZMPoWHO5FZNqMRv2XiVMvGsijWLBdmDBDo5OQPQsRqHQECsUof7C"
FORDELINGSARK_ITEM_ID = "01Y226ZCQF72IMKWWAAZDKWTFN6GE7B5US"
FORDELINGSARK_FILE_NAME = "Fordelingsark 2026.xlsx"
FORDELINGSARK_SHEET_NAME = "Netforvaltningen"
FORDELINGSARK_FIELD = "P_x00e5_fordelingsark"
# Ingen ukendt Acadre-lukning eller SharePoint-sletning i testmode.
ACADRE_AFSLUTNING_ENABLED = False
ACADRE_AFSLUTNING_FIELD = "Godkendtogsendt_x003f_"
# Beskyt mod rigtige eksterne aendringer under test.
BEHANDEL_DRY_RUN = False
# ------------------------------------------------------------
# DEFER - ATS Defer Monitor
# ------------------------------------------------------------
DEFER_CHECK_HOURS = int(os.getenv("DEFER_CHECK_HOURS", "24"))
if DEFER_CHECK_HOURS <= 0:
    raise ValueError("DEFER_CHECK_HOURS skal være større end 0.")

# Dokumentimport til Acadre (koderne for aktindsigt skal matche Acadre-miljøet).
ACADRE_DOKUMENTTYPE = "I"
ACADRE_DOKUMENTKATEGORI = "Henvend - Henvendelse"
ACADRE_DOKUMENTSTATUS = "J"
ACADRE_AKTINDSIGT_AABEN = os.getenv("ACADRE_AKTINDSIGT_AABEN", "3")
ACADRE_AKTINDSIGT_DELVIS = os.getenv("ACADRE_AKTINDSIGT_DELVIS", "2")
ACADRE_ADGANGSKODE_BORGERSAG = "BS - Borgersag"

# Høringskontrol ved genoptagelse
HOERING_SENDT_FIELD = "Sendtih_x00f8_ringhos"
HOERING_AFSLUTTET_FIELD = "H_x00f8_ringafsluttet_x003f_"
HOERING_GODKENDT_STATUS = "Godkendt"
HOERING_AFVIST_STATUS = "Afvist"
HOERING_ROBOTKOMMENTAR_FIELD = "Robotkommentar"

# ============================================================
# OUTLOOK-OPRYDNING
# ============================================================

OUTLOOK_OA001_MAILBOX = "arrangementer@haderslev.dk"
OUTLOOK_OA001_FOLDER = "inbox"

OUTLOOK_OA001_SUBJECT = (
    "OIB Borgerblanket: OA001 - "
    "Ansøgning om tilladelse til offentligt arrangement"
)

OUTLOOK_OA001_ATTACHMENT = "OIOXml.xml"

OUTLOOK_OA001_DRY_RUN = (
    os.getenv("OUTLOOK_OA001_DRY_RUN", "true").lower() != "false"
)

OUTLOOK_OA001_LIMIT = int(
    os.getenv("OUTLOOK_OA001_LIMIT", "100")
)


# ============================================================
# BILAG DER IKKE SKAL UPLOADES
# ============================================================

UDELADTE_SHAREPOINT_BILAG = ()
UDELADTE_ACADRE_BILAG = ("OA001.xml",)
UDELADTE_BILAG = UDELADTE_ACADRE_BILAG

# Adressekontrol
ADRESSE_SHAREPOINT_FIELD = "Arrangement adresse"
ADRESSE_MANGLER_DEFER_HOURS = 24
ADRESSE_MANGLER_ROBOTKOMMENTAR = (
    "Arrangment adresse mangler. Sagsbehandler bedes fremskaffe adressen, "
    "før robotten kan fortsætte - sagen er udsat i 24 timer."
)
ADRESSE_UDFYLDT_ROBOTKOMMENTAR = "Arrangement adresse er nu udfyldt - robotbehandlingen fortsætter."
OUTLOOK_SHAREPOINT_XML_FILENAME = "OA001.xml"
OUTLOOK_XML_MATCH_FIELD = "ProjektNavn"
