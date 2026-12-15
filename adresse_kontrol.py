"""Adressekontrol før workerens øvrige behandling."""
import logging
import re
from configuration import (ADRESSE_SHAREPOINT_FIELD, ADRESSE_MANGLER_ROBOTKOMMENTAR,
    ADRESSE_UDFYLDT_ROBOTKOMMENTAR, HOERING_ROBOTKOMMENTAR_FIELD,
    SHAREPOINT_SITE_NAME, SHAREPOINT_LIST_NAME, BEHANDEL_DRY_RUN)
from q_sharepoint_api.functionality.sp_list_item import get_sharepoint_list_item
from q_sharepoint_api.sp_api import get_client
from q_sharepoint_api.sp_time_utils import dk_timestamp
from q_sharepoint_api.sp_list_schema import get_list_schema

logger = logging.getLogger(__name__)


def _kommentar(current, item_id, tekst):
    """Tilføjer og verificerer Robotkommentar via internt API-feltnavn."""
    schema = get_list_schema(SHAREPOINT_SITE_NAME, SHAREPOINT_LIST_NAME)
    felt = HOERING_ROBOTKOMMENTAR_FIELD
    if felt not in schema:
        raise RuntimeError(f"Robotkommentar-feltet {felt!r} findes ikke i skemaet")
    api_name = schema[felt]["api_name"]
    fresh = get_sharepoint_list_item(site_name=SHAREPOINT_SITE_NAME,
        list_name=SHAREPOINT_LIST_NAME, list_item_id=item_id)
    eksisterende = str(fresh.get(felt, fresh.get(api_name)) or "").strip()
    if tekst in eksisterende:
        current.update(fresh)
        logger.info("[ADRESSE_KONTROL] Robotkommentar findes allerede")
        return
    if BEHANDEL_DRY_RUN:
        logger.info("DRY RUN: %s", tekst)
        return
    ny_kommentar = f"{dk_timestamp()}: {tekst}"
    samlet = f"{eksisterende}\n{ny_kommentar}" if eksisterende else ny_kommentar
    client = get_client()
    site_id = client.get_site_id(SHAREPOINT_SITE_NAME)
    list_id = client.get_list_id(site_id, SHAREPOINT_LIST_NAME)
    logger.info("[ADRESSE_KONTROL] Opdaterer Robotkommentar. id=%s API-felt=%s", item_id, api_name)
    client.update_list_item(site_id, list_id, item_id, {api_name: samlet})
    saved = get_sharepoint_list_item(site_name=SHAREPOINT_SITE_NAME,
        list_name=SHAREPOINT_LIST_NAME, list_item_id=item_id)
    gemt = str(saved.get(felt, saved.get(api_name)) or "")
    if tekst not in gemt:
        raise RuntimeError(f"Robotkommentar blev ikke verificeret. id={item_id}, API-felt={api_name}, værdi={gemt!r}")
    current.update(saved)
    logger.info("[ADRESSE_KONTROL] Robotkommentar gemt og verificeret")


def kontroller_adresse(box, current, item_id, *, acadre_oprettet=False):
    """False betyder at main skal udsætte itemet; ingen states sættes her."""
    schema = get_list_schema(SHAREPOINT_SITE_NAME, SHAREPOINT_LIST_NAME)
    if ADRESSE_SHAREPOINT_FIELD not in schema:
        raise ValueError("SharePoint mangler adressekolonnen")
    api_name = schema[ADRESSE_SHAREPOINT_FIELD]["api_name"]
    value = current.get(ADRESSE_SHAREPOINT_FIELD, current.get(api_name))
    adresse = " ".join(str(value or "").split())
    if adresse.casefold() in {"", "-", "--", "---", "ikke oplyst", "ikke angivet"}:
        _kommentar(current, item_id, ADRESSE_MANGLER_ROBOTKOMMENTAR)
        box["afventer_adresse"] = True
        logger.info("[ADRESSE_KONTROL] Adresse mangler; afventer 24 timer")
        return False
    arrangement = box["nfoa"]["arrangement"]
    acadre = box["acadre"]
    arrangement["adresse"] = adresse
    if not acadre_oprettet and not acadre.get("case_id"):
        titel_adresse = re.sub(r"(\b\d{4}),\s+(?=\S)", r"\1 ", adresse)
        acadre["titel"] = f"Arrangement - {titel_adresse}"
    if box.get("afventer_adresse") is True:
        _kommentar(current, item_id, ADRESSE_UDFYLDT_ROBOTKOMMENTAR)
    box["afventer_adresse"] = False
    logger.info("[ADRESSE_KONTROL] Adresse udfyldt; fortsætter")
    return True
