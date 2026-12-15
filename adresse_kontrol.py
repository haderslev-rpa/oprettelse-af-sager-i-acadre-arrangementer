"""Adressekontrol før workerens øvrige behandling."""
import logging
import re
from configuration import (ADRESSE_SHAREPOINT_FIELD, ADRESSE_MANGLER_ROBOTKOMMENTAR,
    ADRESSE_UDFYLDT_ROBOTKOMMENTAR, HOERING_ROBOTKOMMENTAR_FIELD,
    SHAREPOINT_SITE_NAME, SHAREPOINT_LIST_NAME, BEHANDEL_DRY_RUN)
from q_sharepoint_api.functionality.sp_list_item import create_update_sharepoint_list_item, get_sharepoint_list_item
from q_sharepoint_api.sp_list_schema import get_list_schema

logger = logging.getLogger(__name__)


def _kommentar(current, item_id, tekst):
    if tekst in str(current.get(HOERING_ROBOTKOMMENTAR_FIELD) or ""):
        return
    if BEHANDEL_DRY_RUN:
        logger.info("DRY RUN: %s", tekst)
        return
    create_update_sharepoint_list_item(
        site_name=SHAREPOINT_SITE_NAME, list_name=SHAREPOINT_LIST_NAME,
        sharepoint_data={"id": item_id, HOERING_ROBOTKOMMENTAR_FIELD: "", "_robot_comment": tekst},
    )
    saved = get_sharepoint_list_item(site_name=SHAREPOINT_SITE_NAME,
        list_name=SHAREPOINT_LIST_NAME, list_item_id=item_id)
    if tekst not in str(saved.get(HOERING_ROBOTKOMMENTAR_FIELD) or ""):
        raise RuntimeError("Robotkommentar blev ikke verificeret")
    current.update(saved)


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
