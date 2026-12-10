"""Kontrollerer godkendte høringssvar ved genoptagelse af et ATS-item."""
from __future__ import annotations

import asyncio
import logging
from typing import Any

from configuration import (
    SHAREPOINT_SITE_NAME, SHAREPOINT_LIST_NAME,
    HOERING_SENDT_FIELD, HOERING_AFSLUTTET_FIELD,
    HOERING_GODKENDT_STATUS, HOERING_AFVIST_STATUS,
    HOERING_ROBOTKOMMENTAR_FIELD,
)
from q_nfoa_egki import login_nfoa
from q_nfoa_egki.functionality.hearing_status import get_hearing_status
from q_sharepoint_api.functionality.sp_list_item import (
    get_sharepoint_list_item, create_update_sharepoint_list_item,
)

logger = logging.getLogger(__name__)
PARTER = {"politi": "Politiet", "politiet": "Politiet", "miljø": "Miljø",
          "byg": "Byg", "brand og redning": "Brand og redning"}


def _valg(value: Any) -> list[str]:
    if value is None or value == "":
        return []
    if not isinstance(value, list):
        raise ValueError(f"Forventede SharePoint-multivalg som liste, fik {value!r}")
    return [str(v).strip() for v in value if str(v).strip()]


def _navn(value: Any) -> str:
    text = " ".join(str(value or "").split()).casefold()
    if text not in PARTER:
        raise ValueError(f"Ukendt NFOA-høringspart: {value!r}. Ingen opdatering foretaget.")
    return PARTER[text]


def _beregn(sharepoint: dict[str, Any], parties: list[dict[str, Any]]) -> tuple[list[str], list[str]]:
    """Ren sammenligning uden eksterne kald. Returnerer (valg, nye kommentarer)."""
    sendt = _valg(sharepoint.get(HOERING_SENDT_FIELD))
    afsluttet = _valg(sharepoint.get(HOERING_AFSLUTTET_FIELD))
    sendt_keys = {_navn(v).casefold() for v in sendt}
    nye = list(afsluttet)
    kommentarer = []
    for party in parties:
        if not isinstance(party, dict):
            raise ValueError(f"Ugyldigt høringssvar: {party!r}")
        navn = _navn(party.get("name"))
        status = str(party.get("status") or "").strip().casefold()
        if navn.casefold() not in sendt_keys:
            kommentarer.append(
                f"Høring: Sagen er sendt til høring hos {navn} i NFOA, "
                f"men {navn} er ikke valgt under 'Sendt i høring hos' i SharePoint. Er det med vilje?"
            )
        if status == HOERING_AFVIST_STATUS.casefold():
            kommentarer.append(f"Høring: Høringssvaret fra {navn} er afvist i NFOA. Kontrollér høringen.")
        elif status == HOERING_GODKENDT_STATUS.casefold() and navn.casefold() in sendt_keys:
            if navn.casefold() not in {v.casefold() for v in nye}:
                nye.append(navn)
    eksisterende_kommentar = str(sharepoint.get(HOERING_ROBOTKOMMENTAR_FIELD) or "")
    kommentarer = [v for v in dict.fromkeys(kommentarer) if v not in eksisterende_kommentar]
    return nye, kommentarer


async def kontroller_hoeringssvar(*, page: Any, box: dict[str, Any], sharepoint_item_id: str) -> dict[str, Any]:
    """Åbner NFOA via cid og gemmer kun ændringer i de aftalte SharePoint-felter."""
    cid = str((box.get("nfoa") or {}).get("cid") or "").strip()
    if not cid or not cid.isdigit():
        raise ValueError("box.nfoa.cid mangler eller er ugyldig")
    current = await asyncio.to_thread(
        get_sharepoint_list_item, site_name=SHAREPOINT_SITE_NAME,
        list_name=SHAREPOINT_LIST_NAME, list_item_id=sharepoint_item_id,
    )
    # Samme page som main.py; NFOA logger ind ved behov.
    await login_nfoa(page)
    result = await get_hearing_status(page=page, case=cid)
    if not isinstance(result, dict) or not isinstance(result.get("parties"), list):
        raise RuntimeError("NFOA returnerede ikke en gyldig liste med høringsparter")
    nye, kommentarer = _beregn(current, result["parties"])
    gamle = _valg(current.get(HOERING_AFSLUTTET_FIELD))
    if nye == gamle and not kommentarer:
        logger.info("Høring cid=%s: Ingen SharePoint-ændringer", cid)
        return current
    # q-sharepoint-api kræver hele det aktuelle item ved update og håndterer
    # Robotkommentar som append via _robot_comment.
    payload = dict(current)
    if nye != gamle:
        payload[HOERING_AFSLUTTET_FIELD] = nye
    if kommentarer:
        payload["_robot_comment"] = "\n".join(kommentarer)
    saved = await asyncio.to_thread(
        create_update_sharepoint_list_item,
        site_name=SHAREPOINT_SITE_NAME,
        list_name=SHAREPOINT_LIST_NAME,
        sharepoint_data=payload,
    )
    if _valg(saved.get(HOERING_AFSLUTTET_FIELD)) != nye:
        raise RuntimeError("SharePoint gemte ikke de forventede godkendte høringsparter")
    logger.info("Høring cid=%s: godkendte=%s, kommentarer=%s", cid, nye, len(kommentarer))
    return saved
