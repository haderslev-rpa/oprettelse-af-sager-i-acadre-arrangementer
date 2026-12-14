"""Kontrol af høringssvar fra NFOA ved genoptagelse af ATS-item."""
from __future__ import annotations

import asyncio
import logging
from typing import Any

import requests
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
from q_sharepoint_api.sp_api import get_client
from q_sharepoint_api.sp_list_schema import get_list_schema

logger = logging.getLogger(__name__)

PARTER = {
    "brand & redning sønderjylland": "Brand og redning",
    "miljø og industri - intern høringspart": "Miljø",
    "plan og byg - intern høringspart": "Byg",
    "syd- og sønderjyllands politi": "Politiet",
    "brand og redning": "Brand og redning",
    "miljø": "Miljø",
    "byg": "Byg",
    "politi": "Politiet",
    "politiet": "Politiet",
}


def _navn(value: Any) -> str:
    key = " ".join(str(value or "").split()).casefold()
    if key not in PARTER:
        raise ValueError(f"Ukendt NFOA-høringspart: {value!r}. Ingen opdatering foretaget.")
    return PARTER[key]


def _valg(value: Any) -> list[str]:
    if value is None or value == "":
        return []
    if not isinstance(value, list):
        raise ValueError(f"Forventede SharePoint-multivalg som liste, fik {value!r}")
    return [str(v).strip() for v in value if str(v).strip()]


def _beregn(current: dict[str, Any], parties: list[dict[str, Any]]) -> tuple[list[str], list[str]]:
    sendt = _valg(current.get(HOERING_SENDT_FIELD))
    afsluttet = _valg(current.get(HOERING_AFSLUTTET_FIELD))
    valgte = {_navn(v).casefold() for v in sendt}
    nye = list(afsluttet)
    kommentarer = []

    for party in parties:
        if not isinstance(party, dict):
            raise ValueError(f"Ugyldigt høringssvar: {party!r}")

        navn = _navn(party.get("name"))
        status = str(party.get("status") or "").strip().casefold()

        if navn.casefold() not in valgte:
            kommentarer.append(
                f"Høring: Sagen er sendt til høring hos {navn} i NFOA, "
                f"men {navn} er ikke valgt under 'Sendt i høring hos' i SharePoint. Er det med vilje?"
            )

        if status == HOERING_AFVIST_STATUS.casefold():
            kommentarer.append(
                f"Høring: Høringssvaret fra {navn} er afvist i NFOA. Kontrollér høringen."
            )

        elif status == HOERING_GODKENDT_STATUS.casefold() and navn.casefold() in valgte:
            if navn.casefold() not in {v.casefold() for v in nye}:
                nye.append(navn)

    eksisterende = str(current.get(HOERING_ROBOTKOMMENTAR_FIELD) or "")
    kommentarer = [c for c in dict.fromkeys(kommentarer) if c not in eksisterende]

    return nye, kommentarer


def _gem_multivalg(item_id: str | int, valg: list[str]) -> None:
    """Opdatér kun multivalgsfeltet direkte med Graph-typen."""

    client = get_client()
    site_id = client.get_site_id(SHAREPOINT_SITE_NAME)
    list_id = client.get_list_id(site_id, SHAREPOINT_LIST_NAME)
    schema = get_list_schema(SHAREPOINT_SITE_NAME, SHAREPOINT_LIST_NAME)
    api_name = schema[HOERING_AFSLUTTET_FIELD]["api_name"]

    payload = {
        f"{api_name}@odata.type": "Collection(Edm.String)",
        api_name: valg,
    }

    try:
        client.update_list_item(site_id, list_id, item_id, payload)

    except requests.HTTPError as error:
        logger.error(
            "SharePoint multivalg HTTP %s: %s",
            error.response.status_code,
            error.response.text,
        )
        raise


def _tilfoej_robotkommentar(item_id: str | int, kommentarer: list[str]) -> None:
    """Brug bibliotekets eksisterende append-logik, uden at sende hele itemet."""

    create_update_sharepoint_list_item(
        site_name=SHAREPOINT_SITE_NAME,
        list_name=SHAREPOINT_LIST_NAME,
        sharepoint_data={
            "id": item_id,
            HOERING_ROBOTKOMMENTAR_FIELD: "",
            "_robot_comment": "\n".join(kommentarer),
        },
    )


async def kontroller_hoeringssvar(
    *,
    page: Any,
    box: dict[str, Any],
    sharepoint_item_id: str | int,
) -> dict[str, Any]:

    cid = str((box.get("nfoa") or {}).get("cid") or "").strip()

    if not cid or not cid.isdigit():
        raise ValueError("box.nfoa.cid mangler eller er ugyldig")

    current = await asyncio.to_thread(
        get_sharepoint_list_item,
        site_name=SHAREPOINT_SITE_NAME,
        list_name=SHAREPOINT_LIST_NAME,
        list_item_id=sharepoint_item_id,
    )

    await login_nfoa(page)

    result = await get_hearing_status(
        page=page,
        case=cid,
    )

    if not isinstance(result, dict) or not isinstance(result.get("parties"), list):
        raise RuntimeError("NFOA returnerede ikke en gyldig liste med høringsparter")

    nye, kommentarer = _beregn(current, result["parties"])
    gamle = _valg(current.get(HOERING_AFSLUTTET_FIELD))

    if nye != gamle:
        await asyncio.to_thread(
            _gem_multivalg,
            sharepoint_item_id,
            nye,
        )

    if kommentarer:
        await asyncio.to_thread(
            _tilfoej_robotkommentar,
            sharepoint_item_id,
            kommentarer,
        )

    if nye == gamle and not kommentarer:
        logger.info("Høring cid=%s: Ingen ændringer", cid)
        return current

    saved = await asyncio.to_thread(
        get_sharepoint_list_item,
        site_name=SHAREPOINT_SITE_NAME,
        list_name=SHAREPOINT_LIST_NAME,
        list_item_id=sharepoint_item_id,
    )

    if _valg(saved.get(HOERING_AFSLUTTET_FIELD)) != nye:
        raise RuntimeError("SharePoint gemte ikke de forventede høringsparter")

    logger.info(
        "Høring cid=%s: afsluttet=%s, nye kommentarer=%s",
        cid,
        nye,
        len(kommentarer),
    )

    return saved