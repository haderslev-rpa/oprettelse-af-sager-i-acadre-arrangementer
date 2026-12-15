"""Producer-del til Acadre-arrangementssager.

For hver ny NFOA-sag udføres hele flowet, før næste sag behandles:

1. Find cid og URL i NFOA.
2. Hent alle sagsoplysninger og bilag i memory.
3. Opret SharePoint-rækken med de stabile CREATE-felter.
4. PATCH Arrangement, Plads booket? og Afventer ansøger?.
5. Vedhæft alle NFOA-filer på SharePoint-rækken.
6. Hent den friske SharePoint-række.
7. Gem kompakte NFOA-, SharePoint- og Acadre-data i ATS Box.
8. Opret work item i Automation Server.

Outlook indgår ikke i producer-delen.
"""

from __future__ import annotations

import logging
import re
from pathlib import Path
from datetime import datetime, timedelta, timezone
from functools import lru_cache
from typing import Any
from zoneinfo import ZoneInfo

from automation_server_client import WorkItemStatus, Workqueue
from playwright.async_api import Page

from configuration import (
    NFOA_DEDUPLICATION_ENABLED,
    SHAREPOINT_LIST_NAME,
    SHAREPOINT_SITE_NAME,
    UDELADTE_SHAREPOINT_BILAG,
)
from q_haderslev_vbo.automation_server.ats_update_item_data import (
    update_item_data,
)
from q_nfoa_egki import get_new_case_urls, login_nfoa
from q_nfoa_egki.functionality.case_data import (
    ATTACHMENT_LINK_SELECTOR,
    BILAG_PANEL_SELECTOR,
    NfoaAttachment,
    _guess_content_type,
    _open_attachments_tab,
    _safe_file_name,
    get_case_data,
)
from q_sharepoint_api.functionality.sp_list_attachments import (
    add_attachment_to_item,
    get_attachments_for_item,
)
from q_sharepoint_api.functionality.sp_list_items import get_list_items
from q_sharepoint_api.functionality.sp_list_item import (
    create_update_sharepoint_list_item,
    get_sharepoint_list_item,
)
from q_sharepoint_api.sp_api import get_client
from q_sharepoint_api.sp_list_schema import get_list_schema

logger = logging.getLogger(__name__)

DUPLICATE_STATUSES = (
    WorkItemStatus.NEW,
    WorkItemStatus.IN_PROGRESS,
    WorkItemStatus.COMPLETED,
    WorkItemStatus.FAILED,
    WorkItemStatus.PENDING_USER_ACTION,
)

FAST_ANSOEGNINGSNAVN = (
    "Ansøgning om tilladelse til offentligt arrangement"
)

VEJAREAL_QUESTION = (
    "Er der behov for at råde over "
    "kørebane/fortov/cykelsti/vejrabat "
    "eller behov for afspærring"
)
PRIVAT_AREAL_QUESTION = "Vil der blive anvendt et privat ejet areal"
GRUNDEJER_GODKENDELSE_QUESTION = (
    "Skriftlig godkendelse fra grundejer skal "
    "vedhæftes eller eftersendes til kommunen"
)


def _normaliser_tekst(value: Any) -> str:
    """Returnerer en værdi som trimmet tekst."""
    return " ".join(str(value or "").split()).strip()


def _valider_cid(value: Any) -> str:
    """Validerer og returnerer et NFOA-cid som tekst."""
    cid = _normaliser_tekst(value)
    if not cid:
        raise ValueError("cid må ikke være tom.")
    if not cid.isdigit():
        raise ValueError(f"cid må kun indeholde cifre. Modtog: {cid!r}.")
    return cid


def _build_item_reference(cid: str) -> str:
    """Bygger den stabile ATS-reference for en NFOA-sag."""
    return f"NFOA - {_valider_cid(cid)}"


def _item_findes_i_koe(workqueue: Workqueue, reference: str) -> bool:
    """Kontrollerer referencen i alle relevante ATS-statusser."""
    if not NFOA_DEDUPLICATION_ENABLED:
        return False

    for status in DUPLICATE_STATUSES:
        if workqueue.get_item_by_reference(
            reference=reference,
            status=status,
        ):
            return True

    return False


def _find_existing_ats_items(workqueue: Workqueue, reference: str) -> list[Any]:
    """Hent eksisterende ATS-items i alle statusser uden at ændre dem."""
    found: list[Any] = []
    seen: set[str] = set()
    for status in DUPLICATE_STATUSES:
        result = workqueue.get_item_by_reference(reference=reference, status=status)
        candidates = result if isinstance(result, list) else ([result] if result else [])
        for item in candidates:
            key = str(getattr(item, "id", "") or id(item))
            if key not in seen:
                seen.add(key)
                found.append(item)
    return found


def _existing_sharepoint_id_from_ats(items: list[Any]) -> str | None:
    """Udled entydigt SharePoint-id fra eksisterende ATS Box-data."""
    ids: set[str] = set()
    for item in items:
        data = getattr(item, "data", None)
        if not isinstance(data, dict):
            raise RuntimeError("Eksisterende ATS-item har ugyldige data.")
        box = data.get("box", {})
        if not isinstance(box, dict):
            raise RuntimeError("Eksisterende ATS-item mangler gyldig box.")
        sp = box.get("sharepoint", {})
        if isinstance(sp, dict):
            value = _normaliser_tekst(sp.get("id"))
            if value:
                ids.add(value)
    if len(ids) > 1:
        raise RuntimeError(f"ATS peger på flere SharePoint-id'er: {sorted(ids)}")
    return next(iter(ids)) if ids else None


def _find_value(value: Any, field_names: tuple[str, ...]) -> Any:
    """Finder rekursivt første ikke-tomme værdi med et af feltnavnene."""
    wanted = {
        _normaliser_tekst(field_name).casefold()
        for field_name in field_names
    }

    if isinstance(value, dict):
        label = _normaliser_tekst(value.get("label")).casefold()
        field_value = value.get("value")
        if label in wanted and field_value not in (None, "", [], {}):
            return field_value

        for key, child_value in value.items():
            if _normaliser_tekst(key).casefold() in wanted:
                if child_value not in (None, "", [], {}):
                    return child_value

        rows = value.get("rows")
        if isinstance(rows, list):
            for row in rows:
                if not isinstance(row, list) or len(row) < 2:
                    continue
                row_label = _normaliser_tekst(row[0]).casefold()
                row_value = row[1]
                if row_label in wanted and row_value not in (
                    None,
                    "",
                    [],
                    {},
                    "-",
                    "--",
                    "---",
                ):
                    return row_value

        for child_value in value.values():
            result = _find_value(child_value, field_names)
            if result not in (None, "", [], {}):
                return result

    elif isinstance(value, list):
        for child_value in value:
            result = _find_value(child_value, field_names)
            if result not in (None, "", [], {}):
                return result

    return None


def _find_section(value: Any, headings: tuple[str, ...]) -> Any:
    """Finder første NFOA-sektion med en af overskrifterne."""
    wanted = {
        _normaliser_tekst(heading).casefold()
        for heading in headings
    }

    if isinstance(value, dict):
        heading = _normaliser_tekst(value.get("heading")).casefold()
        if heading in wanted:
            return value

        for key, child_value in value.items():
            if _normaliser_tekst(key).casefold() in wanted:
                return child_value

        for child_value in value.values():
            result = _find_section(child_value, headings)
            if result is not None:
                return result

    elif isinstance(value, list):
        for child_value in value:
            result = _find_section(child_value, headings)
            if result is not None:
                return result

    return None


def _section_text(
    nfoa_data: dict[str, Any],
    section_names: tuple[str, ...],
    *field_names: str,
) -> str:
    """Finder en feltværdi i en bestemt NFOA-sektion."""
    section = _find_section(nfoa_data, section_names)
    if section is None:
        return ""
    return _normaliser_tekst(
        _find_value(section, tuple(field_names))
    )


def _nfoa_text(nfoa_data: dict[str, Any], *field_names: str) -> str:
    """Finder en NFOA-værdi og returnerer den som tekst."""
    return _normaliser_tekst(
        _find_value(nfoa_data, tuple(field_names))
    )


def _er_manglende_nfoa_vaerdi(value: Any) -> bool:
    """Returnerer True for tomme værdier og NFOA-placeholders."""
    return _normaliser_tekst(value).casefold() in {
        "",
        "-",
        "--",
        "---",
        "ikke oplyst",
        "ikke angivet",
    }


def _parse_nfoa_datetime(value: Any) -> str:
    """Konverterer dansk NFOA-dato til UTC-format."""
    text = _normaliser_tekst(value)
    if _er_manglende_nfoa_vaerdi(text):
        return ""

    normalized = re.sub(
        r"\s+kl\.?\s+",
        " ",
        text,
        flags=re.IGNORECASE,
    )

    formats = (
        "%d-%m-%Y %H:%M",
        "%d-%m-%Y %H:%M:%S",
        "%d.%m.%Y %H:%M",
        "%d.%m.%Y %H:%M:%S",
        "%d/%m/%Y %H:%M",
        "%d/%m/%Y %H:%M:%S",
        "%d-%m-%Y",
        "%d.%m.%Y",
        "%d/%m/%Y",
        "%Y-%m-%dT%H:%M:%S%z",
        "%Y-%m-%dT%H:%M:%SZ",
        "%Y-%m-%dT%H:%M:%S",
        "%Y-%m-%dT%H:%M",
        "%Y-%m-%d",
    )

    parsed: datetime | None = None
    for date_format in formats:
        try:
            parsed = datetime.strptime(normalized, date_format)
            break
        except ValueError:
            continue

    if parsed is None:
        raise ValueError(
            "NFOA-datoen kunne ikke fortolkes. "
            f"Værdi: {text!r}."
        )

    if parsed.tzinfo is None:
        parsed = parsed.replace(
            tzinfo=ZoneInfo("Europe/Copenhagen")
        )

    return (
        parsed.astimezone(timezone.utc)
        .replace(microsecond=0)
        .isoformat()
        .replace("+00:00", "Z")
    )


def _parse_iso_datetime(value: Any, field_name: str) -> datetime:
    """Fortolker UTC/ISO-værdi og returnerer datetime med tidszone."""
    text = _normaliser_tekst(value)
    if not text:
        raise ValueError(f"{field_name} mangler.")

    if text.endswith("Z"):
        text = f"{text[:-1]}+00:00"

    try:
        parsed = datetime.fromisoformat(text)
    except ValueError as error:
        raise ValueError(
            f"{field_name} kunne ikke fortolkes: {value!r}."
        ) from error

    if parsed.tzinfo is None:
        parsed = parsed.replace(tzinfo=timezone.utc)

    return parsed


def _datetime_to_sharepoint(value: datetime) -> str:
    """Konverterer datetime til UTC-format til SharePoint."""
    if value.tzinfo is None:
        value = value.replace(
            tzinfo=ZoneInfo("Europe/Copenhagen")
        )

    return (
        value.astimezone(timezone.utc)
        .replace(microsecond=0)
        .isoformat()
        .replace("+00:00", "Z")
    )


def _build_arrangement_adresse(
    vejnavn_og_nummer: str,
    postnummer_og_by: str,
) -> str:
    """Sammensætter adressen uden placeholders."""
    dele = [
        _normaliser_tekst(value)
        for value in (
            vejnavn_og_nummer,
            postnummer_og_by,
        )
        if not _er_manglende_nfoa_vaerdi(value)
    ]
    return ", ".join(dele)


def _find_ansogt_dato(value: Any) -> str:
    """Finder datoen ved historikværdien 'Ansøgning modtaget'."""
    if isinstance(value, dict):
        row_value = _normaliser_tekst(value.get("value"))
        row_label = _normaliser_tekst(value.get("label"))

        if (
            "ansøgning modtaget" in row_value.casefold()
            and row_label
        ):
            return _parse_nfoa_datetime(row_label)

        rows = value.get("rows")
        if isinstance(rows, list):
            for row in rows:
                if not isinstance(row, list) or len(row) < 2:
                    continue
                row_dato = _normaliser_tekst(row[0])
                row_indhold = _normaliser_tekst(row[1])
                if (
                    "ansøgning modtaget" in row_indhold.casefold()
                    and row_dato
                ):
                    return _parse_nfoa_datetime(row_dato)

        for child_value in value.values():
            result = _find_ansogt_dato(child_value)
            if result:
                return result

    elif isinstance(value, list):
        for child_value in value:
            result = _find_ansogt_dato(child_value)
            if result:
                return result

    return ""


def _find_question_answer(value: Any, question_text: str) -> str:
    """Finder svaret til et præcist question/answer-element."""
    wanted_question = _normaliser_tekst(question_text).casefold()

    if isinstance(value, dict):
        actual_question = _normaliser_tekst(
            value.get("question")
        ).casefold()

        if actual_question == wanted_question:
            return _normaliser_tekst(value.get("answer"))

        for child_value in value.values():
            result = _find_question_answer(
                child_value,
                question_text,
            )
            if result:
                return result

    elif isinstance(value, list):
        for child_value in value:
            result = _find_question_answer(
                child_value,
                question_text,
            )
            if result:
                return result

    return ""


def _er_ja(value: Any) -> bool:
    """Returnerer True, når værdien er Ja."""
    return _normaliser_tekst(value).casefold() == "ja"


# ============================================================
# START: _find_pladsbooking
# ============================================================


def _find_pladsbooking(
    nfoa_data: dict[str, Any],
) -> list[str]:
    """
    Udleder værdier til SharePoint-feltet:

        Plads booket?

    Der findes kun to gyldige værdier:

        Privat areal
        Vejareal

    Begge værdier kan være valgt samtidig.

    Privat areal:
        Sættes når NFOA-spørgsmålet:

            Vil der blive anvendt et privat ejet areal

        har svaret:

            Ja

    Vejareal:
        Sættes når mindst én af følgende betingelser
        er opfyldt:

        - Arrangementets art er motionsløb.
        - Arrangementets art er cykelløb.
        - Arrangementets art er optog.
        - Arrangementets art er demonstration.
        - Arrangementets art er vejfest.
        - Der ønskes brug af kørebane.
        - Der ønskes brug af fortov.
        - Der ønskes brug af cykelsti.
        - Der ønskes brug af vejrabat.
        - Der er behov for afspærring.
        - Der er behov for skilte, plakater eller banner.

    De kommunale stadepladser giver IKKE en særskilt
    SharePoint-værdi.

    Returnerer:
        Liste med 0, 1 eller 2 værdier.
    """

    plads_booket: list[str] = []

    privat_areal_svar = _find_question_answer(
        nfoa_data,
        "Vil der blive anvendt et privat ejet areal",
    )

    if _er_ja(privat_areal_svar):
        plads_booket.append("Privat areal")

    vejareal = False
    vejareal_svar = _find_question_answer(
        nfoa_data,
        (
            "Er der behov for at råde over "
            "kørebane/fortov/cykelsti/vejrabat "
            "eller behov for afspærring"
        ),
    )
    if _er_ja(vejareal_svar):
        vejareal = True

    skilte_svar = _find_question_answer(
        nfoa_data,
        "Er der behov for at oprette skilte, plakater eller banner",
    )
    if _er_ja(skilte_svar):
        vejareal = True

    vejareal_spoergsmaal = (
        "Fortov",
        "Cykelsti",
        "Kørebane",
        "Vejrabat",
        "Skønner du, at der er behov for afspærring?",
    )

    for spoergsmaal in vejareal_spoergsmaal:
        svar = _find_question_answer(nfoa_data, spoergsmaal)
        if _er_ja(svar):
            vejareal = True
            break

    arrangement_art = _section_text(
        nfoa_data,
        ("Arrangementet", "Oplysninger om arrangementet"),
        "Art",
    )
    normaliseret_art = _normaliser_tekst(arrangement_art).casefold()
    vejareal_arter = (
        "motionsløb",
        "motionsloeb",
        "cykelløb",
        "cykelloeb",
        "optog",
        "demonstration",
        "vejfest",
        "vejfester",
    )
    if any(art in normaliseret_art for art in vejareal_arter):
        vejareal = True

    if vejareal:
        plads_booket.append("Vej areal")

    return list(dict.fromkeys(plads_booket))


# ============================================================
# SLUT: _find_pladsbooking
# ============================================================


def _find_afventer_ansoger(nfoa_data: dict[str, Any]) -> str:
    """Returnerer Ja, når privat grundejergodkendelse eftersendes."""
    privat_areal = _er_ja(
        _find_question_answer(
            nfoa_data,
            PRIVAT_AREAL_QUESTION,
        )
    )
    godkendelse = _find_question_answer(
        nfoa_data,
        GRUNDEJER_GODKENDELSE_QUESTION,
    )

    if privat_areal and "eftersendes" in godkendelse.casefold():
        return "Ja"

    return "Nej"


def _beregn_forfaldsdato(arrangement_startdato: str) -> str:
    """Beregner forfaldsdato som startdato minus 21 dage."""
    if not arrangement_startdato:
        return ""

    startdato = _parse_iso_datetime(
        arrangement_startdato,
        "Arrangement startdato",
    )
    return _datetime_to_sharepoint(
        startdato - timedelta(days=21)
    )


@lru_cache(maxsize=1)
def _sharepoint_schema() -> dict[str, Any]:
    """Henter og cacher SharePoint-listens feltskema."""
    schema = get_list_schema(
        SHAREPOINT_SITE_NAME,
        SHAREPOINT_LIST_NAME,
    )
    if not isinstance(schema, dict):
        raise TypeError(
            "get_list_schema() returnerede ikke en dictionary."
        )
    return schema


def _find_sharepoint_field(*candidate_names: str) -> str:
    """Returnerer første eksisterende UI-feltnavn fra SharePoint."""
    schema = _sharepoint_schema()
    by_casefold = {
        _normaliser_tekst(field_name).casefold(): field_name
        for field_name in schema
    }

    for candidate_name in candidate_names:
        match = by_casefold.get(
            _normaliser_tekst(candidate_name).casefold()
        )
        if match:
            return match

    return ""


def _build_sharepoint_data(
    nfoa_data: dict[str, Any],
) -> tuple[dict[str, Any], str, list[str], str]:
    """
    Bygger CREATE-payload og returnerer PATCH-værdier separat.

    Deltagerantal fra NFOA skrives til SharePoints
    Bemærkningsfelt.

    SharePoint UI-felt:
        Bemærkningsfelt

    Internt SharePoint-felt:
        Bem_x00e6_rkningsfelt
    """

    # ========================================================
    # ARRANGEMENT NAVN
    # ========================================================

    arrangement_navn = _section_text(
        nfoa_data,
        (
            "Arrangementet",
            "Oplysninger om arrangementet",
        ),
        "Navn",
        "Arrangement navn",
    ) or _nfoa_text(
        nfoa_data,
        "Arrangement navn",
        "arrangement_navn",
        "arrangementNavn",
    )

    # ========================================================
    # TIDSRUM
    # ========================================================

    fra_dato = _section_text(
        nfoa_data,
        ("Tidsrum",),
        "Fra dato (inkl. opstilling)",
        "Fra dato",
    )

    til_dato = _section_text(
        nfoa_data,
        ("Tidsrum",),
        "Til dato (inkl. nedtagning)",
        "Til dato",
    )

    # ========================================================
    # PLACERING
    # ========================================================

    vejnavn_og_nummer = _section_text(
        nfoa_data,
        ("Placering",),
        "Vejnavn og nummer",
        "Adresse",
    )

    postnummer_og_by = _section_text(
        nfoa_data,
        ("Placering",),
        "Postnummer og by",
        "Postnr. og by",
    )

    arrangement_adresse = _build_arrangement_adresse(
        vejnavn_og_nummer,
        postnummer_og_by,
    )

    # ========================================================
    # DATOER
    # ========================================================

    arrangement_startdato = (
        _parse_nfoa_datetime(
            fra_dato
        )
        if fra_dato
        else ""
    )

    arrangement_slutdato = (
        _parse_nfoa_datetime(
            til_dato
        )
        if til_dato
        else ""
    )

    forfaldsdato = _beregn_forfaldsdato(
        arrangement_startdato
    )

    ansogt_dato = _find_ansogt_dato(
        nfoa_data
    )

    # ========================================================
    # DELTAGER ANTAL
    # ========================================================
    #
    # NFOA:
    #
    #     Åbningstider og deltagerantal
    #         Deltagerantal = 1000
    #
    # SharePoint:
    #
    #     Bemærkningsfelt = "1000"
    #
    # ========================================================

    deltager_antal = _section_text(
        nfoa_data,
        (
            "Åbningstider og deltagerantal",
        ),
        "Deltagerantal",
    )

    # ========================================================
    # PLADS BOOKET / AFVENTER ANSØGER
    # ========================================================

    plads_booket = _find_pladsbooking(
        nfoa_data
    )

    afventer_ansoger = _find_afventer_ansoger(
        nfoa_data
    )

    # ========================================================
    # SHAREPOINT CREATE-PAYLOAD
    # ========================================================

    cid = _valider_cid(
        nfoa_data.get(
            "cid"
        )
    )

    sharepoint_data: dict[str, Any] = {
        "Title": (
            _build_item_reference(
                cid
            )
        ),

        "Ansøgningsnavn": (
            FAST_ANSOEGNINGSNAVN
        ),

        "Lav tilladelse?": "Nej",

        "Opkrævning": "Nej",

        "Godkendt og sendt?": "Nej",
    }

    # ========================================================
    # ADRESSE
    # ========================================================

    if arrangement_adresse:
        sharepoint_data[
            "Arrangement adresse"
        ] = arrangement_adresse

    # ========================================================
    # STARTDATO
    # ========================================================

    if arrangement_startdato:
        sharepoint_data[
            "Arrangement startdato"
        ] = arrangement_startdato

    # ========================================================
    # SLUTDATO
    # ========================================================

    if arrangement_slutdato:

        slutdato_field = _find_sharepoint_field(
            "Arrangement slutdato",
            "Arrangement sluttidspunkt",
            "Arrangement slut tidspunkt",
            "Slutdato",
        )

        if slutdato_field:

            sharepoint_data[
                slutdato_field
            ] = arrangement_slutdato

        else:

            logger.warning(
                "Til dato blev fundet i NFOA (%s), "
                "men SharePoint-listen har ikke et "
                "kendt slutdato-felt. Værdien "
                "gemmes i ATS Box.",
                arrangement_slutdato,
            )

    # ========================================================
    # FORFALDSDATO
    # ========================================================

    if forfaldsdato:
        sharepoint_data[
            "Forfaldsdato"
        ] = forfaldsdato

    # ========================================================
    # ANSØGT DATO
    # ========================================================

    if ansogt_dato:
        sharepoint_data[
            "Ansøgt dato"
        ] = ansogt_dato

    # ========================================================
    # BEMÆRKNINGSFELT = DELTAGERANTAL
    # ========================================================
    #
    # q-sharepoint-api mapper UI-navnet:
    #
    #     Bemærkningsfelt
    #
    # til SharePoints interne felt:
    #
    #     Bem_x00e6_rkningsfelt
    #
    # Værdien sendes kun, når NFOA faktisk har returneret
    # et deltagerantal.
    #
    # ========================================================

    if deltager_antal:

        sharepoint_data[
            "Bemærkningsfelt"
        ] = deltager_antal

    # ========================================================
    # LOGGING
    # ========================================================

    logger.info(
        "SharePoint-felter udledt fra NFOA. "
        "Ansøgningsnavn=%r | "
        "Arrangement=%r | "
        "Start=%r | "
        "Slut=%r | "
        "Forfald=%r | "
        "Ansøgt=%r | "
        "Adresse=%r | "
        "Deltager antal=%r | "
        "Plads booket=%r | "
        "Afventer ansøger=%r",
        FAST_ANSOEGNINGSNAVN,
        arrangement_navn,
        arrangement_startdato,
        arrangement_slutdato,
        forfaldsdato,
        ansogt_dato,
        arrangement_adresse,
        deltager_antal,
        plads_booket,
        afventer_ansoger,
    )

    return (
        sharepoint_data,
        arrangement_navn,
        plads_booket,
        afventer_ansoger,
    )

def _patch_sharepoint_field(
    *,
    client: Any,
    site_id: str,
    list_id: str,
    item_id: int | str,
    ui_field_name: str,
    api_field_name: str,
    payload: dict[str, Any],
    log_value: Any,
) -> None:
    """PATCH'er ét SharePoint-felt med tydelig logging."""
    logger.info(
        "PATCH'er SharePoint-felt enkeltvis. "
        "SharePoint-id=%s | UI-felt=%r | API-felt=%r | værdi=%r",
        item_id,
        ui_field_name,
        api_field_name,
        log_value,
    )

    try:
        client.update_list_item(
            site_id,
            list_id,
            str(item_id),
            payload,
        )
    except Exception as error:
        logger.error(
            "SharePoint PATCH fejlede. "
            "SharePoint-id=%s | UI-felt=%r | API-felt=%r | "
            "værdi=%r | fejl=%s",
            item_id,
            ui_field_name,
            api_field_name,
            log_value,
            error,
        )
        raise

    logger.info(
        "SharePoint PATCH lykkedes. SharePoint-id=%s | %s=%r",
        item_id,
        ui_field_name,
        log_value,
    )


def _opdater_sharepoint_felter_direkte(
    item_id: int | str,
    *,
    arrangement_navn: str,
    plads_booket: list[str],
    afventer_ansoger: str,
) -> None:
    """PATCH'er Arrangement og choicefelter efter CREATE."""
    arrangement_navn = _normaliser_tekst(arrangement_navn)
    afventer_ansoger = _normaliser_tekst(afventer_ansoger)
    plads_booket = [
        _normaliser_tekst(value)
        for value in plads_booket
        if _normaliser_tekst(value)
    ]

    client = get_client()
    site_id = client.get_site_id(SHAREPOINT_SITE_NAME)
    list_id = client.get_list_id(
        site_id,
        SHAREPOINT_LIST_NAME,
    )

    if arrangement_navn:
        _patch_sharepoint_field(
            client=client,
            site_id=site_id,
            list_id=list_id,
            item_id=item_id,
            ui_field_name="Arrangement navn",
            api_field_name="Arrangement",
            payload={"Arrangement": arrangement_navn},
            log_value=arrangement_navn,
        )

    if plads_booket:
        _patch_sharepoint_field(
            client=client,
            site_id=site_id,
            list_id=list_id,
            item_id=item_id,
            ui_field_name="Plads booket?",
            api_field_name="Pladsbooket_x003f_",
            payload={
                "Pladsbooket_x003f_@odata.type": (
                    "Collection(Edm.String)"
                ),
                "Pladsbooket_x003f_": plads_booket,
            },
            log_value=plads_booket,
        )

    if afventer_ansoger:
        _patch_sharepoint_field(
            client=client,
            site_id=site_id,
            list_id=list_id,
            item_id=item_id,
            ui_field_name="Afventer ansøger?",
            api_field_name="Afventerans_x00f8_ger_x003f_",
            payload={
                "Afventerans_x00f8_ger_x003f_": (
                    afventer_ansoger
                ),
            },
            log_value=afventer_ansoger,
        )


def _opret_sharepoint_raekke(
    nfoa_data: dict[str, Any],
) -> dict[str, Any]:
    """Opretter SharePoint-rækken og PATCH'er problemfelterne."""
    (
        sharepoint_data,
        arrangement_navn,
        plads_booket,
        afventer_ansoger,
    ) = _build_sharepoint_data(nfoa_data)

    logger.info(
        "Opretter SharePoint-række med verificerede CREATE-felter."
    )
    created_item = create_update_sharepoint_list_item(
        site_name=SHAREPOINT_SITE_NAME,
        list_name=SHAREPOINT_LIST_NAME,
        sharepoint_data=sharepoint_data,
    )

    if not isinstance(created_item, dict):
        raise TypeError(
            "SharePoint CREATE returnerede ikke en dictionary."
        )

    item_id = created_item.get("id") or created_item.get("ID")
    if not item_id:
        raise RuntimeError(
            "Den oprettede SharePoint-række mangler id."
        )

    logger.info(
        "SharePoint CREATE gennemført. SharePoint-id=%s",
        item_id,
    )

    # q-sharepoint-api's normale schema ignorerer Title.
    # Skriv derfor den stabile reference direkte efter CREATE.
    cid = _valider_cid(nfoa_data.get("cid"))
    client = get_client()
    site_id = client.get_site_id(SHAREPOINT_SITE_NAME)
    list_id = client.get_list_id(site_id, SHAREPOINT_LIST_NAME)
    client.update_list_item(
        site_id, list_id, str(item_id),
        {"Title": _build_item_reference(cid)},
    )

    _opdater_sharepoint_felter_direkte(
        item_id=item_id,
        arrangement_navn=arrangement_navn,
        plads_booket=plads_booket,
        afventer_ansoger=afventer_ansoger,
    )

    fresh_item = get_sharepoint_list_item(
        site_name=SHAREPOINT_SITE_NAME,
        list_name=SHAREPOINT_LIST_NAME,
        list_item_id=item_id,
    )

    if not isinstance(fresh_item, dict):
        raise TypeError(
            "SharePoint GET returnerede ikke en dictionary."
        )

    return fresh_item


def _find_sharepoint_arrangement(arrangement_navn: str, reference: str) -> dict[str, Any] | None:
    """Find eksisterende arrangement ved eksakt normaliseret navnematch."""
    navn = _normaliser_tekst(arrangement_navn).casefold()
    if not navn:
        raise ValueError("Arrangementets navn mangler.")
    result = get_list_items(
        site_name=SHAREPOINT_SITE_NAME,
        list_name=SHAREPOINT_LIST_NAME,
        include_raw=False,
    )
    if not isinstance(result, dict) or not isinstance(result.get("items"), list):
        raise RuntimeError("SharePoint returnerede ingen gyldig liste.")
    for row in result["items"]:
        if not isinstance(row, dict):
            raise RuntimeError("Ugyldig SharePoint-raekke.")
        if _normaliser_tekst(row.get("Title")).casefold() == reference.casefold():
            continue
        if any(_normaliser_tekst(row.get(key)).casefold() == navn
               for key in ("Arrangement navn", "Arrangement")):
            return row
    return None


def _find_sharepoint_row_by_reference(reference: str) -> dict[str, Any] | None:
    """Find præcis én SharePoint-række via Title."""
    result = get_list_items(
        site_name=SHAREPOINT_SITE_NAME,
        list_name=SHAREPOINT_LIST_NAME,
        include_raw=False,
    )
    matches = [
        row for row in result.get("items", [])
        if _normaliser_tekst(row.get("Title")).casefold() == reference.casefold()
    ]
    if len(matches) > 1:
        raise RuntimeError(f"Flere SharePoint-rækker har Title={reference!r}.")
    return matches[0] if matches else None


def _bilagsnavn_til_sammenligning(value: Any) -> str:
    """Fjern kun NFOA's gentagne visningsnavn: 'fil.pdf (fil.pdf)'."""
    name = _normaliser_tekst(value)
    match = re.fullmatch(r"(.+) \(\1\)", name, flags=re.IGNORECASE)
    if match:
        name = match.group(1)
    return name.casefold()


def _udeladt_bilag(file_name: str) -> bool:
    """Spring kun de eksplicit fravalgte NFOA-bilag over."""
    return _bilagsnavn_til_sammenligning(file_name) in {
        _bilagsnavn_til_sammenligning(name) for name in UDELADTE_SHAREPOINT_BILAG
    }


def _sharepoint_attachment_names(item_id: int | str) -> set[str]:
    attachments = get_attachments_for_item(
        site_name=SHAREPOINT_SITE_NAME,
        list_name=SHAREPOINT_LIST_NAME,
        item_id=item_id,
        include_file_bytes=False,
    )
    return {
        _bilagsnavn_til_sammenligning(value.get("file_name"))
        for value in attachments
        if _normaliser_tekst(value.get("file_name"))
    }


async def _download_missing_nfoa_attachments(
    *,
    page: Page,
    all_attachments: list[Any],
    missing_names: set[str],
) -> list[NfoaAttachment]:
    """Download kun manglende bilag, men brug deres oprindelige NFOA-indeks."""
    downloaded: list[NfoaAttachment] = []
    try:
        for original_index, attachment in enumerate(all_attachments):
            normalized_name = _bilagsnavn_til_sammenligning(attachment.file_name)
            if _udeladt_bilag(attachment.file_name):
                continue
            if normalized_name not in missing_names:
                continue
            await _open_attachments_tab(page)
            links = page.locator(BILAG_PANEL_SELECTOR).locator(
                ATTACHMENT_LINK_SELECTOR
            )
            if original_index >= await links.count():
                raise RuntimeError(
                    f"NFOA-bilagslink mangler for {attachment.file_name!r}."
                )
            link = links.nth(original_index)
            async with page.expect_download() as download_info:
                await link.click()
            download = await download_info.value
            failure = await download.failure()
            if failure:
                raise RuntimeError(
                    f"Download fejlede for {attachment.file_name!r}: {failure}"
                )
            temporary_path = await download.path()
            if not temporary_path:
                raise RuntimeError(
                    f"NFOA returnerede ingen filsti for {attachment.file_name!r}."
                )
            content = Path(temporary_path).read_bytes()
            if not content:
                raise RuntimeError(
                    f"NFOA-bilaget {attachment.file_name!r} var tomt."
                )
            file_name = _safe_file_name(
                download.suggested_filename, attachment.file_name
            )
            downloaded.append(
                NfoaAttachment(
                    name=attachment.name,
                    file_name=file_name,
                    attachment_type=attachment.attachment_type,
                    created_date=attachment.created_date,
                    created_by=attachment.created_by,
                    content_type=_guess_content_type(file_name),
                    content=content,
                )
            )
        return downloaded
    except Exception:
        for attachment in downloaded:
            attachment.clear_content()
        raise


def _upload_nfoa_attachments_to_sharepoint(
    *,
    sharepoint_item_id: int | str,
    attachments: list[Any],
) -> list[dict[str, Any]]:
    """Uploader alle NFOA-bilag direkte fra memory til SharePoint."""
    uploaded_files: list[dict[str, Any]] = []

    logger.info(
        "Uploader %s NFOA-bilag til SharePoint-id=%s.",
        len(attachments),
        sharepoint_item_id,
    )

    for attachment_number, attachment in enumerate(
        attachments,
        start=1,
    ):
        file_name = _normaliser_tekst(
            getattr(attachment, "file_name", "")
        )
        if _udeladt_bilag(file_name):
            logger.info("Springer %s over: ikke et bilag til SharePoint.", file_name)
            continue
        file_content = getattr(attachment, "content", None)

        if not file_name:
            raise RuntimeError(
                "Et NFOA-bilag mangler file_name. "
                f"Bilagsnummer={attachment_number}."
            )

        if not isinstance(file_content, bytes) or not file_content:
            raise RuntimeError(
                "Et NFOA-bilag mangler binært indhold. "
                f"Fil={file_name!r}."
            )

        logger.info(
            "Uploader bilag %s/%s. SharePoint-id=%s | fil=%r | bytes=%s",
            attachment_number,
            len(attachments),
            sharepoint_item_id,
            file_name,
            len(file_content),
        )

        add_attachment_to_item(
            site_name=SHAREPOINT_SITE_NAME,
            list_name=SHAREPOINT_LIST_NAME,
            item_id=sharepoint_item_id,
            file_name=file_name,
            file_bytes=file_content,
        )

        uploaded_files.append(
            {
                "file_name": file_name,
                "content_type": _normaliser_tekst(
                    getattr(attachment, "content_type", "")
                ),
                "size": len(file_content),
                "attachment_type": _normaliser_tekst(
                    getattr(attachment, "attachment_type", "")
                ),
                "created_date": _normaliser_tekst(
                    getattr(attachment, "created_date", "")
                ),
                "created_by": _normaliser_tekst(
                    getattr(attachment, "created_by", "")
                ),
            }
        )

    return uploaded_files


def _build_acadre_bemaerkning(
    *,
    organisation: str,
    navn: str,
    adresse: str,
    telefon: str,
    email: str,
) -> str:
    """Bygger kontaktblokken til Acadre-feltet Bemærkning."""
    linjer: list[str] = []

    for value in (
        organisation,
        navn,
        adresse,
    ):
        text = _normaliser_tekst(value)
        if text and text not in linjer:
            linjer.append(text)

    telefon = _normaliser_tekst(telefon)
    email = _normaliser_tekst(email)

    if telefon:
        linjer.append(f"Telefon: {telefon}")
    if email:
        linjer.append(f"E-mail: {email}")

    return "\n".join(linjer)


def _format_acadre_datetime(value: str) -> tuple[str, str]:
    """Konverterer UTC-tidspunkt til dansk dato og klokkeslæt."""
    value = _normaliser_tekst(value)
    if not value:
        return "", ""

    parsed = _parse_iso_datetime(value, "Acadre-tidspunkt")
    dansk_tid = parsed.astimezone(
        ZoneInfo("Europe/Copenhagen")
    )

    return (
        dansk_tid.strftime("%d-%m-%Y"),
        dansk_tid.strftime("%H:%M"),
    )


def _build_acadre_data(
    *,
    nfoa_data: dict[str, Any],
    acadre_bemaerkning: str,
) -> dict[str, Any]:
    """Bygger værdierne til senere oprettelse af Acadre-sagen."""
    arrangement = nfoa_data.get("arrangement")

    if not isinstance(arrangement, dict):
        raise ValueError(
            "box.nfoa.arrangement mangler."
        )

    arrangement_navn = _normaliser_tekst(
        arrangement.get("navn")
    )
    arrangement_adresse = _normaliser_tekst(
        arrangement.get("adresse")
    )
    start = _normaliser_tekst(
        arrangement.get("start")
    )
    slut = _normaliser_tekst(
        arrangement.get("slut")
    )

    start_dato, start_tidspunkt = _format_acadre_datetime(start)
    slut_dato, slut_tidspunkt = _format_acadre_datetime(slut)

    if not arrangement_navn:
        raise ValueError("Arrangementets navn mangler.")
    if not start_dato or not start_tidspunkt:
        raise ValueError(
            "Arrangementets startdato eller starttidspunkt mangler."
        )
    if not slut_dato or not slut_tidspunkt:
        raise ValueError(
            "Arrangementets slutdato eller sluttidspunkt mangler."
        )

    titel_adresse = re.sub(r"(\b\d{4}),\s+(?=\S)", r"\1 ", arrangement_adresse)
    titel = f"Arrangement - {titel_adresse}" if titel_adresse else ""

    if start_dato == slut_dato:
        sagsindhold = (
            f"Arrangement - {arrangement_navn}"
            f" - {start_dato}"
            f" - Kl. {start_tidspunkt}"
            f" - Kl. {slut_tidspunkt}"
        )
    else:
        sagsindhold = (
            f"Arrangement - {arrangement_navn}"
            f" - {start_dato}"
            f" - Kl. {start_tidspunkt}"
            f" - {slut_dato}"
            f" - Kl. {slut_tidspunkt}"
        )

    return {
        "url": "",
        "case_id": "",
        "sagsnummer": "",
        "titel": titel,
        "bemaerkning": acadre_bemaerkning,
        "sagsindhold": sagsindhold,
    }


def _build_compact_nfoa_data(
    *,
    case_link: Any,
    case_data: Any,
) -> tuple[dict[str, Any], str]:
    """Udleder kompakte NFOA-data og færdig Acadre-bemærkning."""
    raw_nfoa_data = case_data.to_dict()

    if not isinstance(raw_nfoa_data, dict):
        raise TypeError(
            "case_data.to_dict() returnerede ikke en dictionary."
        )

    cid = _normaliser_tekst(
        getattr(case_data, "cid", "")
        or getattr(case_link, "cid", "")
    )
    url = _normaliser_tekst(
        getattr(case_data, "url", "")
        or getattr(case_link, "url", "")
    )
    if not url and cid:
        url = f"https://nfoa.egki.dk/CaseView.aspx?cid={cid}"

    sagsoplysninger = _find_section(
        raw_nfoa_data,
        ("Sagsoplysninger",),
    )
    ansoger_section = None

    if sagsoplysninger is not None:
        ansoger_section = _find_section(
            sagsoplysninger,
            ("Ansøger",),
        )
    if ansoger_section is None:
        ansoger_section = _find_section(
            raw_nfoa_data,
            ("Ansøger",),
        )

    def ansoger_value(*names: str) -> str:
        if ansoger_section is None:
            return ""
        return _normaliser_tekst(
            _find_value(ansoger_section, tuple(names))
        )

    ansoger_navn = ansoger_value("Navn", "Kontaktperson")
    ansoger_cpr = ansoger_value("CPR", "CPR-nummer")
    ansoger_cvr = ansoger_value("CVR", "CVR-nummer")
    ansoger_adresse = ansoger_value("Adresse")
    ansoger_telefon = ansoger_value("Telefonnummer", "Telefon")
    ansoger_email = ansoger_value("E-mail", "Email")
    ansoger_organisation = ansoger_value(
        "Organisation",
        "Virksomhed",
        "Forening",
        "Firmanavn",
        "Organisationsnavn",
    )

    arrangement_navn = _section_text(
        raw_nfoa_data,
        ("Arrangementet", "Oplysninger om arrangementet"),
        "Navn",
    )
    arrangement_art = _section_text(
        raw_nfoa_data,
        ("Arrangementet", "Oplysninger om arrangementet"),
        "Art",
    )
    arrangement_hjemmeside = _section_text(
        raw_nfoa_data,
        ("Arrangementet", "Oplysninger om arrangementet"),
        "Hjemmeside",
    )

    vejnavn_og_nummer = _section_text(
        raw_nfoa_data,
        ("Placering",),
        "Vejnavn og nummer",
        "Adresse",
    )
    postnummer_og_by = _section_text(
        raw_nfoa_data,
        ("Placering",),
        "Postnummer og by",
        "Postnr. og by",
    )
    beskrivelse_af_punkt = _section_text(
        raw_nfoa_data,
        ("Placering",),
        "Beskrivelse af punkt",
    )
    if _er_manglende_nfoa_vaerdi(beskrivelse_af_punkt):
        beskrivelse_af_punkt = ""

    arrangement_adresse = _build_arrangement_adresse(
        vejnavn_og_nummer,
        postnummer_og_by,
    )

    fra_dato = _section_text(
        raw_nfoa_data,
        ("Tidsrum",),
        "Fra dato (inkl. opstilling)",
        "Fra dato",
    )
    til_dato = _section_text(
        raw_nfoa_data,
        ("Tidsrum",),
        "Til dato (inkl. nedtagning)",
        "Til dato",
    )
    arrangement_start = (
        _parse_nfoa_datetime(fra_dato)
        if fra_dato
        else ""
    )
    arrangement_slut = (
        _parse_nfoa_datetime(til_dato)
        if til_dato
        else ""
    )

    # Deltagerantal fra NFOA-sektionen "Åbningstider og deltagerantal".
    # Det gemmes i Box med det aftalte navn "Deltager antal".
    deltagerantal = _section_text(
        raw_nfoa_data,
        ("Åbningstider og deltagerantal",),
        "Deltagerantal",
    )
    program = _section_text(
        raw_nfoa_data,
        ("Øvrige oplysninger",),
        "Program eller udkast til program",
    )

    beskrivelse = ""
    supplerende_oplysninger = ""
    arrangement_tab = _find_section(
        raw_nfoa_data,
        ("Arrangementet",),
    )

    if isinstance(arrangement_tab, dict):
        textareas = arrangement_tab.get("textareas")
        if isinstance(textareas, list):
            for textarea in textareas:
                if not isinstance(textarea, dict):
                    continue

                control_name = (
                    _normaliser_tekst(textarea.get("id"))
                    + " "
                    + _normaliser_tekst(textarea.get("name"))
                ).casefold()
                textarea_value = _normaliser_tekst(
                    textarea.get("value")
                )

                if "additionalinformation" in control_name:
                    supplerende_oplysninger = textarea_value
                elif "eventdescription" in control_name:
                    beskrivelse = textarea_value

    acadre_bemaerkning = _build_acadre_bemaerkning(
        organisation=ansoger_organisation,
        navn=ansoger_navn,
        adresse=ansoger_adresse,
        telefon=ansoger_telefon,
        email=ansoger_email,
    )

    compact_nfoa_data = {
        "cid": cid,
        "url": url,
        "ansoeger": {
            "organisation": ansoger_organisation,
            "navn": ansoger_navn,
            "cpr": ansoger_cpr,
            "cvr": ansoger_cvr,
            "adresse": ansoger_adresse,
            "telefon": ansoger_telefon,
            "email": ansoger_email,
        },
        "arrangement": {
            "navn": arrangement_navn,
            "art": arrangement_art,
            "hjemmeside": arrangement_hjemmeside,
            "adresse": arrangement_adresse,
            "beskrivelse_af_punkt": beskrivelse_af_punkt,
            "start": arrangement_start,
            "slut": arrangement_slut,
            "Deltager antal": deltagerantal,
            "program": program,
            "beskrivelse": beskrivelse,
            "supplerende_oplysninger": supplerende_oplysninger,
        },
        "ansogning": {
            "ansogt_dato": _find_ansogt_dato(raw_nfoa_data),
            "plads_booket": _find_pladsbooking(raw_nfoa_data),
            "afventer_ansoger": _find_afventer_ansoger(
                raw_nfoa_data
            ),
        },
    }

    return compact_nfoa_data, acadre_bemaerkning


def _build_box(
    *,
    case_link: Any,
    case_data: Any,
    sharepoint_data: dict[str, Any],
) -> dict[str, Any]:
    """Bygger kompakt Box inklusive færdige Acadre-oprettelsesdata."""
    (
        nfoa_data,
        acadre_bemaerkning,
    ) = _build_compact_nfoa_data(
        case_link=case_link,
        case_data=case_data,
    )

    if not isinstance(sharepoint_data, dict):
        raise TypeError(
            "sharepoint_data skal være en dictionary."
        )

    acadre_data = _build_acadre_data(
        nfoa_data=nfoa_data,
        acadre_bemaerkning=acadre_bemaerkning,
    )

    return {
        "nfoa": nfoa_data,
        "sharepoint": sharepoint_data,
        "acadre": acadre_data,
    }


async def populate_queue(
    workqueue: Workqueue,
    page: Page,
    debug: bool,
) -> None:
    """Synkronisér SharePoint og bilag før et ATS-item oprettes."""
    logger.info("Populate queue startet. debug=%s", debug)
    await login_nfoa(page)
    case_links = await get_new_case_urls(page)
    completed = duplicates = errors = total_files = 0

    for index, case_link in enumerate(case_links, start=1):
        case_data = None
        cid = _valider_cid(getattr(case_link, "cid", ""))
        reference = _build_item_reference(cid)
        logger.info("[%s] Behandler sag %s/%s.", cid, index, len(case_links))

        try:
            # Metadata først. Ingen bilagsbytes gemmes i Box.
            case_data = await get_case_data(
                page=page,
                case=getattr(case_link, "url", "") or cid,
                download_attachments=False,
            )
            raw_nfoa_data = case_data.to_dict(include_content=False)

            # Kontroller arrangementsnavnet inden oprettelse af SharePoint/ATS.
            _, arrangement_navn, _, _ = _build_sharepoint_data(raw_nfoa_data)
            dublet = _find_sharepoint_arrangement(arrangement_navn, reference)
            if dublet is not None:
                duplicates += 1
                logger.info(
                    "[DUBLETKONTROL] cid=%s: Arrangement %r findes allerede "
                    "i SharePoint (id=%s). Intet nyt ATS-item oprettes.",
                    cid, arrangement_navn, dublet.get("id"),
                )
                continue

            # ATS bruges kun som opslag til det eksisterende SharePoint-id.
            # Synkronisering af bilag sker ALTID, også for ATS-dubletter.
            existing_ats_items = _find_existing_ats_items(workqueue, reference)
            ats_sharepoint_id = _existing_sharepoint_id_from_ats(existing_ats_items)
            by_title = _find_sharepoint_row_by_reference(reference)
            title_id = (
                _normaliser_tekst(by_title.get("id"))
                if by_title is not None else None
            )
            if ats_sharepoint_id and title_id and ats_sharepoint_id != title_id:
                raise RuntimeError(
                    f"Konflikt: ATS peger på SharePoint-id={ats_sharepoint_id}, "
                    f"men Title-opslaget peger på id={title_id}. "
                    "Opretter ikke en ny række."
                )
            if ats_sharepoint_id:
                # Et manglende SharePoint-item er en reel fejl, ikke et signal
                # om at der skal oprettes en dublet.
                sharepoint_data = get_sharepoint_list_item(
                    site_name=SHAREPOINT_SITE_NAME,
                    list_name=SHAREPOINT_LIST_NAME,
                    list_item_id=ats_sharepoint_id,
                )
                if not isinstance(sharepoint_data, dict):
                    raise RuntimeError("SharePoint GET returnerede ugyldige data.")
                if _normaliser_tekst(sharepoint_data.get("id")) != ats_sharepoint_id:
                    raise RuntimeError("SharePoint returnerede et forkert item-id.")
                logger.info(
                    "[%s] Genbruger eksisterende SharePoint-id=%s fra ATS.",
                    cid, ats_sharepoint_id,
                )
            elif by_title is not None:
                sharepoint_data = by_title
                logger.info(
                    "[%s] Genbruger eksisterende SharePoint-id=%s fra Title.",
                    cid, title_id,
                )
            elif existing_ats_items:
                # Der findes et ATS-item, men ingen entydig SharePoint-kobling.
                # Stop frem for at oprette en ny række ved en fejl.
                raise RuntimeError(
                    f"ATS-reference {reference!r} findes, men ingen "
                    "SharePoint-id eller Title-match blev fundet."
                )
            else:
                sharepoint_data = _opret_sharepoint_raekke(raw_nfoa_data)
                logger.info("[%s] Ny SharePoint-række oprettet.", cid)

            sharepoint_item_id = str(sharepoint_data.get("id") or "").strip()
            if not sharepoint_item_id:
                raise RuntimeError("SharePoint-rækken mangler id.")

            existing_names = _sharepoint_attachment_names(sharepoint_item_id)
            missing_names = {
                _bilagsnavn_til_sammenligning(attachment.file_name)
                for attachment in case_data.attachments
                if _bilagsnavn_til_sammenligning(attachment.file_name) not in existing_names
                and not _udeladt_bilag(attachment.file_name)
            }
            logger.info(
                "[%s] NFOA-bilag=%s | allerede i SharePoint=%s | mangler=%s.",
                cid, len(case_data.attachments), len(existing_names), len(missing_names),
            )

            if missing_names:
                downloaded = await _download_missing_nfoa_attachments(
                    page=page,
                    all_attachments=case_data.attachments,
                    missing_names=missing_names,
                )
                try:
                    uploaded = _upload_nfoa_attachments_to_sharepoint(
                        sharepoint_item_id=sharepoint_item_id,
                        attachments=downloaded,
                    )
                    total_files += len(uploaded)
                finally:
                    for attachment in downloaded:
                        attachment.clear_content()

            # Verificér mod SharePoint igen. Først derefter må ATS-itemet oprettes.
            final_names = _sharepoint_attachment_names(sharepoint_item_id)
            expected_names = {
                _bilagsnavn_til_sammenligning(value.file_name)
                for value in case_data.attachments
                if not _udeladt_bilag(value.file_name)
            }
            still_missing = expected_names - final_names
            if still_missing:
                raise RuntimeError(
                    "SharePoint mangler fortsat NFOA-filer: "
                    f"{sorted(still_missing)!r}. ATS-item oprettes ikke."
                )

            # SharePoint-synkronisering er nu gennemført og verificeret.
            # ATS-deduplikering må først ske HER, ellers bliver slettede
            # SharePoint-bilag aldrig gendannet for eksisterende kø-items.
            if (
                existing_ats_items
            ):
                duplicates += 1
                logger.info(
                    "[%s] SharePoint-bilag kontrolleret og repareret. "
                    "ATS-item %r findes allerede. Intet nyt item oprettes.",
                    cid,
                    reference,
                )
                continue

            sharepoint_data = get_sharepoint_list_item(
                site_name=SHAREPOINT_SITE_NAME,
                list_name=SHAREPOINT_LIST_NAME,
                list_item_id=sharepoint_item_id,
            )
            box_data = _build_box(
                case_link=case_link,
                case_data=case_data,
                sharepoint_data=sharepoint_data,
            )
            data_json: dict[str, Any] = {}
            update_item_data(data_json, box_updates=box_data, update=False)
            workqueue.add_item(data=data_json, reference=reference)
            completed += 1
            logger.info(
                "[%s] SharePoint er komplet. ATS-item %r oprettet. SharePoint-id=%s.",
                cid, reference, sharepoint_item_id,
            )
        except Exception:
            errors += 1
            logger.exception("[%s] Sagen kunne ikke færdiggøres.", cid)
        finally:
            if case_data is not None:
                case_data.clear_attachment_content()

    logger.info(
        "Populate queue afsluttet. NFOA=%s | Færdige=%s | Dubletter=%s | "
        "Fejl=%s | Nye SharePoint-bilag=%s",
        len(case_links), completed, duplicates, errors, total_files,
    )
