"""Worker-behandling af ét arrangement-item.
main.py ejer BrowserSession, fejlhåndtering og afslutning af work itemet.
Denne fil ejer rækkefølgen, state-kontrollen og beslutningerne for ét item.
Procestrin:
    1.0 Acadresag oprettet
    2.0 Gemt alle filer i Acadre
    3.0 Tilføjet Ansøgning til Sharepoint
    4.0 Indsat Række i fordelingsark
    5.0 Sag Afsluttet i Acadre og Slettet fra Sharepoint
Et trin springes over, når den tilhørende state allerede findes på itemet.
En state gemmes først, når handlingen er gennemført og kontrolleret.
"""
from __future__ import annotations
from outlook_nfoa_kontrol import ryd_op_outlook_for_nfoa_sag
from adresse_kontrol import kontroller_adresse
import asyncio
import logging
from collections import Counter
from datetime import date
from pathlib import Path
from tempfile import TemporaryDirectory
from typing import Any
from automation_server_client import WorkItemError
from q_acadre.functionality.dokumenter import upload_document_to_case
from acadre_behandling import (
    afslut_acadre_sag,
    opret_acadre_sag,
    hent_acadre_sagsoplysninger,
)
from configuration import (
    ACADRE_AFSLUTNING_ENABLED,
    UDELADTE_ACADRE_BILAG,
    ACADRE_RESPONSIBLE_EMPLOYEE,
    ACADRE_TIMEOUT_MS,
    ACADRE_DOKUMENTTYPE,
    ACADRE_DOKUMENTKATEGORI,
    ACADRE_DOKUMENTSTATUS,
    ACADRE_AKTINDSIGT_AABEN,
    ACADRE_AKTINDSIGT_DELVIS,
    ACADRE_ADGANGSKODE_BORGERSAG,
    ACADRE_AFSLUTNING_FIELD,
    BEHANDEL_DRY_RUN,
    FORDELINGSARK_FIELD,
    SHAREPOINT_LIST_NAME,
    SHAREPOINT_SITE_NAME,
)
from hoeringssvar_behandling import kontroller_hoeringssvar
from excel_netforvaltningen import (
    indsæt_i_fordelingsark,
)
from q_haderslev_vbo.diverse.test_stop import test_stop
from q_haderslev_vbo.automation_server.ats_find_state import (
    find_state,
)
from q_haderslev_vbo.automation_server.ats_update_item_data import (
    update_item_data,
)
from q_sharepoint_api.functionality.sp_list_attachments import (
    get_attachments_for_item,
)
from q_sharepoint_api.functionality.sp_list_item import (
    get_sharepoint_list_item,
    create_update_sharepoint_list_item,
)
from q_sharepoint_api.sp_list_schema import get_list_schema
from q_sharepoint_api.functionality.sp_list_item_delete import (
    delete_list_item,
)
logger = logging.getLogger(__name__)
# ============================================================
# STATES
# ============================================================
class States:
    """De eneste processtates, som worker-delen opretter."""
    ACADRE_SAG_OPRETTET = (
        "1.0 Acadresag oprettet"
    )
    ALLE_FILER_GEMT_I_ACADRE = (
        "2.0 Gemt alle filer i Acadre"
    )
    ANSOEGNING_TILFOEJET_TIL_SHAREPOINT = (
        "3.0 Tilføjet Ansøgning til Sharepoint"
    )
    INDSAT_I_FORDELINGSARK = (
        "4.0 Indsat Række i fordelingsark"
    )
    SAG_AFSLUTTET_OG_SHAREPOINT_SLETTET = (
        "5.0 Sag Afsluttet i Acadre og Slettet fra Sharepoint"
    )
# ============================================================
# GENERELLE HELPERS
# ============================================================
def _normaliser_tekst(value: Any) -> str:
    """Returnerer en værdi som trimmet tekst."""
    return " ".join(
        str(value or "").split()
    ).strip()
def _er_ja(value: Any) -> bool:
    """Returnerer True for et SharePoint Ja/Nej-felt med værdien Ja."""
    if isinstance(value, bool):
        return value
    return _normaliser_tekst(value).casefold() == "ja"
def _paakraevet_dict(
    value: Any,
    field_name: str,
) -> dict[str, Any]:
    """Validerer og returnerer en obligatorisk dictionary."""
    if not isinstance(value, dict):
        raise WorkItemError(
            f"{field_name} mangler eller er ugyldig."
        )
    return value
def _paakraevet_tekst(
    value: Any,
    field_name: str,
) -> str:
    """Validerer og returnerer obligatorisk tekst."""
    text = _normaliser_tekst(value)
    if not text:
        raise WorkItemError(
            f"{field_name} mangler eller er tom."
        )
    return text
def _log_step(
    step: str,
    text: str,
) -> None:
    """Skriver ensartet worker-log."""
    logger.info(
        "[%s] %s",
        step,
        text,
    )
def _har_state(
    data: dict[str, Any],
    state: str,
) -> bool:
    """
    Kontrollerer om state allerede findes.
    find_state() bruges efter det eksisterende procesmønster. Dermed
    understøttes også states, hvor update_item_data() har tilføjet et
    tidsstempel efter state-teksten.
    """
    return bool(
        find_state(
            data,
            state,
        )
    )
def _mangler_state(
    data: dict[str, Any],
    state: str,
    step: str,
) -> bool:
    """Returnerer False og logger Skip, når state allerede findes."""
    if _har_state(
        data,
        state,
    ):
        _log_step(
            step,
            f'Skip "{state}"',
        )
        return False
    return True
def _set_state(
    item: Any,
    state: str,
) -> None:
    """
    Gemmer state på work itemet.
    Funktionen beskytter også mod at indsætte samme state to gange.
    """
    if _har_state(
        item.data,
        state,
    ):
        return
    update_item_data(
        item.data,
        item=item,
        state=state,
    )
def _gem_box(
    item: Any,
) -> None:
    """Gemmer ændringer, der allerede er lavet i item.data['box']."""
    update_item_data(
        item.data,
        item=item,
    )
# ============================================================
# SHAREPOINT HELPERS
# ============================================================
def _hent_aktuel_sharepoint_raekke(
    sharepoint_item_id: str,
) -> dict[str, Any]:
    """
    Henter SharePoint-rækken igen.
    Worker-beslutninger må ikke baseres på gamle Ja/Nej-værdier fra Box.
    """
    result = get_sharepoint_list_item(
        site_name=SHAREPOINT_SITE_NAME,
        list_name=SHAREPOINT_LIST_NAME,
        list_item_id=sharepoint_item_id,
    )
    if not isinstance(
        result,
        dict,
    ):
        raise WorkItemError(
            "SharePoint returnerede ikke en dictionary."
        )
    returned_id = _normaliser_tekst(
        result.get("id")
        or result.get("ID")
    )
    if returned_id and returned_id != sharepoint_item_id:
        raise WorkItemError(
            "SharePoint returnerede et andet item-id end forventet. "
            f"Forventet={sharepoint_item_id!r}, modtog={returned_id!r}."
        )
    return result
def _hent_sharepoint_bilag(
    sharepoint_item_id: str,
) -> list[dict[str, Any]]:
    """Henter bilagsmetadata uden at hente bilagenes filbytes."""
    result = get_attachments_for_item(
        site_name=SHAREPOINT_SITE_NAME,
        list_name=SHAREPOINT_LIST_NAME,
        item_id=sharepoint_item_id,
        include_file_bytes=False,
    )
    if not isinstance(
        result,
        list,
    ):
        raise WorkItemError(
            "SharePoint returnerede ikke en liste med bilag."
        )
    return result
def _find_ansogning_i_sharepoint(
    attachments: list[dict[str, Any]],
) -> str:
    """
    Finder ansøgningsbilaget blandt SharePoint-vedhæftningerne.
    Producer-delen uploader NFOA-bilagene før ATS-itemet oprettes. Worker
    kontrollerer derfor, at et ansøgningsbilag faktisk findes, før state 3.0
    gemmes.
    """
    for attachment in attachments:
        if not isinstance(
            attachment,
            dict,
        ):
            continue
        file_name = _normaliser_tekst(
            attachment.get("file_name")
            or attachment.get("name")
            or attachment.get("FileName")
        )
        normalized_name = (
            file_name
            .replace("ø", "oe")
            .replace("Ø", "Oe")
            .casefold()
        )
        if (
            file_name.casefold() == "oa001.pdf"
            or "ansøgning" in file_name.casefold()
            or "ansoegning" in normalized_name
        ):
            return file_name
    return ""
# ============================================================
# PROCESTRIN 1.0 - ACADRESAG OPRETTET
# ============================================================
async def _behandl_acadre_oprettelse(
    *,
    item: Any,
    session: Any,
    page: Any,
    box: dict[str, Any],
) -> tuple[bool, bool]:
    """
    Opretter Acadre-sagen, hvis state 1.0 mangler.
    Returnerer:
        True når trinnet er gennemført eller allerede findes.
        False i dry-run, fordi ingen rigtig sag er oprettet.
    """
    step = "ACADRE_SAG_OPRETTET"
    if _har_state(item.data, States.ACADRE_SAG_OPRETTET):
        return True, False
    _log_step(
        step,
        "Start",
    )
    acadre_data = _paakraevet_dict(
        box.get("acadre"),
        "box.acadre",
    )
    existing_case_id = _normaliser_tekst(
        acadre_data.get("case_id")
    )
    if existing_case_id:
        _log_step(
            step,
            (
                "box.acadre.case_id findes allerede. "
                f"Genbruger eksisterende Acadre-sag. case_id={existing_case_id}"
            ),
        )
        return True, False
    result = await opret_acadre_sag(
        page=page,
        session=session,
        acadre_data=acadre_data,
        dry_run=BEHANDEL_DRY_RUN,
    )
    if not isinstance(
        result,
        dict,
    ):
        raise WorkItemError(
            "Acadre-oprettelsen returnerede ikke en dictionary."
        )
    if result.get("dry_run") is True:
        _log_step(
            step,
            "DRY RUN: Acadre-sagen blev ikke oprettet. State sættes ikke.",
        )
        return False, True
    case_id = _paakraevet_tekst(
        result.get("case_id"),
        "Acadre-resultatets case_id",
    )
    acadre_data["case_id"] = case_id
    acadre_data["url"] = _normaliser_tekst(
        result.get("case_url")
    )
    acadre_data["sagsnummer"] = _normaliser_tekst(
        result.get("case_number")
    )
    _gem_box(item)
    _log_step(
        step,
        f"Acadresag oprettet. case_id={case_id}",
    )
    return True, True
# ============================================================
# PROCESTRIN 2.0 - GEMT ALLE FILER I ACADRE
# ============================================================
async def _hent_acadre_dokumenttitler(page: Any, case_id: str) -> list[str]:
    """Læs alle dokumenttitler direkte fra Acadre, uden ATS Box-cache."""
    from q_acadre.functionality.dokumentkontrol import (
        ACADRE_BASE_URL,
        ACADRE_MAIN_DOCUMENT_GRID_URL,
        ACADRE_CASE_DETAILS_URL,
    )

    titles: list[str] = []
    page_index = 0
    page_size = 50
    while True:
        payload = {
            "Identifier": "CaseMainDocuments",
            "PageSize": page_size,
            "PageIndex": page_index,
            "FilterKey": "",
            "SortingColumns": [
                {"ColumnKey": "main-document-journalization-date", "Direction": "desc"}
            ],
            "CaseId": str(case_id),
            "FolderId": "0",
        }
        response = await page.context.request.post(
            ACADRE_MAIN_DOCUMENT_GRID_URL,
            headers={
                "Accept": "application/json, text/javascript, */*; q=0.01",
                "Content-Type": "application/json; charset=UTF-8",
                "Origin": ACADRE_BASE_URL,
                "Referer": f"{ACADRE_CASE_DETAILS_URL}?caseId={case_id}",
                "X-Requested-With": "XMLHttpRequest",
            },
            data=payload,
            timeout=ACADRE_TIMEOUT_MS,
        )
        if not response.ok:
            raise WorkItemError(
                f"Kunne ikke hente Acadre-dokumenter. HTTP {response.status}"
            )
        try:
            data = await response.json()
        except ValueError as error:
            raise WorkItemError("Acadre returnerede ugyldig JSON for dokumentlisten") from error
        if not isinstance(data, dict) or not isinstance(data.get("Items"), list):
            raise WorkItemError("Acadre returnerede ingen gyldig Items-liste")
        items = data["Items"]
        for entry in items:
            if not isinstance(entry, dict) or not isinstance(entry.get("Values"), list):
                raise WorkItemError("Acadre returnerede ugyldigt dokumentelement")
            values = {
                value.get("Key"): value.get("Value")
                for value in entry["Values"] if isinstance(value, dict)
            }
            title = _normaliser_tekst(values.get("main-document-title-link"))
            if not title:
                raise WorkItemError("Et Acadre-dokument mangler titel. Afbryder sammenligning.")
            titles.append(title)
        total = data.get("TotalCount")
        if total is not None and str(total).isdigit() and len(titles) >= int(total):
            break
        if len(items) < page_size:
            break
        page_index += 1
    return titles


async def _behandl_acadre_filer(
    *,
    item: Any,
    session: Any,
    page: Any,
    box: dict[str, Any],
    acadre_launched: bool,
) -> bool:
    """Sammenlign SharePoint-bilag med Acadre og importer kun manglende filer.

    Ingen dokument-ID'er eller importstatus gemmes i ATS Box.
    State 2.0 gemmes først efter afsluttende verificering i Acadre.
    """
    step = "ALLE_FILER_GEMT_I_ACADRE"
    acadre_data = _paakraevet_dict(box.get("acadre"), "box.acadre")
    case_id = _paakraevet_tekst(acadre_data.get("case_id"), "box.acadre.case_id")
    sharepoint_data = _paakraevet_dict(box.get("sharepoint"), "box.sharepoint")
    sp_id = _paakraevet_tekst(
        sharepoint_data.get("id") or sharepoint_data.get("ID"),
        "box.sharepoint.id",
    )
    if BEHANDEL_DRY_RUN:
        _log_step(step, "DRY RUN: Ingen dokumenter importeret. State 2.0 sættes ikke.")
        return False
    if not acadre_launched:
        from q_acadre.functionality.launch import launch_acadre
        page = await launch_acadre(page=page, session=session)

    # Læs kun metadata til sammenligning. Hent bytes først hvis noget mangler.
    bilag = await asyncio.to_thread(
        get_attachments_for_item,
        site_name=SHAREPOINT_SITE_NAME,
        list_name=SHAREPOINT_LIST_NAME,
        item_id=sp_id,
        include_file_bytes=False,
    )
    if not isinstance(bilag, list) or not bilag:
        raise WorkItemError("SharePoint har ingen bilag. State 2.0 sættes ikke.")

    forventet = {}
    for entry in bilag:
        if not isinstance(entry, dict):
            raise WorkItemError("Ugyldige bilagsmetadata fra SharePoint")
        navn = _paakraevet_tekst(entry.get("file_name"), "bilag.file_name")
        if Path(navn).name != navn:
            raise WorkItemError(f"Ugyldigt bilagsnavn: {navn!r}")
        if navn.casefold() in {n.casefold() for n in UDELADTE_ACADRE_BILAG}:
            continue
        titel = "Ansøgning.pdf" if navn.casefold() == "oa001.pdf" else navn
        key = titel.casefold()
        if key in forventet:
            raise WorkItemError(
                f"Flere SharePoint-bilag ville få samme Acadre-titel: {titel!r}. "
                "Afbryder for at undgå at springe en fil over."
            )
        forventet[key] = (navn, titel)

    acadre_titler = await _hent_acadre_dokumenttitler(page, case_id)
    optalt = Counter(t.casefold() for t in acadre_titler)
    dubletter = [title for title in forventet if optalt[title] > 1]
    if dubletter:
        raise WorkItemError(f"Flere Acadre-dokumenter har samme titel: {dubletter!r}")
    manglende = {key for key in forventet if optalt[key] == 0}
    _log_step(step, f"SharePoint={len(forventet)} | Acadre={len(acadre_titler)} | mangler={len(manglende)}")

    if manglende:
        # CPR-feltet ligger i den eksisterende kompakte NFOA Box.
        nfoa = _paakraevet_dict(box.get("nfoa"), "box.nfoa")
        ansoger = _paakraevet_dict(nfoa.get("ansoeger"), "box.nfoa.ansoeger")
        har_cpr = bool(_normaliser_tekst(ansoger.get("cpr")))
        fulde_bilag = await asyncio.to_thread(
            get_attachments_for_item,
            site_name=SHAREPOINT_SITE_NAME,
            list_name=SHAREPOINT_LIST_NAME,
            item_id=sp_id,
            include_file_bytes=True,
        )
        if not isinstance(fulde_bilag, list):
            raise WorkItemError("SharePoint returnerede ikke en bilagsliste med filindhold")
        med_bytes = {entry.get("file_name"): entry for entry in fulde_bilag}
        if len(med_bytes) != len(fulde_bilag):
            raise WorkItemError("SharePoint indeholder dublerede bilagsnavne")
        with TemporaryDirectory(prefix="acadre_import_") as temp:
            for key in sorted(manglende):
                navn, titel = forventet[key]
                entry = med_bytes.get(navn)
                if not isinstance(entry, dict):
                    raise WorkItemError(f"SharePoint-bilag mangler ved download: {navn}")
                content = entry.get("file_bytes")
                if not isinstance(content, bytes) or not content:
                    raise WorkItemError(f"SharePoint-bilag er tomt: {navn}")
                is_application = navn.casefold() == "oa001.pdf"
                public_access = (
                    ACADRE_AKTINDSIGT_DELVIS
                    if is_application and har_cpr else ACADRE_AKTINDSIGT_AABEN
                )
                access_code = (
                    ACADRE_ADGANGSKODE_BORGERSAG
                    if is_application and har_cpr else None
                )
                file_path = Path(temp) / titel
                file_path.write_bytes(content)
                _log_step(step, f"Importerer {navn!r} som {titel!r}")
                await upload_document_to_case(
                    page=page,
                    session=session,
                    case_id=case_id,
                    file_path=file_path,
                    title=titel,
                    document_type=ACADRE_DOKUMENTTYPE,
                    category=ACADRE_DOKUMENTKATEGORI,
                    caseworker=ACADRE_RESPONSIBLE_EMPLOYEE,
                    content_description="Ansøgning" if is_application else "Bilag",
                    public_access=public_access,
                    status=ACADRE_DOKUMENTSTATUS,
                    document_date=date.today().strftime("%d-%m-%Y"),
                    journal_date=date.today().strftime("%d-%m-%Y"),
                    access_code=access_code,
                    bekraeft_foer_oprettelse=False,
                    timeout_ms=ACADRE_TIMEOUT_MS,
                )
                # Efter hver import: kontrollér i Acadre, ikke i ATS Box.
                titler_efter = await _hent_acadre_dokumenttitler(page, case_id)
                if Counter(t.casefold() for t in titler_efter)[key] != 1:
                    raise WorkItemError(f"Dokument {titel!r} blev ikke verificeret i Acadre")

    # Også ved genstart læses den aktuelle dokumentliste fra Acadre.
    slut_titler = await _hent_acadre_dokumenttitler(page, case_id)
    slut_antal = Counter(t.casefold() for t in slut_titler)
    ikke_verificeret = [forventet[key][1] for key in forventet if slut_antal[key] != 1]
    if ikke_verificeret:
        raise WorkItemError(f"Acadre mangler fortsat dokumenter: {ikke_verificeret!r}")
    _log_step(step, f"Alle {len(forventet)} SharePoint-bilag er verificeret i Acadre.")
    return True


# ============================================================
# PROCESTRIN 3.0 - ANSØGNING TILFØJET TIL SHAREPOINT
# ============================================================
def _behandl_sharepoint_ansogning(
    *,
    item: Any,
    sharepoint_item_id: str,
) -> bool:
    """
    Kontrollerer, at ansøgningen findes blandt SharePoint-bilagene.
    Producer-delen uploader NFOA-bilagene før ATS-itemet oprettes. Derfor
    opretter worker-delen ikke bilaget igen. Worker-delen verificerer bilaget
    og gemmer derefter state 3.0.
    """
    step = "ANSOEGNING_TILFOEJET_TIL_SHAREPOINT"
    state = States.ANSOEGNING_TILFOEJET_TIL_SHAREPOINT
    if not _mangler_state(
        item.data,
        state,
        step,
    ):
        return True
    attachments = _hent_sharepoint_bilag(
        sharepoint_item_id
    )
    application_file_name = _find_ansogning_i_sharepoint(
        attachments
    )
    if not application_file_name:
        attachment_names = [
            _normaliser_tekst(
                attachment.get("file_name")
                or attachment.get("name")
            )
            for attachment in attachments
            if isinstance(attachment, dict)
        ]
        raise WorkItemError(
            "SharePoint-rækken indeholder ikke et bilag, hvor filnavnet "
            "indeholder 'Ansøgning'. "
            f"SharePoint-id={sharepoint_item_id}. "
            f"Fundne bilag={attachment_names!r}."
        )
    _log_step(
        step,
        f"Ansøgningen findes i SharePoint: {application_file_name!r}",
    )
    return True
# ============================================================
# PROCESTRIN 4.0 - INDSAT RÆKKE I FORDELINGSARK
# ============================================================
async def _behandl_fordelingsark(
    *,
    item: Any,
    box: dict[str, Any],
    fresh_sharepoint_data: dict[str, Any],
) -> bool:
    """
    Indsætter sagen i Fordelingsark 2026.xlsx, når feltet er Ja.
    Hvis feltet ikke er Ja, udføres Excel-handlingen ikke, og state 4.0
    oprettes ikke. Processen kan stadig fortsætte til afslutningskontrollen.
    """
    step = "INDSAT_I_FORDELINGSARK"
    state = States.INDSAT_I_FORDELINGSARK
    if not _mangler_state(
        item.data,
        state,
        step,
    ):
        return True
    field_value = fresh_sharepoint_data.get(
        FORDELINGSARK_FIELD
    )
    _log_step(
        step,
        f"{FORDELINGSARK_FIELD}={field_value!r}",
    )
    if not _er_ja(field_value):
        _log_step(
            step,
            "Fordelingsark er ikke valgt. Excel-rækken indsættes ikke.",
        )
        return True
    _log_step(
        step,
        "Start",
    )
    result = await asyncio.to_thread(
        indsæt_i_fordelingsark,
        box,
        fresh_sharepoint_data,
        dry_run=BEHANDEL_DRY_RUN,
    )
    if not isinstance(
        result,
        dict,
    ):
        raise WorkItemError(
            "Excel-integrationen returnerede ikke en dictionary."
        )
    if result.get("dry_run") is True:
        _log_step(
            step,
            (
                "DRY RUN: Excel-rækken blev ikke indsat. "
                f"Værdier={result.get('values')!r}. State sættes ikke."
            ),
        )
        return False
    row_number = result.get("row")
    if (
        isinstance(row_number, bool)
        or not isinstance(row_number, int)
        or row_number < 2
    ):
        raise WorkItemError(
            "Excel-integrationen returnerede ikke et gyldigt rækkenummer. "
            f"Resultat={result!r}."
        )
    fordelingsark_data = box.setdefault(
        "fordelingsark",
        {},
    )
    if not isinstance(fordelingsark_data, dict):
        raise WorkItemError(
            "box.fordelingsark findes, men er ikke en dictionary."
        )
    fordelingsark_data["raekke"] = row_number
    fordelingsark_data["worksheet"] = "Netforvaltningen"
    _gem_box(item)
    _log_step(
        step,
        f"Række indsat i fordelingsarket. row={row_number}",
    )
    return True
# ============================================================
# PROCESTRIN 5.0 - AFSLUT ACADRE OG SLET SHAREPOINT
# ============================================================
async def _behandl_afslutning(
    *,
    item: Any,
    session: Any,
    page: Any,
    box: dict[str, Any],
    fresh_sharepoint_data: dict[str, Any],
    original_sharepoint_item_id: str,
) -> bool:
    """
    Afslutter Acadre-sagen og sletter SharePoint-rækken.
    Begge handlinger tilhører én samlet state. SharePoint-rækken må først
    slettes, når Acadre-afslutningen har returneret uden fejl.
    """
    step = "SAG_AFSLUTTET_OG_SHAREPOINT_SLETTET"
    state = States.SAG_AFSLUTTET_OG_SHAREPOINT_SLETTET
    if not _mangler_state(
        item.data,
        state,
        step,
    ):
        return True
    field_value = fresh_sharepoint_data.get(
        ACADRE_AFSLUTNING_FIELD
    )
    _log_step(
        step,
        f"Godkendt og sendt={field_value!r}",
    )
    if not _er_ja(field_value):
        _log_step(
            step,
            (
                "Sagsbehandleren har ikke valgt Ja. "
                "Acadre-sagen afsluttes ikke, og SharePoint-rækken beholdes."
            ),
        )
        return False
    if BEHANDEL_DRY_RUN:
        _log_step(
            step,
            (
                "DRY RUN: Acadre-sagen afsluttes ikke, og "
                "SharePoint-rækken slettes ikke. State sættes ikke."
            ),
        )
        return False
    if not ACADRE_AFSLUTNING_ENABLED:
        raise WorkItemError(
            "Sagsbehandleren har valgt Ja til afslutning, men "
            "ACADRE_AFSLUTNING_ENABLED=False. Ingen sletning er udført."
        )
    acadre_data = _paakraevet_dict(
        box.get("acadre"),
        "box.acadre",
    )
    acadre_case_id = _paakraevet_tekst(
        acadre_data.get("case_id"),
        "box.acadre.case_id",
    )
    _log_step(
        step,
        f"Afslutter Acadre-sag. case_id={acadre_case_id}",
    )
    # Denne funktion er fortsat fail-closed i acadre_behandling.py, indtil
    # det verificerede q-acadre-lukkekald er implementeret. Hvis funktionen
    # rejser en fejl, fortsætter koden ikke til SharePoint-sletningen.
    await afslut_acadre_sag(
        page=page,
        session=session,
        case_id=acadre_case_id,
    )
    sharepoint_item_id = _normaliser_tekst(
        fresh_sharepoint_data.get("id")
        or fresh_sharepoint_data.get("ID")
        or original_sharepoint_item_id
    )
    if not sharepoint_item_id:
        raise WorkItemError(
            "SharePoint-item-id mangler før sletning."
        )
    _log_step(
        step,
        f"Sletter SharePoint-række. id={sharepoint_item_id}",
    )
    delete_list_item(
        site_name=SHAREPOINT_SITE_NAME,
        list_name=SHAREPOINT_LIST_NAME,
        item_id=sharepoint_item_id,
    )
    # State 5.0 sættes i behandel_page efter begge eksterne handlinger.
    _log_step(
        step,
        (
            "Acadre-sagen er afsluttet, og SharePoint-rækken er slettet. "
            f"case_id={acadre_case_id}, SharePoint-id={sharepoint_item_id}"
        ),
    )
    return True
# ============================================================
# BEHANDLING AF ÉT ITEM
# ============================================================
async def behandel_page(
    item: Any,
    session: Any,
    page: Any,
    test: bool = False,
) -> bool:
    """
    Behandler ét Automation Server-item.
    Returnerer:
        True:
            Itemet har gennemført hele processen og må markeres Completed
            af main.py.
        False:
            Itemet afventer sagsbehandleren, kører i dry-run eller mangler
            en ekstern handling. main.py må ikke markere itemet Completed.
    """
    data = item.data
    # ========================================================
    # VALIDÉR DATA
    # ========================================================
    if not isinstance(
        data,
        dict,
    ):
        raise WorkItemError(
            "item.data skal være en dictionary."
        )
    box = _paakraevet_dict(
        data.get("box"),
        "item.data.box",
    )
    sharepoint_box = _paakraevet_dict(
        box.get("sharepoint"),
        "item.data.box.sharepoint",
    )
    sharepoint_item_id = _paakraevet_tekst(
        sharepoint_box.get("id")
        or sharepoint_box.get("ID"),
        "box.sharepoint.id",
    )
    # Hvis state 5.0 allerede findes, må SharePoint-rækken være slettet.
    # Derfor skal vi returnere før et nyt SharePoint-GET.
    if _har_state(
        data,
        States.SAG_AFSLUTTET_OG_SHAREPOINT_SLETTET,
    ):
        _log_step(
            "SAG_AFSLUTTET_OG_SHAREPOINT_SLETTET",
            f'Skip "{States.SAG_AFSLUTTET_OG_SHAREPOINT_SLETTET}"',
        )
        return True
    # ========================================================
    # HENT AKTUELLE SHAREPOINT-VALG
    # ========================================================
    # Genlæs begge Ja/Nej-felter ved hver worker-kørsel, også hvis
    # Acadre-trin 2.0 stadig afventer implementering.
    _log_step(
        "SHAREPOINT_KONTROL",
        f"Henter aktuel SharePoint-række. id={sharepoint_item_id}",
    )
    fresh_sharepoint_data = await asyncio.to_thread(
        _hent_aktuel_sharepoint_raekke,
        sharepoint_item_id,
    )
    box["sharepoint"] = fresh_sharepoint_data
    _gem_box(item)
    # Adressekontrol før Outlook, høring og alle states.
    adresse_ok = await asyncio.to_thread(
        kontroller_adresse, box, fresh_sharepoint_data, sharepoint_item_id,
        acadre_oprettet=_har_state(data, States.ACADRE_SAG_OPRETTET),
    )
    _gem_box(item)
    if not adresse_ok:
        return False

    # Outlook-oprydning: kun for et item der tidligere er udsat.
    # Genbrug NFOA-navnet fra Box, ikke et fast testnavn.
    genoptaget = box.get("har_vaeret_udsaet") is True or bool(data.get("defer"))
    logger.info("[OUTLOOK_KONTROL] defer=%r, tidligere udsat=%s, genoptaget=%s",
                data.get("defer"), box.get("har_vaeret_udsaet"), genoptaget)
    if genoptaget:
        nfoa = _paakraevet_dict(box.get("nfoa"), "box.nfoa")
        arrangement = _paakraevet_dict(nfoa.get("arrangement"), "box.nfoa.arrangement")
        arrangement_navn = _paakraevet_tekst(arrangement.get("navn"), "box.nfoa.arrangement.navn")
        logger.info("[OUTLOOK_KONTROL] Starter for %r", arrangement_navn)
        antal = await ryd_op_outlook_for_nfoa_sag(sharepoint_item_id, arrangement_navn)
        logger.info("[OUTLOOK_KONTROL] Flyttede mails=%s", antal)
        # Høringssvar for genoptagne items kontrolleres uafhængigt af Excel.
        fresh_sharepoint_data = await kontroller_hoeringssvar(
            page=page, box=box, sharepoint_item_id=sharepoint_item_id,
        )
        box["sharepoint"] = fresh_sharepoint_data
        _gem_box(item)


    _log_step(
        "SHAREPOINT_KONTROL",
        f"På fordelingsark={fresh_sharepoint_data.get(FORDELINGSARK_FIELD)!r}, "
        f"Godkendt og sendt={fresh_sharepoint_data.get(ACADRE_AFSLUTNING_FIELD)!r}",
    )
    # ==========================================================
    step = "ACADRE_SAG_OPRETTET"
    # ==========================================================
    state = getattr(States, step)

    acadre_oprettelse_faerdig = _har_state(data, state)
    acadre_launched = False
    if _mangler_state(data, state, step):
        _log_step(step, "Start")
        acadre_oprettelse_faerdig, acadre_launched = await _behandl_acadre_oprettelse(
            item=item,
            session=session,
            page=page,
            box=box,
        )
    if not acadre_oprettelse_faerdig:
        return False

    # Efter oprettelse/genstart: kontrollér først SharePoint.
    # Genbrug eksisterende Acadre-case_id; opret aldrig en ekstra sag her.
    acadre_data = _paakraevet_dict(box.get("acadre"), "box.acadre")
    case_id = _paakraevet_tekst(acadre_data.get("case_id"), "box.acadre.case_id")
    fresh_sharepoint_data = await asyncio.to_thread(
        _hent_aktuel_sharepoint_raekke, sharepoint_item_id
    )
    sp_sagsnummer = _normaliser_tekst(fresh_sharepoint_data.get("Acadre sagsnummer"))
    sp_url = _normaliser_tekst(fresh_sharepoint_data.get("Acadresag URL"))
    _log_step(
        step,
        f"SharePoint-tjek. id={sharepoint_item_id}, "
        f"sagsnummer={sp_sagsnummer!r}, url={sp_url!r}",
    )

    if sp_sagsnummer and sp_url:
        # SharePoint er allerede udfyldt: synkronisér Box uden Acadre-opslag.
        acadre_data["sagsnummer"] = sp_sagsnummer
        acadre_data["url"] = sp_url
        _gem_box(item)
        _log_step(step, "Acadre-oplysninger findes i SharePoint og er gemt i Box.")
    else:
        # Begge oplysninger hentes fra den allerede oprettede Acadre-sag.
        oplysninger = await hent_acadre_sagsoplysninger(
            page=page,
            session=session,
            case_id=case_id,
            acadre_launched=acadre_launched,
        )
        acadre_launched = True
        sagsnummer = _paakraevet_tekst(
            oplysninger.get("case_number"), "Acadre-resultatets case_number"
        )
        sagsurl = _paakraevet_tekst(
            oplysninger.get("case_url"), "Acadre-resultatets case_url"
        )
        acadre_data["sagsnummer"] = sagsnummer
        acadre_data["url"] = sagsurl
        _gem_box(item)
        _log_step(step, f"Acadre-oplysninger hentet og gemt i Box. case_id={case_id}, sagsnummer={sagsnummer}")

        schema = await asyncio.to_thread(
            get_list_schema, SHAREPOINT_SITE_NAME, SHAREPOINT_LIST_NAME
        )
        if "Acadre sagsnummer" not in schema or "Acadresag URL" not in schema:
            raise WorkItemError(
                "SharePoint mangler kolonnen 'Acadre sagsnummer' eller 'Acadresag URL'. "
                f"Fundne felter: {list(schema)}"
            )
        # Opdatér kun de to Acadre-felter på den eksisterende række.
        await asyncio.to_thread(
            create_update_sharepoint_list_item,
            site_name=SHAREPOINT_SITE_NAME,
            list_name=SHAREPOINT_LIST_NAME,
            sharepoint_data={
                "id": sharepoint_item_id,
                "Acadre sagsnummer": sagsnummer,
                "Acadresag URL": sagsurl,
            },
        )
        fresh_sharepoint_data = await asyncio.to_thread(
            _hent_aktuel_sharepoint_raekke, sharepoint_item_id
        )

    # Kontrollér resultatet, også når felterne allerede fandtes i SharePoint.
    if (
        _normaliser_tekst(fresh_sharepoint_data.get("Acadre sagsnummer"))
        != _paakraevet_tekst(acadre_data.get("sagsnummer"), "box.acadre.sagsnummer")
        or _normaliser_tekst(fresh_sharepoint_data.get("Acadresag URL"))
        != _paakraevet_tekst(acadre_data.get("url"), "box.acadre.url")
    ):
        raise WorkItemError("Acadre sagsnummer og URL blev ikke verificeret i SharePoint")
    box["sharepoint"] = fresh_sharepoint_data
    _gem_box(item)
    _log_step(step, f"Acadre-sagsnummer og URL verificeret i SharePoint. id={sharepoint_item_id}")
    if _mangler_state(data, state, step):
        _log_step(step, "Acadre-sag og SharePoint-felter verificeret.")
        _set_state(item, state)
    # ==========================================================
    step = "ALLE_FILER_GEMT_I_ACADRE"
    # ==========================================================
    state = getattr(States, step)

    acadre_filer_faerdige = _har_state(data, state)

    if _mangler_state(data, state, step):
        if await test_stop("ALLE_FILER_GEMT_I_ACADRE", item, test=test):
            _log_step(step, "Start")

            acadre_filer_faerdige = await _behandl_acadre_filer(
                item=item,
                session=session,
                page=page,
                box=box,
                acadre_launched=acadre_launched,
            )

            if acadre_filer_faerdige:
                _log_step(step, "Alle dokumenter verificeret i Acadre.")
                _set_state(item, state)

                
    # ==========================================================
    step = "ANSOEGNING_TILFOEJET_TIL_SHAREPOINT"
    # ==========================================================
    state = getattr(States, step)

    if _mangler_state(data, state, step):
        _log_step(step, "Start")
        if await asyncio.to_thread(
            _behandl_sharepoint_ansogning,
            item=item,
            sharepoint_item_id=sharepoint_item_id,
        ):
            _set_state(item, state)
        else:
            return False

    # ==========================================================
    step = "INDSAT_I_FORDELINGSARK"
    # ==========================================================
    state = getattr(States, step)

    if _mangler_state(data, state, step):
        _log_step(step, "Start")
        if await _behandl_fordelingsark(
            item=item,
            box=box,
            fresh_sharepoint_data=fresh_sharepoint_data,
        ):
            # Når SharePoint-feltet ikke er Ja, er der ikke udført en Excel-handling.
            if _er_ja(fresh_sharepoint_data.get(FORDELINGSARK_FIELD)):
                _set_state(item, state)
        else:
            return False
    # ==========================================================
    step = "SAG_AFSLUTTET_OG_SHAREPOINT_SLETTET"
    # ==========================================================
    state = getattr(States, step)

    # State 2.0 er en forudsætning for afslutning, men ikke for
    # SharePoint-kontrol eller fordelingsarket.
    if not acadre_filer_faerdige:
        return False
    if _mangler_state(data, state, step):
        _log_step(step, "Start")
        if await _behandl_afslutning(
            item=item,
            session=session,
            page=page,
            box=box,
            fresh_sharepoint_data=fresh_sharepoint_data,
            original_sharepoint_item_id=sharepoint_item_id,
        ):
            _set_state(item, state)
        else:
            return False
    return True
