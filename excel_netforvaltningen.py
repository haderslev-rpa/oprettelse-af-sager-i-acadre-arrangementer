"""
Excel-hjælper til Fordelingsark 2026.xlsx.

Kaldes udelukkende fra behandel.py.

Bruger Microsoft Graph API med direkte Drive ID og Item ID.

Funktioner:
- Bygger Excel-række med seks værdier.
- Finder den korrekte Excel-fil.
- Finder fanen Netforvaltningen.
- Finder første tomme række i A:F.
- Kontrollerer, at rækken er tom.
- Skriver værdierne direkte via Graph API.
- Genlæser og verificerer de indsatte værdier.
- Lukker Excel-sessionen.

Ingen download eller upload af hele Excel-filen.

dry_run=True:
    Ingen Excel-skrivning.

dry_run=False:
    Skriver én række og verificerer resultatet.
"""

from __future__ import annotations

import logging

from datetime import datetime
from urllib.parse import quote
from zoneinfo import ZoneInfo

import requests

from q_sharepoint_api.sp_api import get_client

from configuration import (
    FORDELINGSARK_DRIVE_ID,
    FORDELINGSARK_ITEM_ID,
    FORDELINGSARK_FILE_NAME,
    FORDELINGSARK_SHEET_NAME,
)


logger = logging.getLogger(__name__)

TIMEOUT = 60


# ============================================================
# DATO
# ============================================================

def _dato(value):
    """
    Konverterer datoer til formatet dd-mm-yyyy.
    """

    if not value:
        return ""

    text = str(value).strip()

    if text.endswith("Z"):
        text = text[:-1] + "+00:00"

    try:
        parsed = datetime.fromisoformat(text)

    except ValueError:

        for fmt in ("%d-%m-%Y", "%d.%m.%Y"):

            try:
                parsed = datetime.strptime(text, fmt)
                break

            except ValueError:
                continue

        else:
            raise ValueError(
                f"Ukendt dato: {value!r}"
            )

    if parsed.tzinfo is not None:

        parsed = parsed.astimezone(
            ZoneInfo("Europe/Copenhagen")
        )

    return parsed.strftime("%d-%m-%Y")


# ============================================================
# BYG EXCEL-RÆKKE
# ============================================================

def byg_raekke(box, sharepoint):
    """
    Bygger de seks værdier til Excel.

    A: Arrangementets navn
    B: Arrangementets adresse
    C: Ansøgt dato
    D: Arrangementets startdato
    E: Forfaldsdato
    F: Acadre sagsnummer

    Returnerer en liste med seks tekstværdier.
    """

    nfoa = box.get("nfoa") or {}

    arrangement = (
        nfoa.get("arrangement") or {}
    )

    ansogning = (
        nfoa.get("ansogning") or {}
    )

    acadre = box.get("acadre") or {}

    values = [

        arrangement.get("navn")
        or sharepoint.get("Arrangement navn")
        or sharepoint.get("Arrangement"),

        arrangement.get("adresse")
        or sharepoint.get("Arrangement adresse"),

        _dato(
            ansogning.get("ansogt_dato")
            or sharepoint.get("Ansøgt dato")
        ),

        _dato(
            arrangement.get("start")
            or sharepoint.get("Arrangement startdato")
        ),

        _dato(
            sharepoint.get("Forfaldsdato")
        ),

        acadre.get("sagsnummer")
        or sharepoint.get("Acadre sagsnummer"),

    ]

    if any(
        value is None
        or not str(value).strip()
        for value in values
    ):

        raise ValueError(
            f"Manglende Excel-data i A:F: {values!r}"
        )

    return [
        str(value).strip()
        for value in values
    ]


# ============================================================
# GRAPH REQUEST
# ============================================================

def _request(
    method,
    url,
    headers,
    **kwargs,
):
    """
    Udfører et Microsoft Graph API-kald.

    Returnerer JSON som dictionary.

    Ved HTTP-fejl udskrives Graph-fejlen,
    hvorefter fejlen sendes videre.
    """

    response = requests.request(
        method,
        url,
        headers=headers,
        timeout=TIMEOUT,
        **kwargs,
    )

    logger.info(
        "%s %s -> HTTP %s",
        method,
        url.split("/v1.0/")[-1],
        response.status_code,
    )

    if not response.ok:

        try:

            error = response.json().get(
                "error",
                {},
            )

            logger.error(
                "Graph-fejl: %s - %s",
                error.get("code"),
                error.get("message"),
            )

        except ValueError:

            logger.error(
                "Graph-fejl: %s",
                response.text[:500],
            )

        response.raise_for_status()

    return (
        response.json()
        if response.content
        else {}
    )


# ============================================================
# FIND FØRSTE TOMME RÆKKE
# ============================================================

def _first_empty_row(used):
    """
    Finder første række fra række 2,
    hvor alle celler A:F er tomme.

    Samme metode som i den fungerende test.

    Returnerer rækkenummeret.
    """

    values = used.get("values")

    start_row = used.get("rowIndex")

    start_col = used.get("columnIndex")

    if (
        not isinstance(values, list)
        or not isinstance(start_row, int)
        or not isinstance(start_col, int)
    ):

        raise RuntimeError(
            "usedRange mangler data eller indeks"
        )

    if start_col > 0:

        raise RuntimeError(
            "usedRange begynder efter kolonne A"
        )

    for offset, cells in enumerate(values):

        row = start_row + offset + 1

        if row < 2:
            continue

        if not isinstance(cells, list):

            raise RuntimeError(
                f"Uventet rækkeformat i {row}"
            )

        first_six = [

            cells[i - start_col]

            if 0 <= i - start_col < len(cells)

            else None

            for i in range(6)

        ]

        if all(
            v is None
            or str(v).strip() == ""
            for v in first_six
        ):

            return row

    return max(
        2,
        start_row + len(values) + 1,
    )


# ============================================================
# INDSÆT I FORDELINGSARK
# ============================================================

def indsæt_i_fordelingsark(
    box,
    sharepoint,
    *,
    dry_run=True,
):
    """
    Indsætter én række i Netforvaltningen via Graph API.

    Parametre:
        box:
            ATS item.data["box"].

        sharepoint:
            Friske SharePoint-data.

        dry_run:
            True = Ingen skrivning.
            False = Skriv og verificér.

    Returnerer ved dry-run:
        {
            "dry_run": True,
            "values": [...]
        }

    Returnerer efter verificeret skrivning:
        {
            "row": 188,
            "values": [...]
        }

    State håndteres fortsat af behandel.py.
    """

    # --------------------------------------------------------
    # 1. BYG RÆKKEN
    # --------------------------------------------------------

    values = byg_raekke(
        box,
        sharepoint,
    )

    logger.info(
        "Excel-værdier: %s",
        values,
    )

    # --------------------------------------------------------
    # 2. DRY RUN
    # --------------------------------------------------------

    if dry_run:

        logger.info(
            "DRY RUN: Ingen Excel-skrivning."
        )

        return {
            "dry_run": True,
            "values": values,
        }

    # --------------------------------------------------------
    # 3. OPRET GRAPH CLIENT
    # --------------------------------------------------------

    client = get_client()

    base = client.base.rstrip("/")

    headers = dict(
        client.auth.graph_headers()
    )

    # --------------------------------------------------------
    # 4. BRUG DIREKTE DRIVE ID OG ITEM ID
    # --------------------------------------------------------

    item_url = (
        f"{base}"
        f"/drives/{quote(FORDELINGSARK_DRIVE_ID, safe='')}"
        f"/items/{quote(FORDELINGSARK_ITEM_ID, safe='')}"
    )

    # --------------------------------------------------------
    # 5. KONTROLLÉR FILEN
    # --------------------------------------------------------

    item = _request(
        "GET",
        item_url,
        headers,
    )

    if (
        item.get("name") != FORDELINGSARK_FILE_NAME
        or item.get("file") is None
    ):

        raise RuntimeError(
            "Forkert Excel-fil: "
            f"{item.get('name')!r}"
        )

    logger.info(
        "Excel-fil fundet: %s",
        item["name"],
    )

    logger.info(
        "Fil-URL: %s",
        item.get("webUrl"),
    )

    # --------------------------------------------------------
    # 6. WORKBOOK URL
    # --------------------------------------------------------

    workbook = (
        f"{item_url}/workbook"
    )

    session_id = None

    try:

        # ----------------------------------------------------
        # 7. OPRET EXCEL-SESSION
        # ----------------------------------------------------

        session = _request(
            "POST",
            f"{workbook}/createSession",
            headers,
            json={
                "persistChanges": True,
            },
        )

        session_id = session.get("id")

        if not session_id:

            raise RuntimeError(
                "Workbook-session mangler id"
            )

        wh = dict(
            client.auth.graph_headers()
        )

        wh["workbook-session-id"] = (
            session_id
        )

        # ----------------------------------------------------
        # 8. FIND FANEN
        # ----------------------------------------------------

        sheets = _request(
            "GET",
            f"{workbook}/worksheets",
            wh,
        ).get("value", [])

        matches = [

            sheet

            for sheet in sheets

            if str(
                sheet.get("name", "")
            ).strip() == FORDELINGSARK_SHEET_NAME

        ]

        if (
            len(matches) != 1
            or not matches[0].get("id")
        ):

            raise RuntimeError(
                "Fane ikke fundet entydigt: "
                f"{[s.get('name') for s in sheets]}"
            )

        sheet_id = matches[0]["id"]

        sheet_url = (
            f"{workbook}"
            f"/worksheets/{quote(sheet_id, safe='')}"
        )

        logger.info(
            "Excel-fane fundet: %s",
            matches[0]["name"],
        )

        # ----------------------------------------------------
        # 9. HENT BRUGT OMRÅDE
        # ----------------------------------------------------

        used = _request(
            "GET",
            f"{sheet_url}/usedRange(valuesOnly=true)",
            wh,
        )

        # ----------------------------------------------------
        # 10. FIND FØRSTE TOMME RÆKKE
        # ----------------------------------------------------

        row = _first_empty_row(
            used
        )

        address = (
            f"A{row}:F{row}"
        )

        range_url = (
            f"{sheet_url}"
            f"/range(address='{address}')"
        )

        logger.info(
            "Første tomme række: %s",
            address,
        )

        # ----------------------------------------------------
        # 11. KONTROLLÉR RÆKKEN IGEN
        # ----------------------------------------------------

        current = _request(
            "GET",
            range_url,
            wh,
        ).get("values", [])

        if (
            not isinstance(current, list)
            or len(current) != 1
            or not isinstance(current[0], list)
            or len(current[0]) != 6
        ):

            raise RuntimeError(
                "Forventede præcis seks celler"
            )

        if any(
            v is not None
            and str(v).strip()
            for v in current[0]
        ):

            raise RuntimeError(
                f"{address} er ikke tomt; afbryder"
            )

        # ----------------------------------------------------
        # 12. SKRIV VÆRDIERNE
        # ----------------------------------------------------

        _request(
            "PATCH",
            range_url,
            wh,
            json={
                "values": [
                    values
                ],
            },
        )

        logger.info(
            "Graph PATCH gennemført: %s",
            address,
        )

        # ----------------------------------------------------
        # 13. GENLÆS OG VERIFICÉR
        # ----------------------------------------------------

        verified = _request(
            "GET",
            range_url,
            wh,
        ).get("values", [])

        if (
            not verified
            or verified[0][:6] != values
        ):

            raise RuntimeError(
                "Genlæsning stemmer ikke "
                "med de indsatte værdier"
            )

        logger.info(
            "OK: Skrev og verificerede %s",
            address,
        )

        for col, value in zip(
            "ABCDEF",
            values,
        ):

            logger.info(
                "%s%s: %s",
                col,
                row,
                value,
            )

        # ----------------------------------------------------
        # 14. RETURNÉR RESULTAT
        # ----------------------------------------------------

        return {
            "row": row,
            "values": values,
        }

    finally:

        # ----------------------------------------------------
        # 15. LUK EXCEL-SESSION
        # ----------------------------------------------------

        if session_id:

            wh = dict(
                client.auth.graph_headers()
            )

            wh["workbook-session-id"] = (
                session_id
            )

            try:

                _request(
                    "POST",
                    f"{workbook}/closeSession",
                    wh,
                )

            except requests.RequestException as error:

                logger.warning(
                    "Kunne ikke lukke Excel-session: %s",
                    error,
                )