"""Acadre-hjaelpere til worker. Kun verificeret oprettelses-API bruges."""
from __future__ import annotations
from datetime import date

from configuration import (
    ACADRE_CASE_TYPE, ACADRE_SUBJECT_CODE, ACADRE_FACET_CODE,
    ACADRE_RESPONSIBLE_EMPLOYEE, ACADRE_TIMEOUT_MS,
)


async def opret_acadre_sag(page, session, acadre_data, *, dry_run=True):
    if dry_run:
        return {"dry_run": True, "titel": acadre_data.get("titel")}
    from q_acadre.functionality.launch import launch_acadre
    from q_acadre.functionality.sager import create_case_via_api, get_user_by_display_name

    await launch_acadre(page=page, session=session)
    user = await get_user_by_display_name(
        page=page, display_name=ACADRE_RESPONSIBLE_EMPLOYEE, timeout_ms=ACADRE_TIMEOUT_MS,
    )
    employee_id = user.get("id")
    unit_id = user.get("departmentId")
    if not employee_id or not unit_id:
        raise RuntimeError("Acadre-opslag mangler medarbejder/enheds-ID.")
    result = await create_case_via_api(
        page=page, title=acadre_data["titel"], case_type=ACADRE_CASE_TYPE,
        note=acadre_data.get("bemaerkning", ""),
        case_content=acadre_data["sagsindhold"],
        case_date=date.today().strftime("%d-%m-%Y"),
        subject_code=ACADRE_SUBJECT_CODE, facet_code=ACADRE_FACET_CODE,
        responsible_employee_id=employee_id, responsible_unit_id=unit_id,
        timeout_ms=ACADRE_TIMEOUT_MS,
    )
    if not result.get("case_id"):
        raise RuntimeError("Acadre-oprettelsen returnerede intet case_id.")
    return result


async def afslut_acadre_sag(page, session, case_id):
    # Der findes ingen verificeret lukkeoperation i den vedlagte q-acadre.
    raise NotImplementedError(
        f"Acadre-afslutning er ikke implementeret for case_id={case_id}. "
        "SharePoint maa ikke slettes foer Acadre er bekraeftet afsluttet."
    )
