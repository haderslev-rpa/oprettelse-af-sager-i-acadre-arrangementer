import asyncio
import logging
import os
import sys
from datetime import datetime, timedelta, timezone
from zoneinfo import ZoneInfo
from automation_server_client import (
    AutomationServer,
    Credential,
    WorkItemError,
    WorkItemStatus,
    Workqueue,
)
from behandel import behandel_page, States
from configuration import HEADLESS, DEFER_CHECK_HOURS, BEHANDEL_DRY_RUN, ACADRE_CREDENTIAL_NAME
from populate_queue import populate_queue
from configuration import ADRESSE_MANGLER_DEFER_HOURS
from q_haderslev_vbo.automation_server.ats_update_item_data import (
    update_item_data,
)
from q_haderslev_vbo.automation_server.ats_find_state import find_state
from q_haderslev_vbo.playwright.browser_session import BrowserSession
logging.basicConfig(
    level=logging.INFO,
    format="%(asctime)s [%(levelname)s] %(name)s: %(message)s",
    force=True,
)
logging.getLogger("httpx").setLevel(logging.WARNING)
logging.getLogger("automation_server_client").setLevel(logging.WARNING)
logging.getLogger("debugpy").setLevel(logging.WARNING)
logger = logging.getLogger(__name__)

def _vaelg_items_til_behandling(workqueue: Workqueue):
    """Vælg hele køen eller ét NEW-item via DEBUG_ITEM_REFERENCE."""
    item_reference = os.getenv("DEBUG_ITEM_REFERENCE", "").strip()
    if not item_reference:
        return workqueue
    items = workqueue.get_item_by_reference(
        reference=item_reference,
        status=WorkItemStatus.NEW,
    )
    if not items:
        raise RuntimeError(
            f"Ingen NEW-items fundet med reference: {item_reference}"
        )
    item = items[0]
    item.update_status(
        WorkItemStatus.IN_PROGRESS.value,
        "Startet via lokal debugkørsel",
    )
    return [item]

def _udsaet_item(item) -> None:
    """Gem nyt UTC-defer-tidspunkt før status PENDING_USER_ACTION."""
    timer = (ADRESSE_MANGLER_DEFER_HOURS
             if item.data.get("box", {}).get("afventer_adresse") is True
             else DEFER_CHECK_HOURS)
    defer_tidspunkt = (
        datetime.now(timezone.utc) + timedelta(hours=timer)
    ).isoformat()
    update_item_data(item.data, item=item, defer=defer_tidspunkt,
                     box_updates={"har_vaeret_udsaet": True})
    item.update_status(
        WorkItemStatus.PENDING_USER_ACTION,
        f"Afventer SharePoint. Næste kontrol: {defer_tidspunkt}",
    )
    dansk_tid = datetime.fromisoformat(defer_tidspunkt).astimezone(ZoneInfo("Europe/Copenhagen"))
    logger.info("Item %s udsat til %s", item.reference, dansk_tid.strftime("%d-%m-%Y kl. %H:%M"))

async def run_populate_queue(
    workqueue: Workqueue,
    debug: bool,
) -> None:
    """Kør producer-delen med én BrowserSession."""
    logger.info("Populate queue mode startet (debug=%s).", debug)
    session = BrowserSession(
        headless=HEADLESS,
        debug=debug,
    )
    await session.start()
    page = await session.new_page()
    try:
        await populate_queue(
            workqueue=workqueue,
            page=page,
            debug=debug,
        )
    except Exception:
        logger.exception("Populate queue fejlede.")
        if page is not None and not page.is_closed():
            try:
                await session.recorder.screenshot(
                    page=page,
                    name="populate_queue_RuntimeError",
                    always=True,
                )
            except Exception:
                logger.exception(
                    "Fejlscreenshot for populate_queue kunne ikke gemmes."
                )
        raise
    finally:
        await session.close()

async def process_workqueue(
    workqueue: Workqueue,
    debug: bool,
    test: bool = False,
) -> None:
    """Worker-flow: behandl work items ét ad gangen."""
    logger.info("Process workqueue mode startet (debug=%s).", debug)
    credential = Credential.get_credential(ACADRE_CREDENTIAL_NAME)
    if credential is None or not credential.username or not credential.password:
        raise RuntimeError(f"Credential {ACADRE_CREDENTIAL_NAME!r} mangler eller er ufuldstændig.")
    session = BrowserSession(
        headless=HEADLESS,
        debug=debug,
        http_credentials={
            "username": credential.username,
            "password": credential.password,
        },
    )
    await session.start()
    page = await session.new_page()
    try:
        for item in _vaelg_items_til_behandling(workqueue):
            with item:
                data = item.data
                try:
                    finished = await behandel_page(
                        item=item,
                        session=session,
                        page=page,
                        test=test,
                    )
                    if not finished:
                        logger.info("Item %s afventer yderligere behandling.", item.reference)
                        if not BEHANDEL_DRY_RUN:
                            _udsaet_item(item)
                        else:
                            logger.info("DRY RUN: Ingen ændring af ATS-status for %s.", item.reference)
                        continue
                    if not find_state(data, States.SAG_AFSLUTTET_OG_SHAREPOINT_SLETTET):
                        raise WorkItemError("Item må ikke completes uden gennemført state 5.0.")
                    item.complete("Completed")
                except WorkItemError as error:
                    logger.error(
                        "WorkItemError for %s: %s",
                        item.reference,
                        error,
                    )
                    item.fail(str(error))
                except Exception:
                    logger.exception(
                        "Uventet fejl for item %s.",
                        item.reference,
                    )
                    raise
    finally:
        await session.close()

def main() -> None:
    """Vælg producer med --queue, ellers worker-delen."""
    debug = "--debug" in sys.argv
    test = "--test" in sys.argv
    queue_mode = "--queue" in sys.argv
    ats = AutomationServer.from_environment()
    workqueue = ats.workqueue()
    if queue_mode:
        asyncio.run(
            run_populate_queue(
                workqueue,
                debug=debug,
            )
        )
        return
    asyncio.run(
        process_workqueue(
            workqueue,
            debug=debug,
            test=test,
        )
    )
if __name__ == "__main__":
    main()
