"""Sikker Outlook-oprydning for en allerede oprettet NFOA-sag."""
from __future__ import annotations
import asyncio
from q_sharepoint_api.functionality.sp_list_attachments import get_attachments_for_item
from configuration import SHAREPOINT_SITE_NAME, SHAREPOINT_LIST_NAME, OUTLOOK_SHAREPOINT_XML_FILENAME, OUTLOOK_XML_MATCH_FIELD
import logging
import unicodedata
from xml.etree import ElementTree as ET
from q_outlook_api.functionality.mail_api import get_mails, get_attachments, delete_mail
from configuration import (OUTLOOK_OA001_MAILBOX, OUTLOOK_OA001_FOLDER,
    OUTLOOK_OA001_SUBJECT, OUTLOOK_OA001_ATTACHMENT, OUTLOOK_OA001_DRY_RUN,
    OUTLOOK_OA001_LIMIT)

logger = logging.getLogger(__name__)


def _normaliser(navn):
    return " ".join(unicodedata.normalize("NFC", str(navn or "")).split()).casefold()


def _projekt_navn(xml_bytes: bytes) -> str:
    """Find ProjektNavn uanset XML-namespace. Returnerer navnet som tekst."""
    if not isinstance(xml_bytes, bytes) or not xml_bytes:
        raise ValueError("XML-indholdet mangler")
    if len(xml_bytes) > 5_000_000:
        raise ValueError("XML-filen er større end testens grænse på 5 MB")
    if b"<!DOCTYPE" in xml_bytes.upper() or b"<!ENTITY" in xml_bytes.upper():
        raise ValueError("XML med DTD/ENTITY understøttes ikke")

    root = ET.fromstring(xml_bytes)
    navne = []
    for element in root.iter():
        lokalt_navn = element.tag.rsplit("}", 1)[-1]
        if lokalt_navn == OUTLOOK_XML_MATCH_FIELD:
            value = (element.text or "").strip()
            if value:
                navne.append(value)

    if len(navne) != 1:
        raise ValueError(f"Forventede ét ProjektNavn, fandt {len(navne)}")
    return navne[0]


def _opryd_for_sag(arrangementsnavn):
    if not OUTLOOK_OA001_MAILBOX:
        raise ValueError("OUTLOOK_OA001_MAILBOX mangler i miljøet")
    navn = _normaliser(arrangementsnavn)
    if not navn:
        raise ValueError("NFOA-sagens arrangementsnavn mangler")
    mails = get_mails(user_mail=OUTLOOK_OA001_MAILBOX,
                      folder=OUTLOOK_OA001_FOLDER, limit=OUTLOOK_OA001_LIMIT,
                        include_attachments=True, apply_rules=False)
    logger.info("[OUTLOOK_KONTROL] dry_run=%s, hentet=%s, arrangement=%r", OUTLOOK_OA001_DRY_RUN, len(mails), arrangementsnavn)
    slettet = 0
    match = 0
    kandidater = []
    emne_fundet = 0
    xml_metadata_fundet = 0
    for mail in mails:
        emne = str(mail.get("subject") or "").strip()
        filnavne = mail.get("attachment_names") or []
        er_oa001 = emne == OUTLOOK_OA001_SUBJECT
        logger.info("[OUTLOOK_KONTROL] Mail emne=%r OA001=%s vedhaeftninger=%r", emne, er_oa001, filnavne)
        if not er_oa001:
            continue
        emne_fundet += 1
        har_xml = any(str(n).strip().casefold() == OUTLOOK_OA001_ATTACHMENT.casefold() for n in filnavne)
        logger.info("[OUTLOOK_KONTROL] OIOXml.xml i metadata=%s", har_xml)
        if not har_xml:
            continue
        xml_metadata_fundet += 1
        message_id = mail.get("message_id")
        if not message_id:
            logger.warning("OA001-mail uden message_id ignoreres")
            continue
        try:
            bilag = get_attachments(user_mail=OUTLOOK_OA001_MAILBOX,
                                   message_id=message_id, get_inline=False)
            xml_filer = [a for a in bilag if str(a.get("original_name") or a.get("name") or "").strip().casefold() == OUTLOOK_OA001_ATTACHMENT.casefold()]
            logger.info("[OUTLOOK_KONTROL] Faktiske bilag=%r, XML-antal=%s", [a.get("original_name") or a.get("name") for a in bilag], len(xml_filer))
            if len(xml_filer) != 1:
                logger.warning("OA001-mail %s har ikke præcis én XML-fil", message_id)
                continue
            projekt = _projekt_navn(xml_filer[0].get("content_bytes"))
        except (ValueError, ET.ParseError) as exc:
            logger.warning("OA001-mail %s bevaret: %s", message_id, exc)
            continue
        logger.info("[OUTLOOK_KONTROL] ProjektNavn=%r NFOA=%r match=%s", projekt, arrangementsnavn, _normaliser(projekt) == navn)
        if _normaliser(projekt) != navn:
            continue
        match += 1
        logger.info("[OUTLOOK_KONTROL] Match: %r", projekt)
        kandidater.append((message_id, projekt))
    if len(kandidater) == 1:
        message_id, projekt = kandidater[0]
        if OUTLOOK_OA001_DRY_RUN:
            logger.info("TEST: Ville flytte OA001-mail %s til Slettet post", message_id)
        else:
            delete_mail(user_mail=OUTLOOK_OA001_MAILBOX, message_id=message_id, permanent_delete=False)
            slettet += 1
    elif kandidater:
        logger.warning("Flere matchende mails; ingen slettes")
    logger.info("[OUTLOOK_KONTROL] Emne-match=%s XML-metadata=%s Projekt-match=%s flyttet=%s", emne_fundet, xml_metadata_fundet, match, slettet)
    return slettet


def _opryd_fra_sharepoint(item_id, arrangementsnavn):
    bilag = get_attachments_for_item(site_name=SHAREPOINT_SITE_NAME,
        list_name=SHAREPOINT_LIST_NAME, item_id=item_id, include_file_bytes=True)
    filer = [a for a in bilag if str(a.get("file_name") or "").strip().casefold()
             == OUTLOOK_SHAREPOINT_XML_FILENAME.casefold()]
    if len(filer) != 1:
        logger.warning("[OUTLOOK_KONTROL] SharePoint XML mangler eller er tvetydig; ingen sletning")
        return 0
    try:
        projekt = _projekt_navn(filer[0].get("file_bytes"))
    except (ValueError, ET.ParseError) as exc:
        logger.warning("[OUTLOOK_KONTROL] SharePoint XML ugyldig: %s", exc)
        return 0
    if _normaliser(projekt) != _normaliser(arrangementsnavn):
        logger.warning("[OUTLOOK_KONTROL] SharePoint XML matcher ikke NFOA; ingen sletning")
        return 0
    return _opryd_for_sag(projekt)


async def ryd_op_outlook_for_nfoa_sag(sharepoint_item_id, arrangementsnavn):
    return await asyncio.to_thread(_opryd_fra_sharepoint, sharepoint_item_id, arrangementsnavn)
