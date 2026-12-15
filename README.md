# Oprettelse af sager i Acadre - Arrangementer

Robotten henter arrangementssager fra NFOA, klargør oplysninger og bilag i SharePoint og behandler dem via Automation Server i Acadre. Robotten kontrollerer desuden adresse, Outlook-mails og høringssvar samt opdaterer fordelingsarket efter sagsbehandlerens valg.

## Procesoverblik

```mermaid
flowchart TD
    A([Start]) --> B{Kørsel med --queue?}
    B -->|Ja| P1[Find arrangementssager i NFOA]
    P1 --> P2[Hent sagsdata og bilag]
    P2 --> PD{Dublet med anden NFOA-reference?}
    PD -->|Ja| PS[Spring sagen over]
    PD -->|Nej| P3[Opret eller genbrug SharePoint-række]
    P3 --> P4[Upload og kontrollér manglende bilag inklusive OA001.xml]
    P4 --> P5[Opret ATS-item hvis det mangler]
    P5 --> P6([Afventer worker])
    B -->|Nej| W1[Hent næste work item]
    W1 --> WC{State 5.0 findes?}
    WC -->|Ja| W16
    WC -->|Nej| W2[Genlæs aktuelle SharePoint-oplysninger]
    W2 --> AD{Arrangement adresse udfyldt?}
    AD -->|Nej| AC[Skriv og verificér Robotkommentar]
    AC --> AT[Udsæt item i 24 timer]
    AT --> W14
    AD -->|Ja| AB[Opdater adresse i Box og Acadre-titel før oprettelse]
    AB --> G{Tidligere udsat?}
    G -->|Nej| W3
    G -->|Ja| O1[Hent OA001.xml fra SharePoint]
    O1 --> O2[Sammenlign ProjektNavn med NFOA og Outlook OIOXml.xml]
    O2 --> O3{Entydigt match?}
    O3 -->|Ja| O4[Flyt mail til Slettet post hvis ikke dry-run]
    O3 -->|Nej| O5[Behold mails]
    O4 --> H1
    O5 --> H1
    H1[Hent Sendt i høring hos og Høring afsluttet fra SharePoint] --> H2[Åbn NFOA-sag via cid og hent høringsstatus]
    H2 --> H3[Oversæt NFOA-navne til SharePoint-valg]
    H3 --> H4{Part valgt i SharePoint?}
    H4 -->|Nej| H5[Robotkommentar om manglende valg]
    H4 -->|Ja| H6{Status Godkendt?}
    H6 -->|Ja| H7[Tilføj part til Høring afsluttet uden dubletter]
    H6 -->|Nej| H8[Ingen tilføjelse]
    H5 --> H9{Status Afvist?}
    H8 --> H9
    H9 -->|Ja| H10[Robotkommentar om afvisning]
    H9 -->|Nej| H11
    H10 --> H11
    H7 --> H11{Flere høringsparter?}
    H11 -->|Ja| H4
    H11 -->|Nej| H12[Gem ændringer og genlæs SharePoint til Box]
    H12 --> W3[1.0 Opret eller genbrug Acadre-sag]
    W3 --> W4[Opdater Acadre-sagsnummer og URL i SharePoint]
    W4 --> W5[2.0 Sammenlign SharePoint-bilag med Acadre-dokumenter uden OA001.xml]
    W5 --> W6{Mangler dokumenter?}
    W6 -->|Ja| W7[Importér kun manglende dokumenter]
    W7 --> W8[Verificér dokumentimport og eventuel manuel GEM-bekræftelse]
    W8 --> W9[3.0 Kontrollér ansøgningsbilag i SharePoint]
    W6 -->|Nej| W9
    W9 --> W10{På fordelingsark = Ja og state 4.0 mangler?}
    W10 -->|Ja| W11[4.0 Skriv og verificér Excel-række via Graph]
    W10 -->|Nej| W12
    W11 --> W12{State 2.0 gennemført og Godkendt og sendt = Ja?}
    W12 -->|Nej| W13[PENDING_USER_ACTION med defer-tidspunkt]
    W13 --> W14[ATS Defer Monitor frigiver til NEW]
    W14 --> W1
    W12 -->|Ja| W15[5.0 Afslut Acadre-sag og slet SharePoint-række]
    W15 --> W16([Completed efter verificeret afslutning])
```

## Centrale filer

| Fil | Ansvar |
| --- | --- |
| `main.py` | Starter producer med `--queue` eller worker uden parameter; styrer browser, udsættelse og ATS-status. |
| `populate_queue.py` | Finder NFOA-sager, kontrollerer dubletter, klargør SharePoint-rækker og bilag og opretter ATS-items. |
| `behandel.py` | Styrer adressekontrol, genoptagelse og de fem stateområder. |
| `adresse_kontrol.py` | Kontrollerer adresse, opdaterer Box og håndterer Robotkommentar. |
| `outlook_nfoa_kontrol.py` | Sammenligner ProjektNavn i XML fra SharePoint og Outlook og flytter entydigt matchende mails. |
| `hoeringssvar_behandling.py` | Henter NFOA-høringsstatus via cid, oversætter parter og opdaterer SharePoint. |
| `acadre_behandling.py` | Oprettelse og afslutning af Acadre-sager. |
| `excel_netforvaltningen.py` | Skriver direkte i fanen Netforvaltningen via Microsoft Graph. |
| `configuration.py` | Procesindstillinger. |

## Kørsel

```bash
# Producer: NFOA til SharePoint og ATS-kø
uv run python main.py --queue

# Worker: behandl køens items
uv run python main.py

# Lokal fejlsøgning med teststop
uv run python main.py --debug --test
```

## Genkørsel og sikkerhed

- States sættes først efter gennemført og verificeret handling. Eksisterende states springes over.
- Manglende adresse stopper worker inden Outlook, høring og Acadre. Den aftalte Robotkommentar er: Arrangment adresse mangler. Sagsbehandler bedes fremskaffe adressen, før robotten kan fortsætte - sagen er udsat i 24 timer.
- Adressen kontrolleres igen ved næste behandling; den aktuelle SharePoint-adresse anvendes.
- OA001.xml gemmes i SharePoint, men importeres ikke til Acadre. OA001.pdf hedder Ansøgning.pdf i Acadre.
- Outlook-oprydning og høringskontrol udføres ved genoptagelse uden nye permanente states. Outlook har ingen aldersgrænse; mails uden entydigt match bevares. Dry-run forhindrer sletning.
- Høringsparter oversættes til Politiet, Miljø, Byg samt Brand og redning. Kun valgte parter med status Godkendt tilføjes i Høring afsluttet. I gang og andre ikke-godkendte svar tilføjes ikke. Afvisninger og manglende valg udløser Robotkommentar, også hvis begge forhold gælder for samme part. Eksisterende valg bevares og gentagne kommentarer undgås efter hensigten.
- På fordelingsark = Ja styrer Excel-indsættelse; allerede gennemført state 4.0 hindrer normal gentagelse.
- Uafsluttede items udsættes i ATS; Defer Monitor gør dem klar til ny behandling.
- Completed må først ske efter state 5.0.

Bemærk: Diagrammet viser det tilsigtede flow. Robotkommentar ved manglende adresse er under fejlretning og endnu ikke verificeret live. Den faktiske afslutning af Acadre-sager og SharePoint-oprydning skal være implementeret og verificeret, før hele forløbet kan gennemføres. Dokumentimport med manuel bekræftelse kræver interaktivt terminalinput og er derfor ikke egnet til ubemandet ATS-kørsel, før bekræftelsen er slået fra efter test.
