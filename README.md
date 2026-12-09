# Oprettelse af sager i Acadre - Arrangementer

Robotten henter arrangementssager fra NFOA, klargør oplysninger og bilag i SharePoint og behandler dem via Automation Server i Acadre. Den kan desuden indsætte en række i fordelingsarket, når sagsbehandleren har valgt det.

## Procesoverblik

```mermaid
flowchart TD
    A([Start]) --> B{Kørsel med --queue?}
    B -->|Ja| P1[Find arrangementssager i NFOA]
    P1 --> P2[Hent sagsdata og bilag]
    P2 --> P3[Opret eller genbrug SharePoint-række]
    P3 --> P4[Upload og kontrollér manglende bilag]
    P4 --> P5[Opret work item i Automation Server]
    P5 --> P6([Afventer worker])

    B -->|Nej| W1[Hent næste work item]
    W1 --> W2[Genlæs aktuelle SharePoint-oplysninger]
    W2 --> W3[1.0 Opret eller genbrug Acadre-sag]
    W3 --> W4[Opdater Acadre-sagsnummer og URL i SharePoint]
    W4 --> W5[2.0 Sammenlign SharePoint-bilag med Acadre-dokumenter]
    W5 --> W6{Mangler dokumenter?}
    W6 -->|Ja| W7[Importér kun manglende dokumenter]
    W7 --> W8[Manuel GEM-bekræftelse og verificering]
    W8 --> W9[3.0 Kontrollér ansøgningsbilag i SharePoint]
    W6 -->|Nej| W9
    W9 --> W10{På fordelingsark = Ja?}
    W10 -->|Ja og ikke allerede udført| W11[4.0 Skriv og verificér Excel-række via Graph]
    W10 -->|Nej eller allerede udført| W12{Godkendt og sendt = Ja?}
    W11 --> W12
    W12 -->|Nej| W13[PENDING_USER_ACTION med defer-tidspunkt]
    W13 --> W14[ATS Defer Monitor frigiver til NEW]
    W14 --> W1
    W12 -->|Ja| W15[5.0 Afslut Acadre-sag og slet SharePoint-række]
    W15 --> W16([Completed efter verificeret afslutning])
```

## Centrale filer

| Fil | Ansvar |
| --- | --- |
| `main.py` | Starter producer med `--queue` eller worker uden parameter; styrer browser og ATS-status. |
| `populate_queue.py` | Finder NFOA-sager, klargør SharePoint-rækker og bilag og opretter ATS-items. |
| `behandel.py` | Styrer de fem stateområder og springer allerede gennemførte trin over. |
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

- States sættes først efter gennemført og verificeret handling.
- Dokumentimporten sammenligner SharePoint-bilag med dokumenter i Acadre og forsøger kun at importere manglende dokumenter. `OA001.pdf` hedder `Ansøgning.pdf` i Acadre.
- `På fordelingsark = Ja` styrer Excel-indsættelse; allerede gennemført state 4.0 hindrer normal gentagelse.
- Uafsluttede items udsættes i ATS; Defer Monitor gør dem klar til ny behandling.
- `Completed` må først ske efter state 5.0.

> **Bemærk:** Diagrammet viser det tilsigtede flow. Den faktiske afslutning af Acadre-sager og SharePoint-oprydning skal være implementeret og verificeret, før hele forløbet kan gennemføres. Dokumentimport med manuel bekræftelse kræver interaktivt terminalinput og er derfor ikke egnet til ubemandet ATS-kørsel, før bekræftelsen er slået fra efter test.
