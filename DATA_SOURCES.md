# Data sources and update policy

## New passenger-car registrations

Primary German reference: Kraftfahrt-Bundesamt (KBA), with VDA/other KBA-derived publication pages used as a current-month cross-check. The long historical series is refreshed from Robbie Andrew's consolidated monthly car-sales dataset because it provides a stable machine-readable history assembled from official national registration data.

The website groups drivetrains as:
- Petrol
- Diesel
- non-plug-in hybrid (HEV)
- plug-in hybrid (PHEV)
- battery electric (BEV)
- Hydrogen
- Other

Registration timing is not identical to retail sales.

## Used-car ownership transfers

Source: KBA FZ 9 (*Besitzumschreibungen von Kraftfahrzeugen und Kraftfahrzeuganhängern*).

The updater reads the selected month's **Pkw** count from **FZ 9.1** (the monthly *Anzahl* column, not the year-to-date column or an all-Kfz total). It imports drivetrain shares only when **FZ 9.2** (the monthly table, not FZ 9.2.1) reports the same Pkw total and the categories reconcile exactly. For petrol and diesel it uses the published *Zusammen* subtotals across engine sizes. Plug-in hybrids are already included in the hybrid total; LPG, CNG and *Sonstige* are displayed as *Others*. A validated monthly total can advance even if the split cannot be validated. The updater keeps last known values on source errors, and reports a warning when a feed is stale or a newly imported total lacks a validated split.

December 2026 audit (Pkw ownership transfers, not all motor vehicles): [September](https://www.kba.de/SharedDocs/Downloads/DE/Statistik/Fahrzeuge/FZ9/fz9_202609.xlsx?__blob=publicationFile&v=3) **533,447** (not 620,366), [October](https://www.kba.de/SharedDocs/Downloads/DE/Statistik/Fahrzeuge/FZ9/fz9_202610.xlsx?__blob=publicationFile&v=3) **540,596**, [November](https://www.kba.de/SharedDocs/Downloads/DE/Statistik/Fahrzeuge/FZ9/fz9_202611.xlsx?__blob=publicationFile&v=3) **514,450**. The official files also contain the monthly drivetrain breakdown for August through November.

## Petrol and diesel road fuels

Source: BAFA *Amtliche Mineralöldaten*, with historical cross-checks from UFOP/AMI publications.

Units on the site are thousand tonnes per month. These are domestic-delivery/consumption statistics, not literal petrol-station till transactions. Diesel includes its published bio-component treatment and petrol includes bioethanol according to the source table used.

Monthly reports can be delayed and later revised. Missing months remain missing.

## Public charging infrastructure

Source: Bundesnetzagentur Ladesäulenregister / *Ladeinfrastruktur in Zahlen*.

The current headline includes normal and fast public charging points and simultaneous rated charging power when the Bundesnetzagentur publishes it. Historical rows are source snapshots and should not be read as an estimate of private/home charging.

## Hydrogen stations

Current documented operational snapshot: IPHE Germany country update. Historic milestones use documented H2 Mobility/LBST-type releases.

A station can be nominally operational but temporarily unavailable. The dashboard therefore labels this as a documented network snapshot, not real-time availability. There is no invented monthly interpolation between snapshots.

## Fail-closed rule

Every automated source is parsed into a temporary representation first. The updater applies sanity checks before replacing the JSON dataset. If the source is missing, blocked, revised into an unknown layout, or produces implausible values, the previous known-good dataset remains live and `metadata.json` records a warning.

### BAFA import and December 2026 audit

The importer uses the **Berichtsmonat** column in **Entwicklung der Inlandsablieferungen** (not refinery output, raw gasoline, the prior-year column or year-to-date totals). BAFA renamed *Ottokraftstoff* to *Motorenbenzin* in 2026. A report that leaves a cell blank does not supersede a previously documented value; an unsupported value is never used to fill the gap.

- 2025 diesel: BAFA revised monthly reports, section 6 (e.g. [July](https://www.bafa.de/SharedDocs/Downloads/DE/Energie/Mineraloel/moel_amtliche_daten_2025_07.pdf?__blob=publicationFile&v=2#page=8) and [December](https://www.bafa.de/SharedDocs/Downloads/DE/Energie/Mineraloel/moel_amtliche_daten_2025_12.pdf?__blob=publicationFile&v=2#page=8)). January–September petrol uses the prior release values in the site's historical fallback, except May which uses the corresponding prior-year column in the May 2026 report. July and August petrol were cross-checked against the BAFA releases dated 24 November 2025 (1,603,858 and 1,509,799 tonnes); the newer PDFs withhold the petrol cells. October–December 2025 petrol remains blank.
- 2026 checked months: BAFA reports [April](https://docs.publicnow.com/viewDoc?filename=99421%5CEXT%5C916C2762BFC0757CA28D7A2975C0C9EB8760D635_2369B02B8902BEC77409A35632B7A25E3D07579C.PDF#page=8), [May](https://docs.publicnow.com/viewDoc?filename=99421%5CEXT%5C913C595989F7811146F931AD82BA693553192E9E_0802BCAD16F3015330F8C6C1826BA98ABC22E189.PDF#page=8), and [June](https://docs.publicnow.com/viewDoc?filename=99421%5CEXT%5CCBA2CAE0C2E530E614544B36D3DC4334D293829B_097485AF8556223B29BD8DC898C94CCBF97921E9.PDF#page=8), mirrored by Public Technologies. Other 2026 observations were not verified in this audit. The BAFA archive returned HTTP 403, so discovery of later direct BAFA documents could not be verified end to end.
