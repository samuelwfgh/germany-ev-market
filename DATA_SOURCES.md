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

The updater reads the selected month's **Pkw** count from **FZ 9.1** (the monthly *Anzahl* column, not the year-to-date column or an all-Kfz total). It imports drivetrain shares only when **FZ 9.2** (the monthly table, not FZ 9.2.1) reports the same Pkw total and all categories reconcile exactly. For petrol and diesel it uses the published *Zusammen* subtotals across engine sizes. Plug-in hybrids are already included in the hybrid total; LPG, CNG and *Sonstige* are displayed as *Others*.

**December 22, 2026 audit:** Every month from January through November was backfilled from the original FZ 9 workbooks (v3). Exact category counts replace the previous rounded seed shares. The November FZ 9.1 year-to-date total reconciles to 5,861,912 Pkw transfers.

| Month | Pkw transfers | BEV | Official workbook |
| --- | ---: | ---: | --- |
| 2026-01 | 504,170 | 20,876 | [FZ 9](https://www.kba.de/SharedDocs/Downloads/DE/Statistik/Fahrzeuge/FZ9/fz9_202601.xlsx?__blob=publicationFile&v=3) |
| 2026-02 | 500,119 | 22,278 | [FZ 9](https://www.kba.de/SharedDocs/Downloads/DE/Statistik/Fahrzeuge/FZ9/fz9_202602.xlsx?__blob=publicationFile&v=3) |
| 2026-03 | 605,378 | 33,887 | [FZ 9](https://www.kba.de/SharedDocs/Downloads/DE/Statistik/Fahrzeuge/FZ9/fz9_202603.xlsx?__blob=publicationFile&v=3) |
| 2026-04 | 555,152 | 42,513 | [FZ 9](https://www.kba.de/SharedDocs/Downloads/DE/Statistik/Fahrzeuge/FZ9/fz9_202604.xlsx?__blob=publicationFile&v=3) |
| 2026-05 | 480,740 | 30,574 | [FZ 9](https://www.kba.de/SharedDocs/Downloads/DE/Statistik/Fahrzeuge/FZ9/fz9_202605.xlsx?__blob=publicationFile&v=3) |
| 2026-06 | 548,286 | 27,306 | [FZ 9](https://www.kba.de/SharedDocs/Downloads/DE/Statistik/Fahrzeuge/FZ9/fz9_202606.xlsx?__blob=publicationFile&v=3) |
| 2026-07 | 577,139 | 25,980 | [FZ 9](https://www.kba.de/SharedDocs/Downloads/DE/Statistik/Fahrzeuge/FZ9/fz9_202607.xlsx?__blob=publicationFile&v=3) |
| 2026-08 | 502,435 | 26,769 | [FZ 9](https://www.kba.de/SharedDocs/Downloads/DE/Statistik/Fahrzeuge/FZ9/fz9_202608.xlsx?__blob=publicationFile&v=3) |
| 2026-09 | 533,447 | 30,738 | [FZ 9](https://www.kba.de/SharedDocs/Downloads/DE/Statistik/Fahrzeuge/FZ9/fz9_202609.xlsx?__blob=publicationFile&v=3) |
| 2026-10 | 540,596 | 33,111 | [FZ 9](https://www.kba.de/SharedDocs/Downloads/DE/Statistik/Fahrzeuge/FZ9/fz9_202610.xlsx?__blob=publicationFile&v=3) |
| 2026-11 | 514,450 | 28,242 | [FZ 9](https://www.kba.de/SharedDocs/Downloads/DE/Statistik/Fahrzeuge/FZ9/fz9_202611.xlsx?__blob=publicationFile&v=3) |

September's original 620,366 was the total for all motor vehicles, not Pkw. Used/new comparisons use the existing new-registration feed (which has its own source and revision policy).

**Missing/revised data:** A validated FZ 9.1 monthly total can advance even without a split. The schema v2 monthly status records `total` and `split` separately, the exact source URL and last successful validation timestamp for each, and a source issue if a recheck fails. `validated` means revalidated successfully; `retained` means an earlier validated observation is preserved because the current recheck failed. Unverified legacy totals are not displayed. A retained split must have its original, unchanged reconciled denominator and counts; a changed total invalidates the old split until it is validated again. Missing/invalidated splits stay blank in charts. Missing new registrations and incomplete YTD comparisons are N/A rather than zero.

The automatic updater rechecks seven recent months and retries older missing, unverified or retained observations. The expected coverage is checked month by month starting January 2026. Until the 20th of each month, the previous month's detailed workbook is allowed to be late (a local grace-period policy, not an official KBA publication deadline). Already observed totals without splits still generate warnings. The dataset distinguishes `checked_at` (attempted source check) and `updated_at` (data series changed). For an explicit historical recheck: `python scripts/update_data.py --data-dir data --used-from 2026-01 --verbose`. Source warning metadata can coexist with a successful workflow so safe partial data remains publishable.

**CI:** Pull requests run offline importer, dataset and frontend checks via `.github/workflows/validate-pr.yml`; no repository writes or Pages deployment. The existing production workflow runs only on main, schedule or manual dispatch.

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

Every automated source is parsed into a temporary representation first. The updater applies sanity checks before replacing the JSON dataset. If the source is missing, blocked, revised into an unknown layout, or produces implausible values, previous known-good observations remain live where still consistent and `metadata.json` records a warning; FZ 9 partial imports follow the policy above.

### BAFA import and December 2026 audit

The importer uses the **Berichtsmonat** column in **Entwicklung der Inlandsablieferungen** (not refinery output, raw gasoline, the prior-year column or year-to-date totals). BAFA renamed *Ottokraftstoff* to *Motorenbenzin* in 2026. A report that leaves a cell blank does not supersede a previously documented value; an unsupported value is never used to fill the gap.

- 2025 diesel: BAFA revised monthly reports, section 6 (e.g. [July](https://www.bafa.de/SharedDocs/Downloads/DE/Energie/Mineraloel/moel_amtliche_daten_2025_07.pdf?__blob=publicationFile&v=2#page=8) and [December](https://www.bafa.de/SharedDocs/Downloads/DE/Energie/Mineraloel/moel_amtliche_daten_2025_12.pdf?__blob=publicationFile&v=2#page=8)). January–September petrol uses the prior release values in the site's historical fallback, except May which uses the corresponding prior-year column in the May 2026 report. July and August petrol were cross-checked against the BAFA releases dated 24 November 2025 (1,603,858 and 1,509,799 tonnes); the newer PDFs withhold the petrol cells. October–December 2025 petrol remains blank.
- 2026 checked months: BAFA reports [April](https://docs.publicnow.com/viewDoc?filename=99421%5CEXT%5C916C2762BFC0757CA28D7A2975C0C9EB8760D635_2369B02B8902BEC77409A35632B7A25E3D07579C.PDF#page=8), [May](https://docs.publicnow.com/viewDoc?filename=99421%5CEXT%5C913C595989F7811146F931AD82BA693553192E9E_0802BCAD16F3015330F8C6C1826BA98ABC22E189.PDF#page=8), and [June](https://docs.publicnow.com/viewDoc?filename=99421%5CEXT%5CCBA2CAE0C2E530E614544B36D3DC4334D293829B_097485AF8556223B29BD8DC898C94CCBF97921E9.PDF#page=8), mirrored by Public Technologies. Other 2026 observations were not verified in this audit. The BAFA archive returned HTTP 403, so discovery of later direct BAFA documents could not be verified end to end.
