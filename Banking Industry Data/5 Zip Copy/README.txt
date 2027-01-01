BANKING INDUSTRY DATA - how this folder is arranged (27-Nov-2026)

BANKING UPDATE - NO TYPING NEEDED
    1. Download from https://www.rbi.org.in and leave in Downloads:
         'Lending and Deposit Rates of Scheduled Commercial Banks'   (Excel)
         'Sectoral Deployment of Bank Credit'                       (Excel)
         "Scheduled Banks' Statement of Position in India"          (PDF, every fortnight)
    2. Close the Excel workbooks and the report.
    3. Double-click 'Update Banking.bat' in this folder. Files can be added over several days;
       the new report is made once the rates and sectoral files for the same month are both in.
    4. Ask Claude to write the new title and text before the report is sent.

NBFC MONTHLY UPDATE - NO TYPING NEEDED
    1. Download the new month's Excel 'Statement' from
       https://www.rbi.org.in/scripts/Data_Sectoral_Deployment_NBFC.aspx
       (and, for the bank comparison, RBI's 'Sectoral Deployment of Bank Credit' Excel file).
       Leave them in Downloads.
    2. Close the Excel workbooks and the report.
    3. Double-click 'Update NBFC.bat' in this folder.
    4. Ask Claude to write the new title and text before the report is sent.

1 Master Workbooks
    SCB Fortnightly data.xlsx               old fortnightly workbook, typed by hand; the deck no longer reads it
    SCB Fortnightly data (new).xlsx         bank credit, deposits, CD ratio, filled from RBI statements
    Gross Bank Credit by Major Sectors.xlsx old sectoral workbook, typed by hand; the deck no longer reads it
    Gross Bank Credit by Major Sectors (new).xlsx
                                            sector and industry credit: same history, new months from RBI files
    Banks MCLR.xlsx                         old rates workbook, typed by hand; the deck no longer reads it
    Banks MCLR (new).xlsx                   lending, deposit and MCLR rates, filled from the RBI file
    NBFC Credit by Sector.xlsx              NBFC and HFC credit by sector, and the comparison with banks

2 RBI Source Data          (save every new RBI download here)
    Inbox                     drop RBI downloads here (rates file, fortnightly statement PDF or
                              sectoral credit file, NBFC credit file), then run the matching refresh script
    Fortnightly Statements    name: YYYY-MM-DD SCB Statement.pdf      date = "position as on"
    Sectoral Credit           name: YYYY-MM-DD Sectoral Credit.xlsx   date = month-end of the data
    NBFC Credit               name: YYYY-MM-DD NBFC Credit.xlsx       date = month-end of the data
    Lending and Deposit Rates name: YYYY-MM Lending and Deposit Rates.xlsx
                              month = latest MCLR month in the file (the RBI release month)

3 Monthly Reports
    Released                  reports that went out
    Drafts and Unreleased     everything else, including November and December 2026

4 Tools
    refresh_rates.py          refreshes "Banks MCLR (new).xlsx" from the RBI file in the Inbox
                              Close the workbook first, then run:
                              python "D:\AI Work\Banking Industry Data\4 Tools\refresh_rates.py"
    refresh_fortnightly.py    refreshes "SCB Fortnightly data (new).xlsx" from the statement in the Inbox
                              Close the workbook first, then run:
                              python "D:\AI Work\Banking Industry Data\4 Tools\refresh_fortnightly.py"
    refresh_sectoral.py       refreshes "Gross Bank Credit by Major Sectors (new).xlsx" from the file
                              in the Inbox. Close the workbook first, then run:
                              python "D:\AI Work\Banking Industry Data\4 Tools\refresh_sectoral.py"
    update_deck_charts.py     puts the latest charts and MCLR tables into a monthly deck;
                              the text is not changed. Close the deck first. To start a new month:
                              python "D:\AI Work\Banking Industry Data\4 Tools\update_deck_charts.py" "Monthly Banking Trend January 2027.pptx" --from "Monthly Banking Trend December 2026.pptx"
                              Leave out --from to update a deck that already exists.
    refresh_nbfc.py           refreshes "NBFC Credit by Sector.xlsx" from RBI's NBFC files in the Inbox
                              (Excel 'Statement' link on each release at
                              https://www.rbi.org.in/scripts/Data_Sectoral_Deployment_NBFC.aspx).
                              Run it AFTER refresh_sectoral.py, so the bank comparison is current:
                              python "D:\AI Work\Banking Industry Data\4 Tools\refresh_nbfc.py"
    update_nbfc_deck.py       puts the latest charts and the summary table into the NBFC deck;
                              the text is not changed. Close the deck first. To start a new month:
                              python "D:\AI Work\Banking Industry Data\4 Tools\update_nbfc_deck.py" "Monthly NBFC Trend January 2027.pptx" --from "Monthly NBFC Trend December 2026.pptx"

NBFC data: RBI's monthly releases start with May 2026. Each file also shows the same month one and two
years earlier and the last two Marches, so Nov-25 to Feb-26 and Apr-26 have no figures.
Where a later file shows an earlier date differently, it is listed on the workbook's 'Restated' tab (the
October 2026 file moved some lending from other loans to commercial real estate).

Files marked "RBI Bulletin copy" or "RBI website copy" hold figures copied from RBI web pages; they are not RBI downloads.

Source files not found when arranged:
    Rates files: 2020-10, 2024-08, 2025-10, 2025-11, 2026-02, and 2026-08 to 2026-10
    Sectoral files: 2020-03, 2020-04, 2025-02
    "November 2025" held the same data as December 2025, and "October 2020" the same file as November 2020.
