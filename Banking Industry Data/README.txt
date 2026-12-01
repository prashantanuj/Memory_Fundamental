BANKING INDUSTRY DATA - how this folder is arranged (27-Nov-2026)

1 Master Workbooks
    SCB Fortnightly data.xlsx               old fortnightly workbook, typed by hand; the deck no longer reads it
    SCB Fortnightly data (new).xlsx         bank credit, deposits, CD ratio, filled from RBI statements
    Gross Bank Credit by Major Sectors.xlsx old sectoral workbook, typed by hand; the deck no longer reads it
    Gross Bank Credit by Major Sectors (new).xlsx
                                            sector and industry credit: same history, new months from RBI files
    Banks MCLR.xlsx                         old rates workbook, typed by hand; the deck no longer reads it
    Banks MCLR (new).xlsx                   lending, deposit and MCLR rates, filled from the RBI file

2 RBI Source Data          (save every new RBI download here)
    Inbox                     drop RBI downloads here (rates file, fortnightly statement PDF or
                              sectoral credit file), then run the matching refresh script
    Fortnightly Statements    name: YYYY-MM-DD SCB Statement.pdf      date = "position as on"
    Sectoral Credit           name: YYYY-MM-DD Sectoral Credit.xlsx   date = month-end of the data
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

Files marked "RBI Bulletin copy" or "RBI website copy" hold figures copied from RBI web pages; they are not RBI downloads.

Source files not found when arranged:
    Rates files: 2020-10, 2024-08, 2025-10, 2025-11, 2026-02, and 2026-08 to 2026-10
    Sectoral files: 2020-03, 2020-04, 2025-02
    "November 2025" held the same data as December 2025, and "October 2020" the same file as November 2020.
