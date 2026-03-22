Just a quick file to help me download all teh manuals for the sets I have. 
Simple Python - using for memory refresh and learning. 

You need a Bricklink API key 

Does a look up from an xls spreadsheet 
Checks the sets name
Checks the location of the pdf file(s)

Downloads the pdf file(s) and names them with the set name

LEGO Manual Downloader
======================
Reads product codes from an Excel spreadsheet and downloads building
instruction PDFs from lego.com into an output folder.

Usage:
    python lego_manual_downloader.py <spreadsheet.xlsx> --api-key YOUR_KEY [options]

Options:
    --api-key   Brickset API key (free at brickset.com/tools/webservices/requestkey)  [REQUIRED]
    --column    Column name (or index) that contains product codes  [default: auto-detect]
    --sheet     Sheet name or index to read                         [default: 0]
    --out-dir   Folder to save downloaded PDFs                      [default: ./lego_manuals]
    --delay     Seconds to wait between requests                    [default: 1.0]
"""
