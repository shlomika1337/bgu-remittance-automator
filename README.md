# BGU Donation Data Automation Pipeline

A multi-stage automation pipeline I built in 2022 for the development office at Ben-Gurion University. It processes the monthly donation-remittance spreadsheets sent by the Canadian and American associate organizations (CABGU and AABGU) and drives them into the university's Salesforce-based donor CRM (internally called SuperTUT).

I did this in three stages. First, I re-engineered the office's manual donation-processing workflow into a systematic, repeatable procedure, replacing an ad-hoc process with a streamlined one built around sophisticated Excel lookups I designed (nested soft-credit relinking, multi-report Salesforce ID resolution, and format-string fixes for zip codes and dates). Second, I wrote that procedure up as a formal runbook so it could be run reliably by someone other than me. Third, I automated the whole procedure end-to-end in the Python pipeline in this repository.

The manual process this replaced was slow and error-prone, and a single mistake in a live financial system could create duplicate donors, credit a gift to the wrong person, or misallocate money to the wrong budget. The pipeline removed that risk and replaced a full-time manual role.

## Note on authorship and dates

This code was written by hand in 2022, before AI coding assistants were capable of producing sensible code of this kind. Everything here, including the header-matching logic, the field validators, and the generated Excel formulas, was written manually. The style reflects that: no external code generation, just a working tool built to solve a real problem.

The files here are the latest versions I still had (recovered from email). A later iteration went further and added browser automation to download the required Salesforce reference exports (the donor and account ID files) automatically through Chrome, removing another manual step. That version was lost, so this repository documents the pipeline up to the stage before that automation was added.

## The pipeline

**Stage 1 - Clean, validate, and prepare for upload.**
Ingests the raw remittance files, fixes human errors and inconsistent formatting, validates and normalizes every record, resolves each donor's Salesforce ID with generated lookup formulas, and produces clean files ready to be uploaded into the CRM through Salesforce DataLoader.

**Stage 2 - Post and link inside the CRM.**
Runs after the Stage 1 data has been uploaded. Marks records as posted, applies the operator-supplied Associate Transfer ID and payment date, and computes the financial split between the associate organization and BGU, carrying each gift's charge percentage forward from the Stage 1 file.

## Stage 1 in detail

Given a folder of raw monthly remittance files and a set of reference exports from the CRM, Stage 1:

- Detects whether each file is a Canadian (CABGU) or American (AABGU) remittance and applies the correct format and business rules, since the two differ.
- Renames and reformats the reference exports (donor and account ID files, and the fund list) so their key columns line up for lookups, and builds a list of fund codes that appear more than once in the CRM so duplicates can be flagged.
- Strips styling, merged cells, frozen panes, and junk rows and columns to normalize inconsistent spreadsheets into a predictable shape.
- Locates the header row and maps each column to a canonical field name using an editable synonym dictionary held in an external text file, so it keeps working when the upstream format changes month to month. When a field is missing entirely (some months omit certain columns), it inserts an empty column and rebuilds the mapping.
- Validates and normalizes every record: zip and postal codes, phone numbers, emails, donor types, address types, gift dates (including day/month swaps), gift amounts, and narratives. Safe fixes are applied automatically and recorded; anything questionable is flagged for a human.
- Reconciles soft-credit records against the main gift sheet.
- Generates the Excel VLOOKUP formulas that resolve each donor's Salesforce ID against four reference exports. It also writes a SF_LASTNAME lookup and a SF_CHECK column that compares the looked-up last name against the last name in the file and reports TRUE, FALSE, or NONE so the operator can catch mismatches and missing donors before upload.
- Writes a Salesforce DataLoader field-mapping file (.sdl) so the cleaned data can be imported directly.
- Produces a colour-coded review sheet and a per-run log so a non-technical operator can see exactly what changed and what needs attention.

## Stage 2 in detail

- Finds the Stage 2 report and the corresponding Stage 1 output in the folder.
- Probes the output file for write access before doing any work, so it fails fast with a clear message if the file is open in Excel.
- Prompts the operator for the two live values it needs: the Salesforce Associate Transfer ID and the payment date.
- Builds a lookup from the Stage 1 file mapping each gift ID to its charge-to-associate percentage, and uses it to fill each record. If the Stage 1 file is missing, it falls back to an Excel array formula with placeholders for the operator to complete manually.
- Marks each record as posted and computes the split as Excel formulas: charge to BGU (1 minus charge to associate), net to BGU (charge to BGU times amount), and a flag for gifts that remain entirely with the associate.
- Writes a clean, formatted output ready for the next step in Salesforce.

## Colour flags in the Stage 1 output

- **Green**: an automatic fix was applied to this cell.
- **Yellow**: pay attention, please review this value.
- **Red**: needs manual attention, may cause a failed or incorrect upload.
- **Blue**: value was replaced using the soft-credit sheet (American files only).

## Design notes

Both stages were built for a non-technical end user who could not debug a stack trace, so they lean heavily on defensive programming:

- Auto-install the one dependency (openpyxl) and fall back to writing an install.bat if that fails.
- Retry or fail fast with clear messages when an output file is locked open in Excel, instead of crashing.
- Wrap each record in its own error handling so one bad row logs a note and the run continues.
- Prompt for live identifiers (such as the Salesforce Associate Transfer ID) at runtime rather than hardcoding them.
- Stage 1 gates the final save behind a validation keyword to force the operator to read the instructions first.

## Tech

- Python
- openpyxl for reading and writing .xlsx
- Generated Excel formulas and a Salesforce DataLoader .sdl mapping file

## What I would do differently now

This is 2022 code and it solved a real problem well, but I have learned a lot since. If I rewrote it today I would:

- Replace bare except blocks with specific exception types.
- Model records and worksheets as classes instead of passing raw cells and using module-level globals.
- Replace the O(n^2) duplicate gift-ID scan in Stage 1 with a hash-based single pass.
- Strengthen the field validators (the email check in particular is minimal) and cover them with unit tests.
- Add type hints and docstrings, and separate the business rules from the spreadsheet I/O so the logic could be tested without Excel.

I keep the original code here rather than cleaning it up, because it is an honest snapshot of a pipeline that ran in production and did the work of a full-time role.

## Note

Field names and internal identifiers in this code refer to Ben-Gurion University's donor CRM. No donor data is included in this repository.
