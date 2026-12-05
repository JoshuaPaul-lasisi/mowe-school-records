# Debbyfield Schools Records

A simple record system for Debbyfield Schools, Mowe, Ogun State. It is one web page. It works in any browser (Chrome, Edge, Firefox) on a computer or phone, and it works without internet once opened.

## What it keeps

- Students: bio data, class, parent contacts, status
- Staff: role, phone, salary, bank details
- Fees and payments: every payment, with a printable receipt and a list of who is owing
- Attendance: tick the class register each day
- Results: enter scores for a whole class at once, print report cards with position in class
- Expenses: money the school spends
- Store items: furniture, books, equipment
- Notes and events: meetings, visitors, incidents

## How to open it

Option 1, online: once GitHub Pages is turned on for this repository (Settings, Pages, deploy from the main branch), open https://joshuapaul-lasisi.github.io/mowe-school-records/ and bookmark it.

Option 2, offline: download `index.html` from this page (green "Code" button, then "Download ZIP"), unzip it, and double-click `index.html`.

## First time setup

1. Open "Settings and backup". Type the school name, address, current session and term.
2. Type the school fees for each class.
3. Add students and staff.

## Where the records are saved

The records are saved in a Google Sheet in the school's Gmail account. Every computer and phone connected to it sees the same records, and staff can open the sheet to read them. The setup steps are in `docs/Google Sheets setup guide.docx` and on the page under Settings and backup.

Until a computer is connected, it keeps records inside its browser only. The top right corner of the page always says which: "Saved to Google Sheets" or "Saved on this computer only".

If the internet goes off, keep working. Changes wait on the computer and are sent when the internet comes back.

A backup file (Settings and backup) is still a good extra copy once a month.

## Changing the system

The page is `index.html`. The Google Sheets script is `google-sheets/Code.gs`, and a copy of it sits at the bottom of `index.html` (the block with id `gsCode`) so the page can copy it for setup. Keep the two the same.
