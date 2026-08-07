=============================================================
 TRANSLATION TARGET DETECTION ENGINE
 Version 1.1 — V2 Chapter Manuscript
=============================================================

QUICK START
-----------
1. Run INSTALL_FIRST_TIME.bat  (only once)
2. Run START_TOOL.bat          (every time)
3. Browser opens automatically at http://localhost:8501
4. Upload your DOCX manuscript
5. Select "V2 Chapter Manuscript"
6. Click Process
7. Download the highlighted DOCX

REQUIREMENTS
------------
- Windows 10 or 11
- Python 3.11 or newer (https://python.org)
  [Check "Add Python to PATH" during install]
- Internet connection for first-time dependency install only

WHAT GETS HIGHLIGHTED
---------------------
Only translation-target VALUES inside green cells (shade #D9EAD3):
  - Section Title, Subsection Title, Tab Title
  - Asset Title, Library Blurb, Pull Quote
  - Hero Caption, Caption
  - Question / Prompt, Answers, Explanations
  - Student Instructions, Directions
  - Sample Answer, Term, Title, Author, Date, etc.

WHAT IS NEVER HIGHLIGHTED
--------------------------
  - Field labels (e.g. "Hero Caption:" label)
  - Metadata: Page ID, Asset ID, Asset Type, SE/TE Attributes
  - Blue instructional text
  - Hyperlinks / reference codes
  - Style markers (Text Style - Body Text, etc.)
  - Non-green cells

FILE LOCATIONS
--------------
  uploads/   — uploaded DOCX files
  outputs/   — highlighted output files
  logs/      — processing logs with timestamps
  rules/     — SOP rule JSON files (editable)

HIGHLIGHT COLOR
---------------
Cyan — matching the reference standard for V2 manuscripts.

SOP STATUS
----------
  ✅ V2 Chapter Manuscript   — ACTIVE
  🔜 V1 Chapter Manuscript   — Coming Soon
  🔜 Hotspot                 — Coming Soon
  🔜 Echo                    — Coming Soon

=============================================================
