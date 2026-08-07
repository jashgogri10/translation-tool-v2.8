"""
config.py — Path constants that work in both normal and portable mode.

Normal mode:  app runs from translation_tool/ directly
Portable mode: app.py is in TranslationTool_Portable/app/
               uploads/, outputs/ etc. are in TranslationTool_Portable/
"""
import os
import sys

# Detect which mode we're running in
_this_file = os.path.abspath(__file__)
_this_dir  = os.path.dirname(_this_file)

# If we're inside a subfolder called "app", the data dirs are one level up
if os.path.basename(_this_dir).lower() == "app":
    BASE_DIR = os.path.dirname(_this_dir)
else:
    BASE_DIR = _this_dir

UPLOADS_DIR  = os.path.join(BASE_DIR, "uploads")
OUTPUTS_DIR  = os.path.join(BASE_DIR, "outputs")
LOGS_DIR     = os.path.join(BASE_DIR, "logs")
RULES_DIR    = os.path.join(_this_dir, "rules")   # rules stay with app code
GLOSSARY_DIR = os.path.join(BASE_DIR, "glossary")
TEMP_DIR     = os.path.join(BASE_DIR, "temp")
COMPARE_DIR  = os.path.join(BASE_DIR, "compare_output")

for d in [UPLOADS_DIR, OUTPUTS_DIR, LOGS_DIR,
          GLOSSARY_DIR, TEMP_DIR, COMPARE_DIR,
          os.path.join(OUTPUTS_DIR, "processed_docs"),
          os.path.join(OUTPUTS_DIR, "reports")]:
    os.makedirs(d, exist_ok=True)

APP_TITLE   = "Translation Target Detection Engine"
APP_VERSION = "2.7"
APP_PORT    = 8501
