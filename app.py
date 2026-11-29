import ast
import io
import json
import os
import random
import re
import threading
import urllib.request
from fractions import Fraction

from flask import Flask, abort, jsonify, render_template, request, send_file

try:
    from pptx import Presentation
    from pptx.dml.color import RGBColor
    from pptx.enum.shapes import MSO_SHAPE
    from pptx.enum.text import MSO_ANCHOR, PP_ALIGN
    from pptx.oxml import parse_xml
    from pptx.util import Inches, Pt
    HAS_PPTX = True
except Exception:
    HAS_PPTX = False

app = Flask(__name__)
BASE_DIR = os.path.dirname(os.path.abspath(__file__))
RESULTS_FILE = os.path.join(BASE_DIR, "results.json")
LOCK = threading.Lock()

# ---------------------------------------------------------------- alifbo
def to_new_latin(s):
    s = re.sub(r"([oOgG])['‘ʻ’]", lambda m: {"o": "ö", "O": "Ö", "g": "ğ", "G": "Ğ"}[m.group(1)], s)
    s = s.replace("sh", "ş").replace("Sh", "Ş").replace("SH", "Ş")
    return s.replace("ch", "ç").replace("Ch", "Ç").replace("CH", "Ç")

