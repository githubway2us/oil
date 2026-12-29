#!/usr/bin/env python3
"""
ระบบจัดการข้อมูลปั๊ม-สาขา + Dashboard สรุปยอด  (Flask + SQLite)
รัน:  pip install -r requirements.txt   แล้ว   python app.py
เปิดเบราว์เซอร์ที่ http://127.0.0.1:5000

ตัวแปรแวดล้อม (ไม่บังคับ):
  SECRET_KEY=...      คีย์สำหรับ session/flash
  FLASK_DEBUG=1       เปิดโหมด debug (ห้ามใช้บนเครื่องที่คนอื่นเข้าถึงได้)
  HOST=0.0.0.0        เปิดให้เครื่องอื่นในวงแลนเข้าได้
  PORT=5000
"""
import io
import os
import re
import sqlite3
from collections import Counter, defaultdict
from datetime import datetime

from flask import (Flask, flash, g, redirect, render_template_string, request,
                   send_file, url_for)
from jinja2 import DictLoader
from openpyxl import Workbook, load_workbook
from openpyxl.styles import Alignment, Font, PatternFill

BASE_DIR = os.path.dirname(os.path.abspath(__file__))
DB_PATH = os.path.join(BASE_DIR, "stations.db")

app = Flask(__name__)
app.secret_key = os.environ.get("SECRET_KEY") or "change-me-please"

# ----------------------------------------------------------------------------
# ข้อมูลอ้างอิง
# ----------------------------------------------------------------------------
REGIONS = {
    "กรุงเทพฯ และปริมณฑล": "กรุงเทพมหานคร นนทบุรี ปทุมธานี สมุทรปราการ นครปฐม สมุทรสาคร",
    "ภาคกลาง": "พระนครศรีอยุธยา อ่างทอง ลพบุรี สิงห์บุรี ชัยนาท สระบุรี นครนายก สุพรรณบุรี สมุทรสงคราม",
    "ภาคตะวันออก": "ชลบุรี ระยอง จันทบุรี ตราด ฉะเชิงเทรา ปราจีนบุรี สระแก้ว",
    "ภาคตะวันตก": "ราชบุรี กาญจนบุรี เพชรบุรี ประจวบคีรีขันธ์ ตาก",
    "ภาคเหนือ": "เชียงใหม่ เชียงราย ลำปาง ลำพูน แม่ฮ่องสอน พะเยา แพร่ น่าน อุตรดิตถ์ สุโขทัย พิษณุโลก พิจิตร กำแพงเพชร นครสวรรค์ อุทัยธานี เพชรบูรณ์",
    "ภาคตะวันออกเฉียงเหนือ": "นครราชสีมา บุรีรัมย์ สุรินทร์ ศรีสะเกษ อุบลราชธานี ยโสธร ชัยภูมิ อำนาจเจริญ บึงกาฬ หนองบัวลำภู ขอนแก่น อุดรธานี เลย หนองคาย มหาสารคาม ร้อยเอ็ด กาฬสินธุ์ สกลนคร นครพนม มุกดาหาร",
    "ภาคใต้": "นครศรีธรรมราช กระบี่ พังงา ภูเก็ต สุราษฎร์ธานี ระนอง ชุมพร สงขลา สตูล ตรัง พัทลุง ปัตตานี ยะลา นราธิวาส",
}
PROV2REGION = {p: r for r, ps in REGIONS.items() for p in ps.split()}
ALL_PROVINCES = sorted(PROV2REGION)
PALETTE = ["#2f5bd6", "#0ea5a4", "#8b5cf6", "#f59e0b", "#ec4899", "#16a34a", "#64748b", "#ef4444"]

FIELDS = ["code", "name", "address", "subdistrict", "district", "province",
          "postcode", "phone", "credit", "fleetcard", "sheet", "latitude", "longitude"]
LABELS = {
    "code": "รหัส", "name": "ชื่อปั๊ม-สาขา", "address": "ที่อยู่",
    "subdistrict": "ตำบล/แขวง", "district": "อำเภอ/เขต", "province": "จังหวัด",