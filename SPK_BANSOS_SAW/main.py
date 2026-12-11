# -*- coding: utf-8 -*-
"""
SPK BANSOS - Professional Desktop Application
Framework: PySide6 | Database: MySQL (XAMPP) | Method: Simple Additive Weighting
Run: python main.py
Create first administrator: python main.py --create-admin
"""
from __future__ import annotations
import os, sys, json, math, csv, traceback, getpass
from datetime import datetime
from pathlib import Path

try:
    from PySide6.QtCore import Qt, QTimer, QPropertyAnimation, QEasingCurve, QSize
    from PySide6.QtGui import QColor, QFont, QAction, QIcon
    from PySide6.QtWidgets import (
        QApplication, QMainWindow, QWidget, QFrame, QLabel, QPushButton, QLineEdit,
        QVBoxLayout, QHBoxLayout, QGridLayout, QFormLayout, QStackedWidget,
        QTableWidget, QTableWidgetItem, QHeaderView, QAbstractItemView, QComboBox,
        QSpinBox, QDoubleSpinBox, QTextEdit, QDialog, QDialogButtonBox, QMessageBox,
        QFileDialog, QCheckBox, QScrollArea, QSplitter, QProgressBar, QMenu,
        QToolButton, QSizePolicy, QTableView, QGroupBox, QTabWidget, QStatusBar
    )
    import mysql.connector
    from mysql.connector import Error
    import pandas as pd
    import numpy as np
    import bcrypt
    from matplotlib.backends.backend_qtagg import FigureCanvasQTAgg as FigureCanvas
    from matplotlib.figure import Figure
    from openpyxl import Workbook
    from reportlab.lib import colors
    from reportlab.lib.pagesizes import A4, landscape
    from reportlab.platypus import SimpleDocTemplate, Table, TableStyle, Paragraph, Spacer
    from reportlab.lib.styles import getSampleStyleSheet
except ImportError as exc:
    print(f"Library belum lengkap: {exc}")
    print("Jalankan: python -m pip install -r requirements.txt")
    raise

APP_NAME = "SAW BANSOS"
DB_CONFIG = {
    "host": os.getenv("BANSOS_DB_HOST", "127.0.0.1"),
    "port": int(os.getenv("BANSOS_DB_PORT", "3306")),
    "user": os.getenv("BANSOS_DB_USER", "root"),
    "password": os.getenv("BANSOS_DB_PASSWORD", ""),
    "database": os.getenv("BANSOS_DB_NAME", "spk_bansos_saw"),
}
C = {
    "primary": "#00CED1", "primary_dark": "#009FA3", "navy": "#142B3B",
    "navy2": "#1D3A4D", "bg": "#F3F7FA", "white": "#FFFFFF",
    "text": "#172B3A", "muted": "#718493", "line": "#E3EAF0",
    "success": "#20A779", "warning": "#E6A23C", "danger": "#E45B65",
    "soft_teal": "#E6FAFA", "soft_blue": "#EAF2F8"
}
CRITERIA_DEFAULTS = [
    ("C1","Umur","benefit",0.08), ("C2","Pekerjaan","benefit",0.12),
    ("C3","Status Perkawinan","benefit",0.06), ("C4","Desil","benefit",0.18),
    ("C5","Kondisi Rumah","benefit",0.13), ("C6","Jumlah Tanggungan","benefit",0.10),
    ("C7","Pendapatan","benefit",0.15), ("C8","Pendidikan","benefit",0.05),
    ("C9","Disabilitas","benefit",0.08), ("C10","Aset","benefit",0.05),
]
SCALES = {
    "C1": {"<18 tahun":4, "18-40 tahun":2, "41-60 tahun":3, ">60 tahun":5},
    "C2": {"Tidak bekerja":5, "Buruh harian":4, "Pekerja informal":3, "Wiraswasta":2, "Pegawai tetap":1},
    "C3": {"Belum menikah":2, "Menikah":3, "Cerai hidup":4, "Cerai mati":5},
    "C4": {f"Desil {i}": max(1,11-i) for i in range(1,11)},
    "C5": {"Tidak layak":5, "Kurang layak":4, "Cukup layak":2, "Layak":1},
    "C7": {"Di bawah Rp500.000":5, "Rp500.000-Rp1.000.000":4, "Rp1.000.001-Rp2.000.000":3, "Rp2.000.001-Rp3.000.000":2, "Di atas Rp3.000.000":1},
    "C8": {"Tidak sekolah":5, "SD":4, "SMP":3, "SMA/SMK":2, "Diploma":1, "Sarjana":1},
    "C9": {"Tidak ada":1, "Ada disabilitas":5},
    "C10": {"Tidak memiliki aset produktif":5, "Memiliki aset terbatas":4, "Memiliki aset sedang":2, "Memiliki aset tinggi":1},
}
FIELD_CRITERIA = {"C1":"umur","C2":"pekerjaan","C3":"status_perkawinan","C4":"desil","C5":"kondisi_rumah",
                  "C6":"tanggungan","C7":"pendapatan","C8":"pendidikan","C9":"disabilitas","C10":"aset"}

SCHEMA = [
"""CREATE TABLE IF NOT EXISTS users (
 id INT AUTO_INCREMENT PRIMARY KEY, nama_lengkap VARCHAR(150) NOT NULL,
 username VARCHAR(60) NOT NULL UNIQUE, email VARCHAR(150) NOT NULL UNIQUE,
 password_hash VARCHAR(255) NOT NULL, role ENUM('administrator','operator') NOT NULL DEFAULT 'operator',
 aktif TINYINT(1) NOT NULL DEFAULT 1, created_at TIMESTAMP DEFAULT CURRENT_TIMESTAMP
) ENGINE=InnoDB DEFAULT CHARSET=utf8mb4""",
"""CREATE TABLE IF NOT EXISTS kriteria (
 id INT AUTO_INCREMENT PRIMARY KEY, kode VARCHAR(10) NOT NULL UNIQUE, nama VARCHAR(100) NOT NULL,
 jenis VARCHAR(20) NOT NULL DEFAULT 'benefit', bobot DECIMAL(10,6) NOT NULL DEFAULT 0,
 aktif TINYINT(1) NOT NULL DEFAULT 1
) ENGINE=InnoDB DEFAULT CHARSET=utf8mb4""",
"""CREATE TABLE IF NOT EXISTS calon_penerima (
 id INT AUTO_INCREMENT PRIMARY KEY, nama VARCHAR(150) NOT NULL, nik VARCHAR(16) NOT NULL UNIQUE,
 alamat TEXT NOT NULL, umur INT NOT NULL, pekerjaan VARCHAR(80) NOT NULL,
 status_perkawinan VARCHAR(40) NOT NULL, desil VARCHAR(20) NOT NULL,
 kondisi_rumah VARCHAR(40) NOT NULL, tanggungan INT NOT NULL,
 pendapatan VARCHAR(80) NOT NULL, pendidikan VARCHAR(40) NOT NULL,
 disabilitas VARCHAR(40) NOT NULL, aset VARCHAR(80) NOT NULL,
 created_at TIMESTAMP DEFAULT CURRENT_TIMESTAMP, updated_at TIMESTAMP NULL DEFAULT NULL
) ENGINE=InnoDB DEFAULT CHARSET=utf8mb4""",
"""CREATE TABLE IF NOT EXISTS pengaturan_aplikasi (
 id INT AUTO_INCREMENT PRIMARY KEY, nama_pengaturan VARCHAR(100) NOT NULL UNIQUE,
 nilai LONGTEXT NOT NULL, updated_at TIMESTAMP DEFAULT CURRENT_TIMESTAMP ON UPDATE CURRENT_TIMESTAMP
) ENGINE=InnoDB DEFAULT CHARSET=utf8mb4""",
"""CREATE TABLE IF NOT EXISTS aktivitas_log (
 id INT AUTO_INCREMENT PRIMARY KEY, user_id INT NULL, aktivitas VARCHAR(150) NOT NULL,
 detail TEXT, created_at TIMESTAMP DEFAULT CURRENT_TIMESTAMP,
 CONSTRAINT fk_log_user FOREIGN KEY(user_id) REFERENCES users(id) ON DELETE SET NULL
) ENGINE=InnoDB DEFAULT CHARSET=utf8mb4""",
"""CREATE TABLE IF NOT EXISTS hasil_perhitungan (
 id INT AUTO_INCREMENT PRIMARY KEY, dihitung_oleh INT NULL, jumlah_alternatif INT NOT NULL DEFAULT 0,
 catatan VARCHAR(255), created_at TIMESTAMP DEFAULT CURRENT_TIMESTAMP,
 CONSTRAINT fk_hasil_user FOREIGN KEY(dihitung_oleh) REFERENCES users(id) ON DELETE SET NULL
) ENGINE=InnoDB DEFAULT CHARSET=utf8mb4""",
"""CREATE TABLE IF NOT EXISTS detail_perhitungan (
 id INT AUTO_INCREMENT PRIMARY KEY, hasil_id INT NOT NULL, calon_id INT NOT NULL,
 nilai_preferensi DECIMAL(14,8) NOT NULL, ranking INT NOT NULL, status_rekomendasi VARCHAR(60) NOT NULL,
 CONSTRAINT fk_detail_hasil FOREIGN KEY(hasil_id) REFERENCES hasil_perhitungan(id) ON DELETE CASCADE,
 CONSTRAINT fk_detail_calon FOREIGN KEY(calon_id) REFERENCES calon_penerima(id) ON DELETE CASCADE
) ENGINE=InnoDB DEFAULT CHARSET=utf8mb4""",
"""CREATE TABLE IF NOT EXISTS detail_matriks (
 id INT AUTO_INCREMENT PRIMARY KEY, hasil_id INT NOT NULL, calon_id INT NOT NULL,
 kode_kriteria VARCHAR(10) NOT NULL, nilai_awal DECIMAL(14,6) NOT NULL,
 nilai_normalisasi DECIMAL(14,8) NOT NULL,
 CONSTRAINT fk_matriks_hasil FOREIGN KEY(hasil_id) REFERENCES hasil_perhitungan(id) ON DELETE CASCADE,
 CONSTRAINT fk_matriks_calon FOREIGN KEY(calon_id) REFERENCES calon_penerima(id) ON DELETE CASCADE
) ENGINE=InnoDB DEFAULT CHARSET=utf8mb4""",
"""CREATE TABLE IF NOT EXISTS hasil_bobot (
 id INT AUTO_INCREMENT PRIMARY KEY, hasil_id INT NOT NULL, kode_kriteria VARCHAR(10) NOT NULL,
 nama_kriteria VARCHAR(100) NOT NULL, bobot DECIMAL(10,6) NOT NULL,
 threshold_rekomendasi DECIMAL(10,6) NOT NULL DEFAULT 0.60,
 INDEX idx_hasil_bobot_hasil_id (hasil_id)
) ENGINE=InnoDB DEFAULT CHARSET=utf8mb4"""
]

class Database:
    def __init__(self, config=DB_CONFIG):
        self.config = dict(config)
    def connect(self, include_db=True):
        cfg = dict(self.config)
        if not include_db: cfg.pop("database", None)
        return mysql.connector.connect(**cfg)
    def query(self, sql, params=(), fetch=True):
        conn = self.connect(); cur = conn.cursor(dictionary=True)
        try:
            cur.execute(sql, params)
            result = cur.fetchall() if fetch else cur.rowcount
            conn.commit()
            return result
        except Exception:
            conn.rollback(); raise
        finally:
            cur.close(); conn.close()
    def initialize(self):
        conn = self.connect(include_db=False); cur = conn.cursor()
        try:
            cur.execute(f"CREATE DATABASE IF NOT EXISTS `{self.config['database']}` CHARACTER SET utf8mb4 COLLATE utf8mb4_unicode_ci")
            conn.commit()
        finally:
            cur.close(); conn.close()
        conn = self.connect(); cur = conn.cursor()
        try:
            for sql in SCHEMA: cur.execute(sql)
            conn.commit()
        finally:
            cur.close(); conn.close()
        for code,name,kind,weight in CRITERIA_DEFAULTS:
            self.query("INSERT INTO kriteria(kode,nama,jenis,bobot,aktif) VALUES(%s,%s,%s,%s,1) ON DUPLICATE KEY UPDATE nama=VALUES(nama)",
                       (code,name,kind,weight), fetch=False)
        self.query("INSERT INTO pengaturan_aplikasi(nama_pengaturan,nilai) VALUES('threshold_rekomendasi','0.60') ON DUPLICATE KEY UPDATE nama_pengaturan=VALUES(nama_pengaturan)", fetch=False)
    def log(self, uid, action, detail=""):
        self.query("INSERT INTO aktivitas_log(user_id,aktivitas,detail) VALUES(%s,%s,%s)", (uid,action,detail), fetch=False)

class Auth:
    def __init__(self, db): self.db=db
    @staticmethod
    def hash(p): return bcrypt.hashpw(p.encode(),bcrypt.gensalt()).decode()
    @staticmethod
    def verify(p,h):
        try: return bcrypt.checkpw(p.encode(),h.encode())
        except Exception: return False
    def login(self, identity, password):
        rows=self.db.query("SELECT * FROM users WHERE (username=%s OR email=%s) AND aktif=1",(identity,identity))
        return rows[0] if rows and self.verify(password,rows[0]["password_hash"]) else None
    def register(self,name,username,email,password):
        self.db.query("INSERT INTO users(nama_lengkap,username,email,password_hash,role) VALUES(%s,%s,%s,%s,'operator')",
                      (name,username,email,self.hash(password)),fetch=False)

class SAW:
    @staticmethod
    def calculate(alternatives, criteria, weights, threshold):
        if not alternatives: raise ValueError("Belum ada data calon penerima.")
        codes=[c["kode"] for c in criteria]
        if not math.isclose(sum(float(weights[k]) for k in codes),1.0,abs_tol=1e-6):
            raise ValueError("Total bobot kriteria harus 100%.")
        maxima={k:max(float(a["scores"][k]) for a in alternatives) for k in codes}
        normalized=[]; ranked=[]
        for a in alternatives:
            row={"id":a["id"],"nama":a["nama"]}; score=0.0
            for k in codes:
                val=float(a["scores"][k]); rij=val/maxima[k] if maxima[k] else 0
                row[k]=rij; score += float(weights[k])*rij
            row["preferensi"]=score; normalized.append(row)
            ranked.append({"id":a["id"],"nama":a["nama"],"preferensi":score})
        ranked.sort(key=lambda x:(-x["preferensi"],x["nama"].lower()))
        for i,r in enumerate(ranked,1):
            r["ranking"]=i; r["status"]="Direkomendasikan" if r["preferensi"]>=threshold else "Belum direkomendasikan"
        return normalized,ranked,maxima

class AnimatedButton(QPushButton):
    def __init__(self,text="",kind="primary",parent=None):
        super().__init__(text,parent); self.kind=kind
        self.setCursor(Qt.PointingHandCursor); self.setMinimumHeight(40)
        self.setProperty("kind",kind)
        self._anim=QPropertyAnimation(self,b"maximumHeight",self); self._anim.setDuration(130)
        self.setStyleSheet(self.style_for(kind))
    def style_for(self,kind):
        if kind=="primary": bg=C["primary"]; fg="#08383A"; hover="#28D9DB"
        elif kind=="danger": bg=C["danger"]; fg="white"; hover="#CF4652"
        elif kind=="nav": bg="transparent"; fg="#D8E4EA"; hover="#24495D"
        elif kind=="nav_active": bg="#00CED1"; fg="#10313B"; hover="#28D9DB"
        elif kind=="light": bg="#EAF3F6"; fg=C["text"]; hover="#DDEBF0"
        else: bg="transparent"; fg=C["muted"]; hover="#EAF7F7"
        return f"""QPushButton{{background:{bg};color:{fg};border:0;border-radius:9px;padding:10px 15px;font-weight:600;text-align:left;}}
        QPushButton:hover{{background:{hover};}} QPushButton:pressed{{padding-top:12px;}} QPushButton:disabled{{background:#D8E0E5;color:#87949C;}}"""
    def enterEvent(self,event):
        self._anim.stop(); self._anim.setStartValue(self.height()); self._anim.setEndValue(max(42,self.height()-1)); self._anim.start()
        super().enterEvent(event)
    def leaveEvent(self,event):
        self._anim.stop(); self._anim.setStartValue(self.height()); self._anim.setEndValue(max(40,self.height())); self._anim.start()
        super().leaveEvent(event)

class Shimmer(QWidget):
    """Lightweight skeleton shimmer placeholder while a page is preparing."""
    def __init__(self,parent=None):
        super().__init__(parent); self.phase=0
        self.timer=QTimer(self); self.timer.timeout.connect(self.advance); self.timer.start(35)
        self.setMinimumHeight(92)
    def advance(self):
        self.phase=(self.phase+7)%220; self.update()
    def paintEvent(self,event):
        from PySide6.QtGui import QPainter, QLinearGradient
        p=QPainter(self); p.setRenderHint(QPainter.Antialiasing)
        w=self.width(); h=self.height()
        p.setPen(Qt.NoPen); p.setBrush(QColor("#E8EEF2")); p.drawRoundedRect(0,0,w,h,12,12)
        grad=QLinearGradient(self.phase-70,0,self.phase+70,0)
        grad.setColorAt(0,QColor("#E8EEF2")); grad.setColorAt(.5,QColor("#FFFFFF")); grad.setColorAt(1,QColor("#E8EEF2"))
        p.setBrush(grad); p.drawRoundedRect(0,0,w,h,12,12); p.end()

class Toast(QLabel):
    def __init__(self,parent,message,kind="success"):
        super().__init__(message,parent)
        color=C["success"] if kind=="success" else C["danger"] if kind=="error" else C["navy"]
        self.setStyleSheet(f"background:{color};color:white;padding:12px 18px;border-radius:10px;font-weight:600;")
        self.adjustSize(); self.move(parent.width()-self.width()-28,24); self.raise_(); self.show()
        QTimer.singleShot(2600,self.deleteLater)

def label(text, size=10, bold=False, color=None):
    w=QLabel(str(text)); w.setStyleSheet(f"font-size:{size}pt;font-weight:{'700' if bold else '400'};color:{color or C['text']};")
    return w

def card_frame():
    f=QFrame(); f.setObjectName("card"); f.setStyleSheet(f"QFrame#card{{background:white;border:1px solid {C['line']};border-radius:14px;}}")
    return f

class DataDialog(QDialog):
    def __init__(self,parent,record=None):
        super().__init__(parent); self.setWindowTitle("Form Calon Penerima"); self.setMinimumSize(650,720)
        self.record=record or {}; self.fields={}
        root=QVBoxLayout(self); root.setContentsMargins(26,24,26,22); root.setSpacing(12)
        root.addWidget(label("Data Calon Penerima",20,True))
        root.addWidget(label("Lengkapi informasi calon penerima bantuan sosial.",10,False,C["muted"]))
        scroll=QScrollArea(); scroll.setWidgetResizable(True); body=QWidget(); form=QFormLayout(body); form.setSpacing(12)
        definitions=[
            ("nama","Nama lengkap",None),("nik","NIK (16 digit)",None),("alamat","Alamat",None),
            ("umur","Umur",None),("pekerjaan","Pekerjaan",list(SCALES["C2"])),
            ("status_perkawinan","Status perkawinan",list(SCALES["C3"])),("desil","Desil",list(SCALES["C4"])),
            ("kondisi_rumah","Kondisi rumah",list(SCALES["C5"])),("tanggungan","Jumlah tanggungan",None),
            ("pendapatan","Pendapatan",list(SCALES["C7"])),("pendidikan","Pendidikan",list(SCALES["C8"])),
            ("disabilitas","Disabilitas",list(SCALES["C9"])),("aset","Aset",list(SCALES["C10"]))]
        for key,title,options in definitions:
            if options:
                w=QComboBox(); w.addItems(options)
            elif key=="alamat":
                w=QTextEdit(); w.setFixedHeight(72)
            else:
                w=QLineEdit()
                if key in ("umur","tanggungan"): w.setPlaceholderText("Masukkan angka")
            if key=="nik": w.setMaxLength(16)
            old=self.record.get(key)
            if old is not None:
                if isinstance(w,QComboBox): w.setCurrentText(str(old))
                elif isinstance(w,QTextEdit): w.setPlainText(str(old))
                else: w.setText(str(old))
            self.fields[key]=w; form.addRow(title,w)
        scroll.setWidget(body); root.addWidget(scroll,1)
        buttons=QDialogButtonBox(QDialogButtonBox.Save|QDialogButtonBox.Cancel)
        buttons.button(QDialogButtonBox.Save).setText("Simpan Data")
        buttons.accepted.connect(self.validate_and_accept); buttons.rejected.connect(self.reject)
        root.addWidget(buttons)
        self.setStyleSheet(f"QDialog{{background:{C['bg']};}} QLineEdit,QComboBox,QTextEdit{{background:white;border:1px solid {C['line']};border-radius:8px;padding:9px;min-height:20px;}} QLineEdit:focus,QComboBox:focus,QTextEdit:focus{{border:1px solid {C['primary']};}}")
    def values(self):
        return {k:(w.currentText() if isinstance(w,QComboBox) else w.toPlainText().strip() if isinstance(w,QTextEdit) else w.text().strip()) for k,w in self.fields.items()}
    def validate_and_accept(self):
        d=self.values()
        if not all(d.values()): QMessageBox.warning(self,"Validasi","Semua kolom wajib diisi."); return
        if not d["nik"].isdigit() or len(d["nik"])!=16: QMessageBox.warning(self,"Validasi","NIK harus terdiri dari 16 digit angka."); return
        try:
            d["umur"]=int(d["umur"]); d["tanggungan"]=int(d["tanggungan"])
            if d["umur"]<0 or d["tanggungan"]<0: raise ValueError()
        except ValueError:
            QMessageBox.warning(self,"Validasi","Umur dan tanggungan harus bilangan bulat non-negatif."); return
        self.accept()

class LoginWindow(QWidget):
    def __init__(self,db,auth,on_login):
        super().__init__(); self.db=db; self.auth=auth; self.on_login=on_login
        self.setWindowTitle("SAW BANSOS | Login"); self.resize(1080,700); self.setMinimumSize(900,620)
        self.setStyleSheet(f"background:{C['bg']};")
        root=QHBoxLayout(self); root.setContentsMargins(26,26,26,26); root.setSpacing(0)
        brand=QFrame(); brand.setStyleSheet(f"background:{C['navy']};border-radius:20px;")
        bl=QVBoxLayout(brand); bl.setContentsMargins(48,54,48,42)
        bl.addWidget(label("◆  SAW BANSOS",23,True,C["primary"]))
        bl.addSpacing(45); bl.addWidget(label("Sistem Pendukung\nKeputusan Bantuan Sosial",25,True,"white"))
        bl.addWidget(label("Pengelolaan data dan rekomendasi penerima\nbantuan menggunakan metode SAW.",11,False,"#C4D4DD"))
        bl.addStretch()
        badge=QLabel("TRANSPARAN  •  TERUKUR  •  DAPAT DIVERIFIKASI")
        badge.setStyleSheet("color:#D5E5EA;font-size:9pt;letter-spacing:1px;"); bl.addWidget(badge)
        root.addWidget(brand,5)
        panel=QFrame(); panel.setStyleSheet("background:white;border-radius:20px;")
        pl=QVBoxLayout(panel); pl.setContentsMargins(58,58,58,48); pl.setSpacing(13)
        pl.addStretch()
        pl.addWidget(label("Selamat datang kembali",23,True))
        pl.addWidget(label("Masuk untuk melanjutkan ke dashboard SAW BANSOS.",10,False,C["muted"]))
        pl.addSpacing(16)
        self.identity=QLineEdit(); self.identity.setPlaceholderText("Username atau alamat email")
        self.password=QLineEdit(); self.password.setPlaceholderText("Password"); self.password.setEchoMode(QLineEdit.Password)
        for w in (self.identity,self.password): w.setMinimumHeight(48); w.setStyleSheet(f"QLineEdit{{border:1px solid {C['line']};border-radius:9px;padding:0 14px;background:#FBFDFE;}} QLineEdit:focus{{border:1px solid {C['primary']};}}")
        pl.addWidget(label("USERNAME / EMAIL",8,True,C["muted"])); pl.addWidget(self.identity)
        pl.addWidget(label("PASSWORD",8,True,C["muted"])); pl.addWidget(self.password)
        row=QHBoxLayout(); self.showpass=QCheckBox("Tampilkan password"); self.showpass.toggled.connect(lambda v:self.password.setEchoMode(QLineEdit.Normal if v else QLineEdit.Password)); row.addWidget(self.showpass); row.addStretch(); pl.addLayout(row)
        btn=AnimatedButton("MASUK KE APLIKASI","primary"); btn.setMinimumHeight(48); btn.clicked.connect(self.do_login); pl.addWidget(btn)
        reg=QPushButton("Belum memiliki akun? Daftar sebagai operator"); reg.setStyleSheet(f"color:{C['primary_dark']};border:0;padding:8px;"); reg.clicked.connect(self.show_register); pl.addWidget(reg)
        pl.addStretch(); root.addWidget(panel,5)
        self.password.returnPressed.connect(self.do_login); self.identity.setFocus()
        self.setStyleSheet(self.styleSheet()+f"QCheckBox{{color:{C['muted']};}}")
    def do_login(self):
        if not self.identity.text().strip() or not self.password.text(): QMessageBox.warning(self,"Validasi","Isi username/email dan password."); return
        try:
            user=self.auth.login(self.identity.text().strip(),self.password.text())
            if not user: QMessageBox.warning(self,"Login gagal","Akun tidak ditemukan, nonaktif, atau password salah."); return
            self.hide()
            self.on_login(user)
        except Exception as e: QMessageBox.critical(self,"Koneksi database",f"Tidak dapat terhubung ke MySQL.\n\n{e}\n\nPastikan MySQL XAMPP aktif dan konfigurasi koneksi benar.")
    def show_register(self):
        dlg=RegisterDialog(self,self.auth)
        if dlg.exec()==QDialog.Accepted: QMessageBox.information(self,"Registrasi","Akun operator berhasil dibuat. Silakan login.")
class RegisterDialog(QDialog):
    def __init__(self,parent,auth):
        super().__init__(parent); self.auth=auth; self.setWindowTitle("Registrasi Operator"); self.setMinimumWidth(440)
        lay=QVBoxLayout(self); lay.setContentsMargins(28,26,28,26); lay.addWidget(label("Buat akun operator",19,True))
        self.inputs={}
        for key,title in [("name","Nama lengkap"),("username","Username"),("email","Email"),("password","Password"),("confirm","Konfirmasi password")]:
            lay.addWidget(label(title,9,True,C["muted"])); w=QLineEdit(); w.setMinimumHeight(42)
            if key in ("password","confirm"): w.setEchoMode(QLineEdit.Password)
            lay.addWidget(w); self.inputs[key]=w
        btn=AnimatedButton("DAFTAR","primary"); btn.clicked.connect(self.save); lay.addWidget(btn)
    def save(self):
        d={k:w.text().strip() for k,w in self.inputs.items()}
        if not all(d.values()): QMessageBox.warning(self,"Validasi","Semua kolom wajib diisi."); return
        if len(d["password"])<8: QMessageBox.warning(self,"Validasi","Password minimal 8 karakter."); return
        if d["password"]!=d["confirm"]: QMessageBox.warning(self,"Validasi","Konfirmasi password tidak sama."); return
        try: self.auth.register(d["name"],d["username"],d["email"],d["password"]); self.accept()
        except Exception as e: QMessageBox.critical(self,"Registrasi gagal",str(e))

class MainWindow(QMainWindow):
    def __init__(self,db,auth,user):
        super().__init__(); self.db=db; self.auth=auth; self.user=user
        self.ranked=[]; self.normalized=[]; self.alternatives=[]; self.criteria=[]
        self.setWindowTitle("SAW BANSOS | Sistem Pendukung Keputusan")
        self.resize(1360,820); self.setMinimumSize(900,600)
        self.setStyleSheet(self.global_style())
        self.build_shell(); self.load_scales(); self.navigate("dashboard")
    def global_style(self):
        return f"""
        QWidget{{font-family:'Segoe UI';font-size:10pt;color:{C['text']};}}
        QMainWindow{{background:{C['bg']};}}
        QLineEdit,QComboBox,QSpinBox,QDoubleSpinBox,QTextEdit{{background:white;border:1px solid {C['line']};border-radius:8px;padding:8px;selection-background-color:{C['primary']};}}
        QLineEdit:focus,QComboBox:focus,QSpinBox:focus,QDoubleSpinBox:focus,QTextEdit:focus{{border:1px solid {C['primary']};}}
        QTableWidget{{background:white;border:1px solid {C['line']};border-radius:10px;gridline-color:{C['line']};selection-background-color:#DDF8F8;selection-color:{C['text']};}}
        QHeaderView::section{{background:#F1F7F9;color:#536979;padding:11px;border:0;border-bottom:1px solid {C['line']};font-weight:700;}}
        QTableWidget::item{{padding:7px;}}
        QTabWidget::pane{{border:1px solid {C['line']};background:white;border-radius:10px;}}
        QTabBar::tab{{background:#EAF1F4;padding:10px 18px;margin-right:4px;border-top-left-radius:7px;border-top-right-radius:7px;}}
        QTabBar::tab:selected{{background:{C['primary']};color:#10383A;font-weight:700;}}
        QScrollBar:vertical{{background:transparent;width:10px;margin:2px;}} QScrollBar::handle:vertical{{background:#C7D5DD;border-radius:5px;min-height:25px;}}
        """
    def build_shell(self):
        central=QWidget(); self.setCentralWidget(central)
        root=QHBoxLayout(central); root.setContentsMargins(0,0,0,0); root.setSpacing(0)

        # Sidebar dibuat scrollable agar semua menu, informasi akun, dan tombol
        # Keluar tetap dapat dijangkau pada layar laptop/resolusi rendah.
        self.sidebar=QScrollArea()
        self.sidebar.setWidgetResizable(True)
        self.sidebar.setFrameShape(QFrame.NoFrame)
        self.sidebar.setFixedWidth(248)
        self.sidebar.setHorizontalScrollBarPolicy(Qt.ScrollBarAlwaysOff)
        self.sidebar.setVerticalScrollBarPolicy(Qt.ScrollBarAsNeeded)
        self.sidebar.setStyleSheet(
            f"QScrollArea{{background:{C['navy']};border:0;}}"
            "QScrollBar:vertical{background:#142B3B;width:9px;margin:3px 1px 3px 1px;}"
            "QScrollBar::handle:vertical{background:#648294;border-radius:4px;min-height:34px;}"
            "QScrollBar::handle:vertical:hover{background:#00CED1;}"
            "QScrollBar::add-line:vertical,QScrollBar::sub-line:vertical{height:0;}"
        )

        sidebar_content=QFrame()
        sidebar_content.setStyleSheet(f"background:{C['navy']};")
        sl=QVBoxLayout(sidebar_content)
        sl.setContentsMargins(14,16,14,14)
        sl.setSpacing(4)

        brand=QHBoxLayout()
        brand.addWidget(label("◆",22,True,C["primary"]))
        brand.addWidget(label("SAW BANSOS",16,True,"white"))
        brand.addStretch()
        sl.addLayout(brand)
        sl.addWidget(label("SOCIAL ASSISTANCE SYSTEM",8,True,"#89A5B5"))
        sl.addSpacing(10)

        self.nav_buttons={}
        nav=[
            ("Dashboard","dashboard","▦"),
            ("Data Penerima","data","▤"),
            ("Perhitungan SAW","calculation","◈"),
            ("Kriteria & Bobot","criteria","◉"),
            ("Riwayat Perhitungan","history","▧")
        ]
        if self.user["role"]=="administrator":
            nav += [
                ("Skala Penilaian","scales","☷"),
                ("Pengguna","users","♙"),
                ("Aktivitas","activity","◷")
            ]
        nav += [("Profil","profile","◎"),("Pengaturan","settings","⚙")]

        for title,key,ico in nav:
            b=AnimatedButton(f"{ico}   {title}","nav")
            b.setMinimumHeight(40)
            b.setSizePolicy(QSizePolicy.Expanding,QSizePolicy.Fixed)
            b.clicked.connect(lambda checked=False,k=key:self.navigate(k))
            sl.addWidget(b)
            self.nav_buttons[key]=b

        sl.addStretch(1)
        userbox=QFrame()
        userbox.setStyleSheet("background:#1D3D50;border-radius:11px;")
        ub=QVBoxLayout(userbox)
        ub.setContentsMargins(10,9,10,9)
        ub.setSpacing(2)
        ub.addWidget(label(self.user["nama_lengkap"],9,True,"white"))
        ub.addWidget(label(self.user["role"].title(),8,False,"#9DB5C2"))
        sl.addWidget(userbox)

        out=AnimatedButton("⇥   Keluar","danger")
        out.setMinimumHeight(38)
        out.clicked.connect(self.logout)
        sl.addWidget(out)

        # Beri tinggi minimum agar konten sidebar tidak dipaksa menyusut
        # pada layar pendek. Seluruh sidebar (menu, profil, dan Keluar)
        # dapat digulir dengan mouse wheel atau scrollbar.
        sl.activate()
        sidebar_content.setMinimumHeight(max(980, sl.sizeHint().height() + 36))
        sidebar_content.setSizePolicy(QSizePolicy.Expanding, QSizePolicy.Fixed)

        self.sidebar.setWidget(sidebar_content)
        self.sidebar.setWidgetResizable(False)
        root.addWidget(self.sidebar)

        main=QWidget()
        ml=QVBoxLayout(main)
        ml.setContentsMargins(0,0,0,0)
        ml.setSpacing(0)

        self.topbar=QFrame()
        self.topbar.setFixedHeight(64)
        self.topbar.setStyleSheet("background:white;border-bottom:1px solid #E3EAF0;")
        tl=QHBoxLayout(self.topbar)
        tl.setContentsMargins(24,0,24,0)
        self.breadcrumb=label("Workspace  /  Dashboard",9,False,C["muted"])
        tl.addWidget(self.breadcrumb)
        tl.addStretch()
        tl.addWidget(label(datetime.now().strftime("%A, %d %B %Y"),9,False,C["muted"]))
        avatar=QLabel(self.user["nama_lengkap"][:1].upper())
        avatar.setFixedSize(36,36)
        avatar.setAlignment(Qt.AlignCenter)
        avatar.setStyleSheet(
            f"background:{C['soft_teal']};color:{C['primary_dark']};"
            "border-radius:18px;font-weight:800;"
        )
        tl.addSpacing(18)
        tl.addWidget(avatar)
        ml.addWidget(self.topbar)

        self.stack=QStackedWidget()
        ml.addWidget(self.stack,1)
        root.addWidget(main,1)
        self.statusBar().showMessage("Terhubung ke workspace SAW BANSOS")

    def page_base(self,title,subtitle):
        page=QWidget(); outer=QVBoxLayout(page); outer.setContentsMargins(30,25,30,25); outer.setSpacing(17)
        head=QHBoxLayout(); texts=QVBoxLayout(); texts.addWidget(label(title,22,True)); texts.addWidget(label(subtitle,9,False,C["muted"]))
        head.addLayout(texts); head.addStretch(); outer.addLayout(head); return page,outer
    def navigate(self,key):
        self.current=key
        for k,b in self.nav_buttons.items(): b.setStyleSheet(AnimatedButton.style_for(b,"nav_active" if k==key else "nav"))
        self.breadcrumb.setText("Workspace  /  "+key.replace("_"," ").title())
        self.stack.setUpdatesEnabled(False)
        while self.stack.count():
            w=self.stack.widget(0); self.stack.removeWidget(w); w.deleteLater()
        builders={"dashboard":self.page_dashboard,"data":self.page_data,"calculation":self.page_calculation,
                  "criteria":self.page_criteria,"scales":self.page_scales,"users":self.page_users,
                  "activity":self.page_activity,"history":self.page_history,"profile":self.page_profile,"settings":self.page_settings}
        try: page=builders.get(key,self.page_dashboard)()
        except Exception as e:
            page,_=self.page_base("Terjadi kesalahan","Halaman tidak dapat dimuat")
            box=card_frame(); l=QVBoxLayout(box); l.addWidget(label(str(e),10,False,C["danger"])); page.layout().addWidget(box)
        self.stack.addWidget(page); self.stack.setCurrentWidget(page); self.stack.setUpdatesEnabled(True)
    def table(self,headers,rows,keys=None):
        keys=keys or headers; t=QTableWidget(len(rows),len(headers)); t.setHorizontalHeaderLabels(headers)
        t.setAlternatingRowColors(True); t.setSelectionBehavior(QAbstractItemView.SelectRows); t.setSelectionMode(QAbstractItemView.ExtendedSelection)
        t.verticalHeader().setVisible(False); t.horizontalHeader().setSectionResizeMode(QHeaderView.Stretch)
        t.setEditTriggers(QAbstractItemView.NoEditTriggers)
        for i,row in enumerate(rows):
            for j,k in enumerate(keys):
                val=row.get(k,"")
                if isinstance(val,float): val=f"{val:.5f}"
                item=QTableWidgetItem(str(val if val is not None else ""))
                if k in ("ranking","id"): item.setTextAlignment(Qt.AlignCenter)
                if k in ("status","status_rekomendasi"):
                    item.setForeground(QColor(C["success"] if "Direkomendasikan" in str(val) or str(val)=="1" else C["muted"]))
                t.setItem(i,j,item)
        return t
    def stat_card(self,title,value,caption,accent):
        f=card_frame(); l=QVBoxLayout(f); l.setContentsMargins(18,16,18,16)
        l.addWidget(label(title,9,False,C["muted"])); l.addWidget(label(value,25,True,accent)); l.addWidget(label(caption,8,False,C["muted"]))
        return f
    def chart(self,kind,labels_,values,labels2=None,values2=None):
        fig=Figure(figsize=(5,2.5),dpi=90); fig.patch.set_facecolor("white"); ax=fig.add_subplot(111); ax.set_facecolor("white")
        if kind=="bar":
            ax.bar(labels_,values,color="#00BFC3",width=.58); ax.spines[['top','right','left']].set_visible(False); ax.grid(axis="y",alpha=.18); ax.tick_params(axis="both",labelsize=8)
        elif kind=="donut":
            if sum(values)>0: ax.pie(values,labels=labels_,autopct="%1.0f%%",startangle=90,colors=["#00CED1","#2C7893","#8BD8D9","#B9C8D0"],wedgeprops={"width":.38,"edgecolor":"white"},textprops={"fontsize":8})
            else: ax.text(.5,.5,"Belum ada data",ha="center",va="center",color="#718493")
        else:
            ax.plot(labels_,values,marker="o",linewidth=2.5,color="#00AEB3")
            ax.fill_between(range(len(values)),values,alpha=.12,color="#00CED1")
            ax.spines[['top','right','left']].set_visible(False); ax.grid(axis="y",alpha=.18); ax.tick_params(axis="both",labelsize=8)
        fig.tight_layout(); canvas=FigureCanvas(fig); canvas.setMinimumHeight(210); return canvas
    def page_dashboard(self):
        p,o=self.page_base("Dashboard","Ringkasan pengelolaan calon penerima bantuan sosial")
        try:
            total=self.db.query("SELECT COUNT(*) n FROM calon_penerima")[0]["n"]
            assessed=self.db.query("SELECT COUNT(DISTINCT calon_id) n FROM detail_perhitungan")[0]["n"]
            last=self.db.query("SELECT id FROM hasil_perhitungan ORDER BY id DESC LIMIT 1")
            ranked=[]
            if last:
                ranked=self.db.query("SELECT d.ranking,c.nama,d.nilai_preferensi,d.status_rekomendasi FROM detail_perhitungan d JOIN calon_penerima c ON c.id=d.calon_id WHERE d.hasil_id=%s ORDER BY d.ranking LIMIT 8",(last[0]["id"],))
            rec=sum(1 for x in ranked if "Direkomendasikan" in x["status_rekomendasi"])
            jobs=self.db.query("SELECT pekerjaan,COUNT(*) jumlah FROM calon_penerima GROUP BY pekerjaan ORDER BY jumlah DESC LIMIT 6")
            recent=self.db.query("SELECT aktivitas,detail,created_at FROM aktivitas_log ORDER BY id DESC LIMIT 5")
        except Exception: total=assessed=rec=0; ranked=[]; jobs=[]; recent=[]
        shimmer=Shimmer()
        o.addWidget(shimmer)
        QTimer.singleShot(650, shimmer.deleteLater)
        grid=QGridLayout(); grid.setSpacing(14)
        for i,widget in enumerate([self.stat_card("TOTAL CALON PENERIMA",total,"Data tersimpan dalam sistem",C["primary_dark"]),
                                   self.stat_card("SUDAH DINILAI",assessed,"Alternatif dalam perhitungan", "#287E9A"),
                                   self.stat_card("REKOMENDASI TERAKHIR",rec,"Pada hasil perhitungan terakhir",C["success"])]):
            grid.addWidget(widget,0,i)
        o.addLayout(grid)
        lower=QGridLayout(); lower.setSpacing(14)
        rankbox=card_frame(); rl=QVBoxLayout(rankbox); rl.setContentsMargins(18,16,18,16); rl.addWidget(label("Peringkat hasil perhitungan terakhir",12,True))
        if ranked: rl.addWidget(self.table(["Ranking","Nama","Nilai Preferensi","Status"],ranked,["ranking","nama","nilai_preferensi","status_rekomendasi"]))
        else: rl.addWidget(label("Belum ada hasil perhitungan. Tambahkan data dan jalankan Perhitungan SAW.",9,False,C["muted"]))
        lower.addWidget(rankbox,0,0,2,1)
        jobbox=card_frame(); jl=QVBoxLayout(jobbox); jl.setContentsMargins(16,14,16,12); jl.addWidget(label("Distribusi pekerjaan",11,True))
        jl.addWidget(self.chart("bar",[x["pekerjaan"][:13] for x in jobs],[x["jumlah"] for x in jobs]))
        lower.addWidget(jobbox,0,1)
        actbox=card_frame(); al=QVBoxLayout(actbox); al.setContentsMargins(16,14,16,12); al.addWidget(label("Aktivitas terbaru",11,True))
        for x in recent:
            al.addWidget(label("•  "+str(x["aktivitas"])+"  —  "+str(x.get("detail") or "")[:55],8,False,C["muted"]))
        if not recent: al.addWidget(label("Belum ada aktivitas.",9,False,C["muted"]))
        lower.addWidget(actbox,1,1)
        o.addLayout(lower,1); return p
    def page_data(self):
        p,o=self.page_base("Data Penerima","Pusat pengelolaan profil calon penerima bantuan sosial")
        try:
            total=self.db.query("SELECT COUNT(*) n FROM calon_penerima")[0]["n"]
            assessed=self.db.query("SELECT COUNT(DISTINCT calon_id) n FROM detail_perhitungan")[0]["n"]
            latest=self.db.query("SELECT created_at FROM calon_penerima ORDER BY id DESC LIMIT 1")
        except Exception:
            total=assessed=0; latest=[]
        stats=QGridLayout(); stats.setSpacing(12)
        stats.addWidget(self.stat_card("TOTAL DATA PENERIMA",total,"Seluruh data tersimpan",C["primary_dark"]),0,0)
        stats.addWidget(self.stat_card("SUDAH PERNAH DINILAI",assessed,"Penerima yang masuk hasil SAW",C["success"]),0,1)
        stats.addWidget(self.stat_card("BELUM DINILAI",max(0,total-assessed),"Menunggu proses perhitungan",C["warning"]),0,2)
        o.addLayout(stats)

        toolbar=QHBoxLayout(); toolbar.setSpacing(8)
        self.search=QLineEdit(); self.search.setPlaceholderText("Cari berdasarkan nama atau NIK...")
        self.search.setMinimumHeight(40); self.search.setMinimumWidth(260)
        self.search.setClearButtonEnabled(True)
        toolbar.addWidget(self.search,1)
        add=AnimatedButton("+ Tambah Data","primary"); add.clicked.connect(self.add_data); toolbar.addWidget(add)
        edit=AnimatedButton("Edit Terpilih","light"); edit.clicked.connect(self.edit_data); toolbar.addWidget(edit)
        delete=AnimatedButton("Hapus Terpilih","danger"); delete.clicked.connect(self.delete_data); toolbar.addWidget(delete)
        imp=AnimatedButton("⇧ Impor Excel","light"); imp.clicked.connect(self.import_excel); toolbar.addWidget(imp)
        export=AnimatedButton("Ekspor Excel","light"); export.clicked.connect(self.export_data); toolbar.addWidget(export)
        o.addLayout(toolbar)

        section=QHBoxLayout()
        section.addWidget(label("Daftar calon penerima",12,True))
        section.addStretch()
        self.data_count_label=label(f"{total} data",8,True,C["muted"])
        section.addWidget(self.data_count_label)
        o.addLayout(section)

        rows=self.db.query("SELECT id,nama,nik,alamat,umur,pekerjaan,status_perkawinan,desil,kondisi_rumah,tanggungan,pendapatan,pendidikan,disabilitas,aset FROM calon_penerima ORDER BY id DESC")
        self.data_table=self.table(
            ["ID","Nama Lengkap","NIK","Umur","Pekerjaan","Desil","Pendapatan","Alamat"],
            rows,["id","nama","nik","umur","pekerjaan","desil","pendapatan","alamat"]
        )
        self.data_table.setMinimumHeight(360)
        self.data_table.setAlternatingRowColors(True)
        self.data_table.horizontalHeader().setMinimumHeight(38)
        self.data_table.verticalHeader().setDefaultSectionSize(34)
        o.addWidget(self.data_table,1)
        self.search.textChanged.connect(self.load_data_table)
        return p


    def load_data_table(self,*args):
        if not hasattr(self,"data_table") or self.data_table is None: return
        q="%"+(self.search.text().strip() if hasattr(self,"search") else "")+"%"
        rows=self.db.query("SELECT id,nama,nik,alamat,umur,pekerjaan,status_perkawinan,desil,kondisi_rumah,tanggungan,pendapatan,pendidikan,disabilitas,aset FROM calon_penerima WHERE nama LIKE %s OR nik LIKE %s ORDER BY id DESC",(q,q))
        headers=["ID","Nama","NIK","Umur","Pekerjaan","Desil","Pendapatan","Alamat"]
        keys=["id","nama","nik","umur","pekerjaan","desil","pendapatan","alamat"]
        old=self.data_table
        new=self.table(headers,rows,keys)
        self._replace_table(old,new)
        if hasattr(self,"data_count_label"):
            self.data_count_label.setText(f"{len(rows)} data ditampilkan")
    def _replace_table(self,old,new):
        # Keep the table in the page layout, replacing it without rebuilding the page.
        current=self.stack.currentWidget()
        layout=current.layout() if current is not None else None
        idx=layout.indexOf(old) if layout is not None else -1
        if idx>=0:
            layout.removeWidget(old); old.deleteLater(); layout.insertWidget(idx,new,1)
        else:
            # During initial page construction the widget is not in the stack yet.
            # Keep the current table reference; the page builder will add it itself.
            old.deleteLater()
        self.data_table=new
    def selected_id(self):
        if not hasattr(self,"data_table") or not self.data_table.selectedItems(): return None
        return int(self.data_table.item(self.data_table.currentRow(),0).text())
    def add_data(self):
        dlg=DataDialog(self)
        if dlg.exec()==QDialog.Accepted:
            d=dlg.values()
            vals=tuple(d[k] for k in ["nama","nik","alamat","umur","pekerjaan","status_perkawinan","desil","kondisi_rumah","tanggungan","pendapatan","pendidikan","disabilitas","aset"])
            try:
                self.db.query("INSERT INTO calon_penerima(nama,nik,alamat,umur,pekerjaan,status_perkawinan,desil,kondisi_rumah,tanggungan,pendapatan,pendidikan,disabilitas,aset) VALUES(%s,%s,%s,%s,%s,%s,%s,%s,%s,%s,%s,%s,%s)",vals,fetch=False)
                self.db.log(self.user["id"],"Tambah calon penerima",d["nama"]); self.toast("Data berhasil disimpan."); self.load_data_table()
            except Exception as e: QMessageBox.critical(self,"Gagal menyimpan",str(e))
    def edit_data(self):
        ident=self.selected_id()
        if not ident: QMessageBox.information(self,"Pilih data","Pilih baris data yang ingin diedit."); return
        row=self.db.query("SELECT * FROM calon_penerima WHERE id=%s",(ident,))
        if not row: return
        dlg=DataDialog(self,row[0])
        if dlg.exec()==QDialog.Accepted:
            d=dlg.values(); keys=["nama","nik","alamat","umur","pekerjaan","status_perkawinan","desil","kondisi_rumah","tanggungan","pendapatan","pendidikan","disabilitas","aset"]
            vals=tuple(d[k] for k in keys)+(ident,)
            try:
                self.db.query("UPDATE calon_penerima SET nama=%s,nik=%s,alamat=%s,umur=%s,pekerjaan=%s,status_perkawinan=%s,desil=%s,kondisi_rumah=%s,tanggungan=%s,pendapatan=%s,pendidikan=%s,disabilitas=%s,aset=%s,updated_at=NOW() WHERE id=%s",vals,fetch=False)
                self.db.log(self.user["id"],"Edit calon penerima",d["nama"]); self.toast("Data berhasil diperbarui."); self.load_data_table()
            except Exception as e: QMessageBox.critical(self,"Gagal mengubah",str(e))
    def delete_data(self):
        ident=self.selected_id()
        if not ident: QMessageBox.information(self,"Pilih data","Pilih baris yang ingin dihapus."); return
        if QMessageBox.question(self,"Konfirmasi hapus","Data calon penerima yang dipilih akan dihapus. Lanjutkan?")!=QMessageBox.Yes: return
        try:
            self.db.query("DELETE FROM calon_penerima WHERE id=%s",(ident,),fetch=False)
            self.db.log(self.user["id"],"Hapus calon penerima",f"ID {ident}"); self.toast("Data berhasil dihapus."); self.load_data_table()
        except Exception as e: QMessageBox.critical(self,"Gagal menghapus",str(e))
    def import_excel(self):
        """Import data penerima from an Excel workbook with preview and row validation."""
        path,_=QFileDialog.getOpenFileName(self,"Pilih File Excel","","Excel Workbook (*.xlsx)")
        if not path:
            return
        required=["nama","nik","alamat","umur","pekerjaan","status_perkawinan","desil",
                  "kondisi_rumah","tanggungan","pendapatan","pendidikan","disabilitas","aset"]
        try:
            frame=pd.read_excel(path,dtype=object)
        except Exception as e:
            QMessageBox.critical(self,"Gagal membaca Excel",f"File tidak dapat dibaca. Pastikan file berformat .xlsx dan tidak rusak.\n\n{e}")
            return
        # Normalize column labels without changing the expected database field names.
        frame.columns=[str(c).strip().lower() for c in frame.columns]
        missing=[c for c in required if c not in frame.columns]
        if missing:
            QMessageBox.warning(self,"Format kolom tidak sesuai",
                "Kolom berikut belum ditemukan:\n• "+"\n• ".join(missing)+
                "\n\nGunakan template Data_Contoh_Penerima_Bansos_SAW.xlsx. Nama kolom harus sesuai dengan template.")
            return
        frame=frame[required]
        existing_rows=self.db.query("SELECT nik FROM calon_penerima")
        existing={str(r["nik"]).strip() for r in existing_rows}
        seen=set(); valid=[]; issues=[]; preview=[]
        allowed={
            "pekerjaan":set(SCALES["C2"]),
            "status_perkawinan":set(SCALES["C3"]),
            "desil":set(SCALES["C4"]),
            "kondisi_rumah":set(SCALES["C5"]),
            "pendapatan":set(SCALES["C7"]),
            "pendidikan":set(SCALES["C8"]),
            "disabilitas":set(SCALES["C9"]),
            "aset":set(SCALES["C10"]),
        }
        for idx,series in frame.iterrows():
            excel_row=int(idx)+2
            raw={k:series[k] for k in required}
            # Ignore fully blank worksheet rows.
            if all(pd.isna(v) or str(v).strip()=="" for v in raw.values()):
                continue
            row={}; errors=[]
            for key in required:
                value=raw[key]
                if pd.isna(value): value=""
                if key in ("nama","alamat"):
                    row[key]=str(value).strip()
                elif key=="nik":
                    if isinstance(value,(int,float)) and not isinstance(value,bool):
                        try: value=str(int(value))
                        except Exception: value=""
                    else: value=str(value).strip()
                    # Excel may coerce a 16-digit identifier to a number and drop leading zeroes.
                    if value.isdigit() and len(value)<16: value=value.zfill(16)
                    row[key]=value
                elif key in ("umur","tanggungan"):
                    try:
                        num=float(value)
                        if not num.is_integer(): raise ValueError()
                        row[key]=int(num)
                    except Exception:
                        row[key]=None
                else:
                    row[key]=str(value).strip()
            for key in ("nama","alamat"):
                if not row[key]: errors.append(f"{key} kosong")
            if not row["nik"].isdigit() or len(row["nik"])!=16:
                errors.append("NIK harus 16 digit angka")
            if row["nik"] in existing:
                errors.append("NIK sudah ada di database")
            if row["nik"] in seen:
                errors.append("NIK duplikat di file Excel")
            if row["nik"]: seen.add(row["nik"])
            if row["umur"] is None or not 0<=row["umur"]<=120:
                errors.append("umur harus angka 0–120")
            if row["tanggungan"] is None or not 0<=row["tanggungan"]<=30:
                errors.append("tanggungan harus angka 0–30")
            for key,choices in allowed.items():
                if row[key] not in choices:
                    errors.append(f"{key} tidak sesuai pilihan aplikasi")
            if errors:
                status="GAGAL: "+"; ".join(errors)
                issues.append((excel_row,status))
            else:
                status="VALID"
                valid.append(tuple(row[k] for k in required))
            preview.append((excel_row,row,status))

        if not preview:
            QMessageBox.information(self,"Tidak ada data","File Excel tidak berisi baris data untuk diimpor.")
            return

        dlg=QDialog(self); dlg.setWindowTitle("Pratinjau Impor Excel"); dlg.resize(1180,680)
        lay=QVBoxLayout(dlg); lay.setContentsMargins(22,20,22,18); lay.setSpacing(12)
        lay.addWidget(label("Pratinjau Impor Data Penerima",18,True))
        lay.addWidget(label(Path(path).name,9,False,C["muted"]))
        summary=QHBoxLayout()
        summary.addWidget(self.stat_card("TOTAL BARIS",str(len(preview)),"Baris terisi pada Excel",C["primary_dark"]))
        summary.addWidget(self.stat_card("DATA VALID",str(len(valid)),"Siap dimasukkan",C["success"]))
        summary.addWidget(self.stat_card("DATA BERMASALAH",str(len(issues)),"Akan dilewati",C["danger"]))
        lay.addLayout(summary)
        table=QTableWidget(len(preview),5)
        table.setHorizontalHeaderLabels(["Baris Excel","Nama","NIK","Alamat","Status Validasi"])
        table.verticalHeader().setVisible(False); table.setAlternatingRowColors(True)
        table.setEditTriggers(QAbstractItemView.NoEditTriggers); table.setSelectionBehavior(QAbstractItemView.SelectRows)
        table.horizontalHeader().setSectionResizeMode(QHeaderView.Stretch)
        for i,(excel_row,row,status) in enumerate(preview):
            vals=[excel_row,row["nama"],row["nik"],row["alamat"],status]
            for j,val in enumerate(vals):
                item=QTableWidgetItem(str(val));
                if j==4: item.setForeground(QColor(C["success"] if status=="VALID" else C["danger"]))
                table.setItem(i,j,item)
        lay.addWidget(table,1)
        if issues:
            issue_text="\n".join([f"Baris {r}: {msg}" for r,msg in issues[:20]])
            if len(issues)>20: issue_text+=f"\n... dan {len(issues)-20} baris bermasalah lainnya."
            note=QLabel("Data bermasalah akan dilewati:\n"+issue_text); note.setWordWrap(True)
            note.setStyleSheet(f"background:#FFF4F3;color:{C['danger']};padding:10px;border-radius:8px;")
            lay.addWidget(note)
        buttons=QHBoxLayout(); buttons.addStretch()
        cancel=AnimatedButton("Batal","light"); cancel.clicked.connect(dlg.reject); buttons.addWidget(cancel)
        do_import=AnimatedButton(f"Impor {len(valid)} Data Valid","primary"); do_import.setEnabled(bool(valid)); buttons.addWidget(do_import)
        lay.addLayout(buttons)
        def commit_import():
            if not valid: return
            if QMessageBox.question(dlg,"Konfirmasi Impor",
                f"Masukkan {len(valid)} data valid ke database?\n{len(issues)} baris bermasalah akan dilewati.")!=QMessageBox.Yes:
                return
            conn=None; cur=None
            try:
                conn=self.db.connect(); cur=conn.cursor()
                sql="""INSERT INTO calon_penerima
                (nama,nik,alamat,umur,pekerjaan,status_perkawinan,desil,kondisi_rumah,tanggungan,pendapatan,pendidikan,disabilitas,aset)
                VALUES(%s,%s,%s,%s,%s,%s,%s,%s,%s,%s,%s,%s,%s)"""
                cur.executemany(sql,valid); inserted=cur.rowcount; conn.commit()
                self.db.log(self.user["id"],"Impor Excel calon penerima",f"Berhasil impor {inserted} data; {len(issues)} baris dilewati")
                dlg.accept(); self.load_data_table()
                QMessageBox.information(self,"Impor selesai",
                    f"Impor berhasil.\n\nData masuk: {inserted}\nData dilewati: {len(issues)}\n\nSilakan periksa kembali tabel Data Penerima.")
                self.toast(f"{inserted} data berhasil diimpor.")
            except Exception as e:
                if conn: conn.rollback()
                QMessageBox.critical(dlg,"Impor gagal",f"Tidak ada data yang disimpan karena proses database gagal.\n\n{e}")
            finally:
                if cur: cur.close()
                if conn: conn.close()
        do_import.clicked.connect(commit_import)
        dlg.exec()

    def export_data(self):
        path,_=QFileDialog.getSaveFileName(self,"Ekspor Data","","Excel (*.xlsx)")
        if not path: return
        rows=self.db.query("SELECT nama,nik,alamat,umur,pekerjaan,status_perkawinan,desil,kondisi_rumah,tanggungan,pendapatan,pendidikan,disabilitas,aset FROM calon_penerima ORDER BY id")
        try: pd.DataFrame(rows).to_excel(path,index=False); self.toast("Data berhasil diekspor.")
        except Exception as e: QMessageBox.critical(self,"Ekspor gagal",str(e))
    def get_alternatives(self):
        rows=self.db.query("SELECT * FROM calon_penerima ORDER BY id"); alts=[]
        for r in rows:
            scores={}
            for code,field in FIELD_CRITERIA.items():
                if code=="C6": scores[code]=max(1,int(r[field])+1)
                elif code=="C1":
                    age=int(r[field]); group="<18 tahun" if age<18 else "18-40 tahun" if age<=40 else "41-60 tahun" if age<=60 else ">60 tahun"
                    scores[code]=int(SCALES["C1"][group])
                else: scores[code]=int(SCALES[code][str(r[field])])
            alts.append({"id":r["id"],"nama":r["nama"],"scores":scores})
        return alts

    def page_calculation(self):
        p,o=self.page_base(
            "Perhitungan SAW",
            "Hasil perhitungan, matriks keputusan, normalisasi, dan perangkingan calon penerima"
        )

        # Area ringkasan alternatif/kriteria/ambang sengaja dihilangkan.
        # Ruang vertikal diprioritaskan untuk menampilkan hasil analisis.
        toolbar=QHBoxLayout()
        toolbar.setSpacing(8)

        run=AnimatedButton("▶  Mulai Perhitungan","primary")
        run.clicked.connect(self.calculate)
        toolbar.addWidget(run)

        save=AnimatedButton("Simpan Hasil","light")
        save.clicked.connect(self.save_result)
        toolbar.addWidget(save)

        ex=AnimatedButton("Ekspor Excel","light")
        ex.clicked.connect(self.export_saw_excel)
        toolbar.addWidget(ex)

        pdf=AnimatedButton("Ekspor PDF","light")
        pdf.clicked.connect(self.export_saw_pdf)
        toolbar.addWidget(pdf)

        toolbar.addStretch()
        o.addLayout(toolbar)

        self.calc_status=label(
            "Jalankan perhitungan untuk menampilkan hasil perangkingan dan detail matriks.",
            8,False,C["muted"]
        )
        self.calc_status.setWordWrap(True)
        o.addWidget(self.calc_status)

        result_box=card_frame()
        result_box.setSizePolicy(QSizePolicy.Expanding,QSizePolicy.Expanding)
        rb=QVBoxLayout(result_box)
        rb.setContentsMargins(14,12,14,14)
        rb.setSpacing(8)

        header=QHBoxLayout()
        header.addWidget(label("Hasil Analisis",14,True,C["text"]))
        header.addStretch()
        header.addWidget(label(
            "Perangkingan  •  Matriks Keputusan  •  Matriks Normalisasi",
            8,False,C["muted"]
        ))
        rb.addLayout(header)

        self.calc_tabs=QTabWidget()
        self.calc_tabs.setSizePolicy(QSizePolicy.Expanding,QSizePolicy.Expanding)
        self.calc_tabs.setDocumentMode(True)
        self.calc_tabs.setMinimumHeight(360)
        rb.addWidget(self.calc_tabs,1)

        o.addWidget(result_box,1)
        return p

    def calculate(self):
        try:
            self.alternatives=self.get_alternatives()
            self.criteria=self.db.query("SELECT kode,nama,jenis,bobot FROM kriteria WHERE aktif=1 ORDER BY kode")
            weights={x["kode"]:float(x["bobot"]) for x in self.criteria}
            cfg=self.db.query("SELECT nilai FROM pengaturan_aplikasi WHERE nama_pengaturan='threshold_rekomendasi'")
            threshold=float(cfg[0]["nilai"]) if cfg else .60
            self.threshold_used=threshold
            self.weights_used=dict(weights)
            self.normalized,self.ranked,maxima=SAW.calculate(self.alternatives,self.criteria,weights,threshold)
            self.calc_tabs.clear()
            decision=[{"nama":a["nama"],**a["scores"]} for a in self.alternatives]
            norm=[{"nama":n["nama"],**{c["kode"]:round(n[c["kode"]],6) for c in self.criteria}} for n in self.normalized]
            self.calc_tabs.addTab(self.table(["Ranking","Nama","Nilai Preferensi","Status"],self.ranked,["ranking","nama","preferensi","status"]),"Perangkingan")
            self.calc_tabs.addTab(self.table(["Nama"]+[c["kode"] for c in self.criteria],decision,["nama"]+[c["kode"] for c in self.criteria]),"Matriks Keputusan")
            self.calc_tabs.addTab(self.table(["Nama"]+[c["kode"] for c in self.criteria],norm,["nama"]+[c["kode"] for c in self.criteria]),"Matriks Normalisasi")
            self.calc_status.setText(f"Perhitungan selesai: {len(self.ranked)} alternatif diproses. Bobot total 100%.")
            self.toast("Perhitungan SAW berhasil.")
        except Exception as e: QMessageBox.critical(self,"Perhitungan gagal",str(e))
    def save_result(self):
        if not self.ranked: QMessageBox.information(self,"Belum ada hasil","Jalankan perhitungan terlebih dahulu."); return
        conn=self.db.connect(); cur=conn.cursor()
        try:
            cur.execute("INSERT INTO hasil_perhitungan(dihitung_oleh,jumlah_alternatif,catatan) VALUES(%s,%s,%s)",(self.user["id"],len(self.ranked),"Perhitungan SAW"))
            rid=cur.lastrowid
            for r in self.ranked:
                cur.execute("INSERT INTO detail_perhitungan(hasil_id,calon_id,nilai_preferensi,ranking,status_rekomendasi) VALUES(%s,%s,%s,%s,%s)",(rid,r["id"],r["preferensi"],r["ranking"],r["status"]))
            for n in self.normalized:
                raw=next(a for a in self.alternatives if a["id"]==n["id"])
                for c in self.criteria:
                    code=c["kode"]; cur.execute("INSERT INTO detail_matriks(hasil_id,calon_id,kode_kriteria,nilai_awal,nilai_normalisasi) VALUES(%s,%s,%s,%s,%s)",(rid,n["id"],code,raw["scores"][code],n[code]))
            threshold_snapshot=float(getattr(self,"threshold_used",0.60))
            for c in self.criteria:
                cur.execute("INSERT INTO hasil_bobot(hasil_id,kode_kriteria,nama_kriteria,bobot,threshold_rekomendasi) VALUES(%s,%s,%s,%s,%s)",
                            (rid,c["kode"],c["nama"],float(c["bobot"]),threshold_snapshot))
            conn.commit(); self.db.log(self.user["id"],"Simpan hasil SAW",f"Hasil ID {rid}"); self.toast("Hasil perhitungan dan snapshot bobot berhasil tersimpan.")
        except Exception as e: conn.rollback(); QMessageBox.critical(self,"Gagal menyimpan",str(e))
        finally: cur.close(); conn.close()
    def export_saw_excel(self):
        if not self.ranked: QMessageBox.information(self,"Belum ada hasil","Jalankan perhitungan terlebih dahulu."); return
        path,_=QFileDialog.getSaveFileName(self,"Ekspor Hasil SAW","","Excel (*.xlsx)")
        if path:
            with pd.ExcelWriter(path,engine="openpyxl") as w:
                pd.DataFrame(self.ranked).to_excel(w,sheet_name="Perangkingan",index=False)
                pd.DataFrame([{"nama":a["nama"],**a["scores"]} for a in self.alternatives]).to_excel(w,sheet_name="Matriks_Keputusan",index=False)
                pd.DataFrame(self.normalized).to_excel(w,sheet_name="Normalisasi",index=False)
                pd.DataFrame(self.criteria).to_excel(w,sheet_name="Kriteria_Bobot",index=False)
            self.toast("Laporan Excel berhasil diekspor.")
    def export_saw_pdf(self):
        if not self.ranked: QMessageBox.information(self,"Belum ada hasil","Jalankan perhitungan terlebih dahulu."); return
        path,_=QFileDialog.getSaveFileName(self,"Ekspor PDF","","PDF (*.pdf)")
        if not path: return
        doc=SimpleDocTemplate(path,pagesize=landscape(A4)); styles=getSampleStyleSheet()
        data=[["Ranking","Nama","Nilai Preferensi","Status"]]+[[r["ranking"],r["nama"],f'{r["preferensi"]:.5f}',r["status"]] for r in self.ranked]
        t=Table(data,repeatRows=1); t.setStyle(TableStyle([("BACKGROUND",(0,0),(-1,0),colors.HexColor(C["primary"])),("TEXTCOLOR",(0,0),(-1,0),colors.white),("GRID",(0,0),(-1,-1),.4,colors.grey),("ROWBACKGROUNDS",(0,1),(-1,-1),[colors.white,colors.HexColor("#F2FAFA")]),("PADDING",(0,0),(-1,-1),7)]))
        doc.build([Paragraph("LAPORAN HASIL PERHITUNGAN SPK BANSOS - METODE SAW",styles["Title"]),Paragraph(datetime.now().strftime("%d-%m-%Y %H:%M"),styles["Normal"]),Spacer(1,14),t])
        self.toast("Laporan PDF berhasil diekspor.")

    def page_criteria(self):
        p,o=self.page_base(
            "Kriteria & Bobot",
            "Atur prioritas penilaian dan kontribusi setiap kriteria dalam perhitungan SAW"
        )

        scroll=QScrollArea()
        scroll.setWidgetResizable(True)
        scroll.setFrameShape(QFrame.NoFrame)
        scroll.setHorizontalScrollBarPolicy(Qt.ScrollBarAlwaysOff)
        scroll.setVerticalScrollBarPolicy(Qt.ScrollBarAsNeeded)
        scroll.setStyleSheet(
            "QScrollArea{background:transparent;border:0;}"
            "QScrollBar:vertical{background:#EAF0F3;width:8px;margin:2px;}"
            "QScrollBar::handle:vertical{background:#B7C9D1;border-radius:4px;min-height:32px;}"
            "QScrollBar::handle:vertical:hover{background:#00CED1;}"
            "QScrollBar::add-line:vertical,QScrollBar::sub-line:vertical{height:0;}"
        )

        content=QWidget()
        content.setStyleSheet("background:transparent;")
        root=QVBoxLayout(content)
        root.setContentsMargins(2,4,10,14)
        root.setSpacing(14)

        rows=self.db.query("SELECT * FROM kriteria ORDER BY kode")
        self.weight_inputs={}
        self.weight_bars={}

        # Header panel: title, explanation, and quick actions
        hero=card_frame()
        hero_layout=QHBoxLayout(hero)
        hero_layout.setContentsMargins(20,16,20,16)
        hero_layout.setSpacing(14)

        icon_box=QLabel("⚖")
        icon_box.setFixedSize(48,48)
        icon_box.setAlignment(Qt.AlignCenter)
        icon_box.setStyleSheet(
            "background:#DDF7F7;color:#00999D;border-radius:13px;"
            "font-size:21pt;font-weight:800;"
        )
        hero_layout.addWidget(icon_box)

        hero_text=QVBoxLayout()
        hero_text.setSpacing(3)
        hero_text.addWidget(label("Pengaturan Bobot Kriteria",14,True,C["text"]))
        subtitle=label(
            "Tentukan seberapa besar pengaruh setiap kriteria terhadap nilai preferensi akhir.",
            8,False,C["muted"]
        )
        subtitle.setWordWrap(True)
        hero_text.addWidget(subtitle)
        hero_layout.addLayout(hero_text,1)

        equal=AnimatedButton("Bagi Rata","light")
        reset=AnimatedButton("Reset Default","light")
        equal.setMinimumHeight(36)
        reset.setMinimumHeight(36)
        hero_layout.addWidget(equal)
        hero_layout.addWidget(reset)
        if self.user["role"]!="administrator":
            equal.hide()
            reset.hide()
        root.addWidget(hero)

        # Weight total and validation status
        total_card=card_frame()
        total_layout=QVBoxLayout(total_card)
        total_layout.setContentsMargins(18,13,18,13)
        total_layout.setSpacing(8)

        total_head=QHBoxLayout()
        total_head.addWidget(label("Total distribusi bobot",10,True,C["text"]))
        total_head.addStretch()
        self.weight_total=label("",10,True,C["primary_dark"])
        total_head.addWidget(self.weight_total)
        total_layout.addLayout(total_head)

        self.weight_total_bar=QProgressBar()
        self.weight_total_bar.setRange(0,100)
        self.weight_total_bar.setTextVisible(False)
        self.weight_total_bar.setFixedHeight(10)
        self.weight_total_bar.setStyleSheet(
            "QProgressBar{background:#EAF1F4;border:0;border-radius:5px;}"
            f"QProgressBar::chunk{{background:{C['primary']};border-radius:5px;}}"
        )
        total_layout.addWidget(self.weight_total_bar)

        validation_note=label(
            "Pastikan total seluruh bobot tepat 100% sebelum menyimpan konfigurasi.",
            8,False,C["muted"]
        )
        total_layout.addWidget(validation_note)
        root.addWidget(total_card)

        # Two-column criterion cards: readable labels and direct numeric editing
        section_head=QHBoxLayout()
        section_head.addWidget(label("Daftar Kriteria",12,True,C["text"]))
        section_head.addStretch()
        section_head.addWidget(label(f"{len(rows)} parameter penilaian",8,False,C["muted"]))
        root.addLayout(section_head)

        grid_host=QWidget()
        grid=QGridLayout(grid_host)
        grid.setContentsMargins(0,0,0,0)
        grid.setHorizontalSpacing(12)
        grid.setVerticalSpacing(12)

        for index,r in enumerate(rows):
            code=str(r["kode"])
            name_text=str(r["nama"])

            item=card_frame()
            item.setMinimumHeight(112)
            item.setSizePolicy(QSizePolicy.Expanding,QSizePolicy.Fixed)
            il=QVBoxLayout(item)
            il.setContentsMargins(15,12,15,12)
            il.setSpacing(8)

            top=QHBoxLayout()
            code_badge=QLabel(code)
            code_badge.setAlignment(Qt.AlignCenter)
            code_badge.setFixedSize(42,26)
            code_badge.setStyleSheet(
                "background:#E2F8F8;color:#008F94;border-radius:7px;"
                "font-size:8pt;font-weight:800;"
            )
            top.addWidget(code_badge)
            name=label(name_text,10,True,C["text"])
            name.setWordWrap(True)
            top.addWidget(name,1)
            top.addWidget(label("BOBOT",7,True,C["muted"]))
            il.addLayout(top)

            bottom=QHBoxLayout()
            bar=QProgressBar()
            bar.setRange(0,100)
            bar.setTextVisible(False)
            bar.setFixedHeight(9)
            bar.setMinimumWidth(60)
            bar.setStyleSheet(
                "QProgressBar{background:#EAF1F4;border:0;border-radius:4px;}"
                f"QProgressBar::chunk{{background:{C['primary']};border-radius:4px;}}"
            )

            spin=QDoubleSpinBox()
            spin.setRange(0,100)
            spin.setDecimals(2)
            spin.setSuffix(" %")
            spin.setValue(float(r["bobot"])*100)
            spin.setFixedSize(112,34)
            if self.user["role"]!="administrator":
                spin.setEnabled(False)

            self.weight_inputs[code]=spin
            self.weight_bars[code]=bar
            bottom.addWidget(bar,1)
            bottom.addWidget(spin)
            il.addLayout(bottom)

            grid.addWidget(item,index//2,index%2)
            spin.valueChanged.connect(lambda _v: self.update_weight_total())

        if len(rows)%2:
            spacer=QWidget()
            spacer.setSizePolicy(QSizePolicy.Expanding,QSizePolicy.Fixed)
            grid.addWidget(spacer,(len(rows)-1)//2,1)

        root.addWidget(grid_host)

        # Recommendation threshold remains configurable but visually separated
        cfg=self.db.query(
            "SELECT nilai FROM pengaturan_aplikasi "
            "WHERE nama_pengaturan='threshold_rekomendasi'"
        )
        threshold=QDoubleSpinBox()
        threshold.setRange(0,1)
        threshold.setSingleStep(.05)
        threshold.setDecimals(2)
        threshold.setValue(float(cfg[0]["nilai"]) if cfg else .60)
        threshold.setFixedSize(112,36)
        if self.user["role"]!="administrator":
            threshold.setEnabled(False)

        threshold_card=card_frame()
        th=QHBoxLayout(threshold_card)
        th.setContentsMargins(18,13,18,13)
        th.setSpacing(12)
        th_icon=QLabel("✓")
        th_icon.setFixedSize(34,34)
        th_icon.setAlignment(Qt.AlignCenter)
        th_icon.setStyleSheet(
            "background:#E8F8EF;color:#258A58;border-radius:10px;"
            "font-size:14pt;font-weight:800;"
        )
        th.addWidget(th_icon)
        th_text=QVBoxLayout()
        th_text.setSpacing(2)
        th_text.addWidget(label("Ambang rekomendasi",10,True,C["text"]))
        th_text.addWidget(label(
            "Nilai minimum preferensi untuk masuk rekomendasi.",
            8,False,C["muted"]
        ))
        th.addLayout(th_text,1)
        th.addWidget(threshold)
        root.addWidget(threshold_card)

        help_text=(
            "Perubahan bobot akan digunakan pada perhitungan SAW berikutnya."
            if self.user["role"]=="administrator"
            else "Mode baca saja: hanya administrator yang dapat mengubah konfigurasi bobot."
        )
        help_label=label(help_text,8,False,C["muted"])
        help_label.setWordWrap(True)
        root.addWidget(help_label)

        save_button=AnimatedButton("Simpan Konfigurasi","primary")
        save_button.setMinimumHeight(42)
        if self.user["role"]!="administrator":
            save_button.hide()

        def save():
            if self.user["role"]!="administrator":
                QMessageBox.warning(
                    self,"Akses terbatas",
                    "Hanya administrator yang dapat mengubah bobot kriteria."
                )
                return

            values={k:e.value() for k,e in self.weight_inputs.items()}
            total=sum(values.values())
            if not math.isclose(total,100,abs_tol=.01):
                QMessageBox.warning(
                    self,"Bobot tidak valid",
                    f"Total bobot saat ini {total:.2f}%. Total harus tepat 100%."
                )
                return

            conn=self.db.connect()
            cur=conn.cursor()
            try:
                for key,value in values.items():
                    cur.execute(
                        "UPDATE kriteria SET bobot=%s WHERE kode=%s",
                        (value/100,key)
                    )
                cur.execute(
                    "INSERT INTO pengaturan_aplikasi(nama_pengaturan,nilai) "
                    "VALUES('threshold_rekomendasi',%s) "
                    "ON DUPLICATE KEY UPDATE nilai=VALUES(nilai)",
                    (str(threshold.value()),)
                )
                conn.commit()
                self.db.log(
                    self.user["id"],
                    "Ubah kriteria dan bobot",
                    json.dumps(values,ensure_ascii=False)
                )
                self.toast("Konfigurasi bobot berhasil disimpan.")
            except Exception as exc:
                conn.rollback()
                QMessageBox.critical(self,"Gagal menyimpan konfigurasi",str(exc))
            finally:
                cur.close()
                conn.close()

        save_button.clicked.connect(save)
        save_row=QHBoxLayout()
        save_row.addStretch()
        save_row.addWidget(save_button)
        root.addLayout(save_row)
        root.addStretch(1)

        equal.clicked.connect(self.distribute_weights)
        reset.clicked.connect(self.reset_weights)

        scroll.setWidget(content)
        o.addWidget(scroll,1)
        self.update_weight_total()
        return p

    def distribute_weights(self):
        if not self.weight_inputs: return
        each=round(100/len(self.weight_inputs),2)
        keys=list(self.weight_inputs)
        for i,k in enumerate(keys):
            self.weight_inputs[k].setValue(round(100-sum(self.weight_inputs[x].value() for x in keys[:i])-each*(len(keys)-i-1),2) if i==len(keys)-1 else each)
        self.update_weight_total()
    def reset_weights(self):
        defaults={code:weight*100 for code,name,kind,weight in CRITERIA_DEFAULTS}
        for code,e in self.weight_inputs.items():
            if code in defaults: e.setValue(defaults[code])
        self.update_weight_total()
    def update_weight_total(self):
        total=sum(e.value() for e in self.weight_inputs.values())
        for code,e in self.weight_inputs.items():
            if code in self.weight_bars: self.weight_bars[code].setValue(int(round(e.value())))
        valid=math.isclose(total,100,abs_tol=.01)
        self.weight_total.setText(f"Total bobot: {total:.2f}%  {'✓ VALID' if valid else '• BELUM 100%'}")
        self.weight_total.setStyleSheet(f"color:{C['success'] if valid else C['danger']};font-weight:700;")
        if hasattr(self,"weight_total_bar"):
            self.weight_total_bar.setValue(max(0,min(100,int(round(total)))))
    def load_scales(self):
        for code in SCALES:
            rows=self.db.query("SELECT nilai FROM pengaturan_aplikasi WHERE nama_pengaturan=%s",("scale_"+code,))
            if rows:
                try:
                    parsed=json.loads(rows[0]["nilai"])
                    if set(parsed)==set(SCALES[code]) and all(int(v)>0 for v in parsed.values()): SCALES[code].update({k:int(v) for k,v in parsed.items()})
                except Exception: pass
    def page_scales(self):
        p,o=self.page_base(
            "Skala Penilaian",
            "Kelola nilai setiap kategori yang digunakan dalam konversi data sebelum perhitungan SAW."
        )

        names={
            "C1":"Umur","C2":"Pekerjaan","C3":"Status Perkawinan",
            "C4":"Desil","C5":"Kondisi Rumah","C6":"Jumlah Tanggungan",
            "C7":"Pendapatan","C8":"Pendidikan","C9":"Disabilitas","C10":"Aset"
        }
        descriptions={
            "C1":"Pengelompokan usia calon penerima",
            "C2":"Kondisi pekerjaan dan sumber penghasilan",
            "C3":"Status perkawinan calon penerima",
            "C4":"Kelompok desil kesejahteraan",
            "C5":"Kelayakan kondisi tempat tinggal",
            "C6":"Jumlah anggota keluarga yang ditanggung",
            "C7":"Kelompok pendapatan rumah tangga",
            "C8":"Pendidikan terakhir calon penerima",
            "C9":"Kondisi disabilitas calon penerima",
            "C10":"Kepemilikan aset produktif"
        }

        # Intro panel
        intro=card_frame()
        intro.setMinimumHeight(88)
        il=QHBoxLayout(intro)
        il.setContentsMargins(20,14,20,14)
        il.setSpacing(14)
        mark=QLabel("✦")
        mark.setFixedSize(44,44)
        mark.setAlignment(Qt.AlignCenter)
        mark.setStyleSheet(
            f"background:{C['soft_teal']};color:{C['primary_dark']};"
            "border-radius:12px;font-size:22px;font-weight:800;"
        )
        il.addWidget(mark,0,Qt.AlignVCenter)
        intro_text=QVBoxLayout()
        intro_text.setSpacing(3)
        intro_text.addWidget(label("Konfigurasi skor kategori",12,True,C["text"]))
        intro_text.addWidget(label(
            "Skor yang lebih tinggi menunjukkan tingkat kebutuhan bantuan yang lebih tinggi. "
            "Sesuaikan nilai berdasarkan kebijakan penilaian yang digunakan.",
            9,False,C["muted"]
        ))
        il.addLayout(intro_text,1)
        info=QLabel("ADMINISTRATOR")
        info.setAlignment(Qt.AlignCenter)
        info.setStyleSheet(
            "background:#E8F8F8;color:#008F93;border-radius:9px;"
            "padding:8px 12px;font-size:8pt;font-weight:800;letter-spacing:1px;"
        )
        if self.user["role"]!="administrator":
            info.setText("MODE BACA")
            info.setStyleSheet(
                "background:#EEF2F5;color:#607785;border-radius:9px;"
                "padding:8px 12px;font-size:8pt;font-weight:800;letter-spacing:1px;"
            )
        il.addWidget(info,0,Qt.AlignVCenter)
        o.addWidget(intro)

        scroll=QScrollArea()
        scroll.setWidgetResizable(True)
        scroll.setFrameShape(QFrame.NoFrame)
        scroll.setHorizontalScrollBarPolicy(Qt.ScrollBarAlwaysOff)
        scroll.setVerticalScrollBarPolicy(Qt.ScrollBarAsNeeded)
        scroll.setStyleSheet(
            "QScrollArea{background:transparent;border:0;}"
            "QScrollBar:vertical{background:#EAF0F3;width:8px;margin:2px;}"
            "QScrollBar::handle:vertical{background:#B8C9D1;border-radius:4px;min-height:32px;}"
            "QScrollBar::handle:vertical:hover{background:#00CED1;}"
            "QScrollBar::add-line:vertical,QScrollBar::sub-line:vertical{height:0;}"
        )

        body=QWidget()
        body.setStyleSheet("background:transparent;")
        grid=QGridLayout(body)
        grid.setContentsMargins(0,2,8,14)
        grid.setHorizontalSpacing(14)
        grid.setVerticalSpacing(14)
        self.scale_inputs={}
        self.scale_bars={}

        scale_items=list(SCALES.items())
        for idx,(code,mapping) in enumerate(scale_items):
            title=names.get(code,code)
            card=card_frame()
            card.setMinimumWidth(360)
            card.setSizePolicy(QSizePolicy.Expanding,QSizePolicy.Minimum)
            layout=QVBoxLayout(card)
            layout.setContentsMargins(18,16,18,16)
            layout.setSpacing(10)

            heading=QHBoxLayout()
            code_badge=QLabel(code)
            code_badge.setFixedSize(42,30)
            code_badge.setAlignment(Qt.AlignCenter)
            code_badge.setStyleSheet(
                "background:#E4F8F8;color:#008F93;border-radius:8px;"
                "font-weight:800;font-size:9pt;"
            )
            title_col=QVBoxLayout()
            title_col.setSpacing(1)
            title_col.addWidget(label(title,11,True,C["text"]))
            title_col.addWidget(label(descriptions.get(code,"Skor kategori untuk kriteria ini"),8,False,C["muted"]))
            heading.addWidget(code_badge,0,Qt.AlignTop)
            heading.addLayout(title_col,1)
            count=QLabel(f"{len(mapping)} KATEGORI")
            count.setStyleSheet(
                "background:#F1F5F7;color:#718592;border-radius:7px;"
                "padding:5px 8px;font-size:8pt;font-weight:700;"
            )
            heading.addWidget(count,0,Qt.AlignTop)
            layout.addLayout(heading)

            separator=QFrame()
            separator.setFrameShape(QFrame.HLine)
            separator.setStyleSheet("color:#E8EEF1;")
            layout.addWidget(separator)

            for cat,val in mapping.items():
                row_widget=QWidget()
                row=QHBoxLayout(row_widget)
                row.setContentsMargins(0,0,0,0)
                row.setSpacing(10)

                category=QLabel(str(cat))
                category.setWordWrap(True)
                category.setMinimumWidth(110)
                category.setStyleSheet(f"color:{C['text']};font-size:9pt;")
                row.addWidget(category,2)

                bar=QProgressBar()
                bar.setRange(0,100)
                bar.setValue(min(100,int(val)))
                bar.setTextVisible(False)
                bar.setFixedHeight(8)
                bar.setMinimumWidth(65)
                bar.setStyleSheet(
                    "QProgressBar{background:#EDF2F4;border:0;border-radius:4px;}"
                    "QProgressBar::chunk{background:#00CED1;border-radius:4px;}"
                )
                row.addWidget(bar,2)

                spin=QSpinBox()
                spin.setRange(1,100)
                spin.setValue(int(val))
                spin.setFixedSize(82,34)
                spin.setAlignment(Qt.AlignCenter)
                spin.setToolTip(f"Skor untuk {cat}")
                spin.setStyleSheet(
                    "QSpinBox{background:#F8FBFC;border:1px solid #DCE7EB;"
                    "border-radius:8px;padding:4px 6px;color:#183244;font-weight:700;}"
                    "QSpinBox:focus{border:1px solid #00CED1;background:white;}"
                    "QSpinBox:disabled{background:#F1F4F6;color:#71818A;}"
                    "QSpinBox::up-button,QSpinBox::down-button{width:15px;border:0;}"
                )
                if self.user["role"]!="administrator":
                    spin.setEnabled(False)
                self.scale_inputs[(code,cat)]=spin
                self.scale_bars[(code,cat)]=bar
                spin.valueChanged.connect(lambda value,b=bar:b.setValue(min(100,int(value))))
                row.addWidget(spin,0)
                layout.addWidget(row_widget)

            foot=QHBoxLayout()
            foot.addWidget(label("Rentang skor: 1–100",8,False,C["muted"]))
            foot.addStretch()
            foot.addWidget(label("Nilai lebih tinggi = kebutuhan lebih tinggi",8,False,C["muted"]))
            layout.addLayout(foot)
            grid.addWidget(card,idx//2,idx%2)

        grid.setColumnStretch(0,1)
        grid.setColumnStretch(1,1)
        scroll.setWidget(body)
        o.addWidget(scroll,1)

        footer=QFrame()
        footer.setStyleSheet("background:white;border:1px solid #E3EBEF;border-radius:12px;")
        fl=QHBoxLayout(footer)
        fl.setContentsMargins(16,10,16,10)
        note=label("Perubahan skala akan digunakan pada perhitungan SAW berikutnya.",8,False,C["muted"])
        note.setWordWrap(True)
        fl.addWidget(note,1)
        save_btn=AnimatedButton("Simpan Skala Penilaian","primary")
        save_btn.setMinimumHeight(42)
        if self.user["role"]!="administrator":
            save_btn.hide()

        def save():
            updated={}
            for (code,cat),spin in self.scale_inputs.items():
                updated.setdefault(code,{})[cat]=spin.value()
            try:
                for code,mapping in updated.items():
                    self.db.query(
                        "INSERT INTO pengaturan_aplikasi(nama_pengaturan,nilai) "
                        "VALUES(%s,%s) ON DUPLICATE KEY UPDATE nilai=VALUES(nilai)",
                        ("scale_"+code,json.dumps(mapping,ensure_ascii=False)),
                        fetch=False
                    )
                    SCALES[code].update(mapping)
                self.db.log(self.user["id"],"Ubah skala penilaian","Skala kategori diperbarui")
                self.toast("Skala penilaian berhasil disimpan.")
            except Exception as e:
                QMessageBox.critical(self,"Gagal menyimpan skala",str(e))

        save_btn.clicked.connect(save)
        fl.addWidget(save_btn)
        o.addWidget(footer)
        return p

    def page_users(self):
        p,o=self.page_base("Manajemen Pengguna","Kelola akses akun dan status pengguna aplikasi")
        rows=self.db.query("SELECT id,nama_lengkap,username,email,role,aktif,created_at FROM users ORDER BY id")
        admins=sum(1 for r in rows if r.get("role")=="administrator")
        operators=sum(1 for r in rows if r.get("role")=="operator")
        active=sum(1 for r in rows if str(r.get("aktif")) in ("1","True","true"))
        stats=QGridLayout(); stats.setSpacing(12)
        stats.addWidget(self.stat_card("TOTAL AKUN",len(rows),"Akun terdaftar",C["primary_dark"]),0,0)
        stats.addWidget(self.stat_card("ADMINISTRATOR",admins,"Pengelola sistem", "#287E9A"),0,1)
        stats.addWidget(self.stat_card("OPERATOR AKTIF",active,"Akun dengan akses aktif",C["success"]),0,2)
        o.addLayout(stats)
        toolbar=QHBoxLayout()
        search=QLineEdit(); search.setPlaceholderText("Cari nama, username, atau email...")
        search.setClearButtonEnabled(True); search.setMinimumHeight(38)
        toolbar.addWidget(search,1)
        refresh=AnimatedButton("Muat Ulang","light"); toolbar.addWidget(refresh)
        o.addLayout(toolbar)
        o.addWidget(label("Daftar akun pengguna",12,True))
        table=self.table(["ID","Nama","Username","Email","Role","Aktif","Dibuat"],rows,["id","nama_lengkap","username","email","role","aktif","created_at"])
        table.setMinimumHeight(330); table.horizontalHeader().setMinimumHeight(38)
        o.addWidget(table,1)
        btn=AnimatedButton("Aktifkan / Nonaktifkan Pengguna Terpilih","light")
        def reload():
            nonlocal rows
            rows=self.db.query("SELECT id,nama_lengkap,username,email,role,aktif,created_at FROM users ORDER BY id")
            q=search.text().lower()
            filtered=[r for r in rows if q in " ".join(str(v or "") for v in r.values()).lower()]
            new=self.table(["ID","Nama","Username","Email","Role","Aktif","Dibuat"],filtered,["id","nama_lengkap","username","email","role","aktif","created_at"])
            idx=o.indexOf(table_holder[0])
            if idx>=0:
                o.removeWidget(table_holder[0]); table_holder[0].deleteLater(); o.insertWidget(idx,new,1)
            table_holder[0]=new
        table_holder=[table]
        search.textChanged.connect(lambda _:reload()); refresh.clicked.connect(reload)
        def toggle():
            t=table_holder[0]
            if not t.selectedItems():
                QMessageBox.information(self,"Pilih pengguna","Pilih pengguna terlebih dahulu."); return
            uid=int(t.item(t.currentRow(),0).text())
            if uid==self.user["id"]:
                QMessageBox.warning(self,"Tidak diizinkan","Tidak dapat menonaktifkan akun sendiri."); return
            self.db.query("UPDATE users SET aktif=IF(aktif=1,0,1) WHERE id=%s",(uid,),fetch=False)
            self.db.log(self.user["id"],"Ubah status pengguna",f"ID {uid}")
            self.navigate("users")
        btn.clicked.connect(toggle); o.addWidget(btn,0,Qt.AlignRight)
        return p

    def page_activity(self):
        p,o=self.page_base("Aktivitas Pengguna","Jejak audit aktivitas dan perubahan yang terjadi di dalam aplikasi")
        rows=self.db.query("SELECT a.id,u.username,a.aktivitas,a.detail,a.created_at FROM aktivitas_log a LEFT JOIN users u ON u.id=a.user_id ORDER BY a.id DESC LIMIT 500")
        toolbar=QHBoxLayout()
        search=QLineEdit(); search.setPlaceholderText("Cari pengguna, aktivitas, atau detail...")
        search.setClearButtonEnabled(True); search.setMinimumHeight(38)
        toolbar.addWidget(search,1)
        refresh=AnimatedButton("Muat Ulang","light"); toolbar.addWidget(refresh)
        o.addLayout(toolbar)
        stats=QGridLayout(); stats.setSpacing(12)
        stats.addWidget(self.stat_card("LOG DITAMPILKAN",len(rows),"Maksimal 500 aktivitas terbaru",C["primary_dark"]),0,0)
        stats.addWidget(self.stat_card("PENGGUNA TERCATAT",len(set(str(r.get("username") or "") for r in rows)), "Akun yang memiliki aktivitas", "#287E9A"),0,1)
        stats.addWidget(self.stat_card("AKTIVITAS TERBARU",str(rows[0]["created_at"]) if rows else "—","Waktu catatan terakhir",C["success"]),0,2)
        o.addLayout(stats)
        o.addWidget(label("Log aktivitas sistem",12,True))
        table=self.table(["ID","Pengguna","Aktivitas","Detail","Waktu"],rows,["id","username","aktivitas","detail","created_at"])
        table.setMinimumHeight(360); table.horizontalHeader().setMinimumHeight(38)
        o.addWidget(table,1)
        holder=[table]
        def reload():
            fresh=self.db.query("SELECT a.id,u.username,a.aktivitas,a.detail,a.created_at FROM aktivitas_log a LEFT JOIN users u ON u.id=a.user_id ORDER BY a.id DESC LIMIT 500")
            q=search.text().lower()
            filtered=[r for r in fresh if q in " ".join(str(v or "") for v in r.values()).lower()]
            new=self.table(["ID","Pengguna","Aktivitas","Detail","Waktu"],filtered,["id","username","aktivitas","detail","created_at"])
            idx=o.indexOf(holder[0])
            if idx>=0:
                o.removeWidget(holder[0]); holder[0].deleteLater(); o.insertWidget(idx,new,1)
            holder[0]=new
        search.textChanged.connect(lambda _:reload()); refresh.clicked.connect(reload)
        return p

    def page_history(self):
        p,o=self.page_base("Riwayat Perhitungan","Arsip seluruh perhitungan SAW yang telah disimpan")
        toolbar=QHBoxLayout()
        search=QLineEdit(); search.setPlaceholderText("Cari ID, pengguna, atau catatan...")
        refresh=AnimatedButton("Muat Ulang","light")
        toolbar.addWidget(search); toolbar.addStretch(); toolbar.addWidget(refresh); o.addLayout(toolbar)
        rows=self.db.query("SELECT h.id,h.created_at,u.username,h.jumlah_alternatif,h.catatan FROM hasil_perhitungan h LEFT JOIN users u ON u.id=h.dihitung_oleh ORDER BY h.id DESC LIMIT 500")
        table=self.table(["ID","Waktu Perhitungan","Pengguna","Jumlah Alternatif","Catatan"],rows,["id","created_at","username","jumlah_alternatif","catatan"])
        o.addWidget(table,1)
        def reload_rows():
            fresh=self.db.query("SELECT h.id,h.created_at,u.username,h.jumlah_alternatif,h.catatan FROM hasil_perhitungan h LEFT JOIN users u ON u.id=h.dihitung_oleh ORDER BY h.id DESC LIMIT 500")
            filtered=[r for r in fresh if search.text().lower() in " ".join(str(v or "") for v in r.values()).lower()]
            new=self.table(["ID","Waktu Perhitungan","Pengguna","Jumlah Alternatif","Catatan"],filtered,["id","created_at","username","jumlah_alternatif","catatan"])
            current_table=nonlocal_table[0]
            idx=o.indexOf(current_table)
            if idx>=0:
                o.removeWidget(current_table)
                current_table.deleteLater()
                o.insertWidget(idx,new,1)
            nonlocal_table[0]=new
        nonlocal_table=[table]
        search.textChanged.connect(lambda _: reload_rows())
        refresh.clicked.connect(reload_rows)
        buttons=QHBoxLayout()
        detail_btn=AnimatedButton("Lihat Detail Lengkap","primary")
        export_btn=AnimatedButton("Ekspor Riwayat Excel","light")
        buttons.addStretch(); buttons.addWidget(export_btn); buttons.addWidget(detail_btn); o.addLayout(buttons)
        def selected_result_id():
            t=nonlocal_table[0]
            if not t.selectedItems():
                QMessageBox.information(self,"Pilih riwayat","Pilih satu riwayat perhitungan terlebih dahulu."); return None
            return int(t.item(t.currentRow(),0).text())
        def show_detail():
            rid=selected_result_id()
            if rid is None: return
            result=self.db.query("SELECT h.*,u.username FROM hasil_perhitungan h LEFT JOIN users u ON u.id=h.dihitung_oleh WHERE h.id=%s",(rid,))
            if not result: return
            r=result[0]
            dlg=QDialog(self); dlg.setWindowTitle(f"Detail Riwayat Perhitungan #{rid}"); dlg.resize(1100,720)
            dl=QVBoxLayout(dlg); dl.setContentsMargins(20,18,20,18)
            dl.addWidget(label(f"Perhitungan #{rid}",18,True))
            dl.addWidget(label(f"Waktu: {r['created_at']}   •   Pengguna: {r.get('username') or '-'}   •   Alternatif: {r['jumlah_alternatif']}",9,False,C["muted"]))
            tabs=QTabWidget()
            ranking=self.db.query("SELECT d.ranking,c.nama,c.nik,d.nilai_preferensi,d.status_rekomendasi FROM detail_perhitungan d JOIN calon_penerima c ON c.id=d.calon_id WHERE d.hasil_id=%s ORDER BY d.ranking",(rid,))
            tabs.addTab(self.table(["Ranking","Nama","NIK","Nilai Preferensi","Status"],ranking,["ranking","nama","nik","nilai_preferensi","status_rekomendasi"]),"Hasil Ranking")
            matrix=self.db.query("SELECT c.nama,m.kode_kriteria,m.nilai_awal,m.nilai_normalisasi FROM detail_matriks m JOIN calon_penerima c ON c.id=m.calon_id WHERE m.hasil_id=%s ORDER BY c.nama,m.kode_kriteria",(rid,))
            tabs.addTab(self.table(["Nama","Kriteria","Nilai Awal","Nilai Normalisasi"],matrix,["nama","kode_kriteria","nilai_awal","nilai_normalisasi"]),"Matriks & Normalisasi")
            weights=self.db.query("SELECT kode_kriteria,nama_kriteria,bobot,threshold_rekomendasi FROM hasil_bobot WHERE hasil_id=%s ORDER BY kode_kriteria",(rid,))
            if weights:
                wrows=[{"kode":x["kode_kriteria"],"nama":x["nama_kriteria"],"bobot":float(x["bobot"])*100,"threshold":float(x["threshold_rekomendasi"])} for x in weights]
                tabs.addTab(self.table(["Kode","Kriteria","Bobot (%)","Ambang Rekomendasi"],wrows,["kode","nama","bobot","threshold"]),"Snapshot Bobot")
            else:
                # Legacy history from before snapshot feature: show current settings with a clear warning.
                current=self.db.query("SELECT kode,nama,bobot FROM kriteria ORDER BY kode")
                note=QWidget(); nl=QVBoxLayout(note); nl.addWidget(label("Snapshot bobot tidak tersedia untuk riwayat lama. Berikut bobot saat ini, bukan bobot historis.",9,False,C["warning"]))
                nl.addWidget(self.table(["Kode","Kriteria","Bobot Saat Ini (%)"],[{"kode":x["kode"],"nama":x["nama"],"bobot":float(x["bobot"])*100} for x in current],["kode","nama","bobot"]))
                tabs.addTab(note,"Bobot (data lama)")
            dl.addWidget(tabs,1)
            close=AnimatedButton("Tutup","light"); close.clicked.connect(dlg.accept); dl.addWidget(close,0,Qt.AlignRight)
            dlg.exec()
        def export_history():
            path,_=QFileDialog.getSaveFileName(self,"Ekspor Riwayat","","Excel (*.xlsx)")
            if not path: return
            data=self.db.query("SELECT h.id,h.created_at,u.username,h.jumlah_alternatif,h.catatan FROM hasil_perhitungan h LEFT JOIN users u ON u.id=h.dihitung_oleh ORDER BY h.id DESC")
            pd.DataFrame(data).to_excel(path,index=False); self.toast("Riwayat berhasil diekspor.")
        detail_btn.clicked.connect(show_detail); export_btn.clicked.connect(export_history)
        return p
    def page_profile(self):
        p,o=self.page_base("Profil Pengguna","Kelola informasi akun dan keamanan akses pribadi")
        try:
            fresh=self.db.query("SELECT * FROM users WHERE id=%s",(self.user["id"],))
            profile=fresh[0] if fresh else self.user
        except Exception:
            profile=self.user

        hero=card_frame()
        hl=QHBoxLayout(hero); hl.setContentsMargins(24,22,24,22); hl.setSpacing(18)
        avatar=QLabel(str(profile.get("nama_lengkap","U")[:1]).upper())
        avatar.setFixedSize(82,82); avatar.setAlignment(Qt.AlignCenter)
        avatar.setStyleSheet("background:#DDF7F7;color:#008F93;border-radius:41px;font-size:28pt;font-weight:900;")
        hl.addWidget(avatar)
        info=QVBoxLayout(); info.setSpacing(4)
        info.addWidget(label(profile.get("nama_lengkap","Pengguna"),17,True,C["text"]))
        info.addWidget(label("@"+str(profile.get("username","-")),10,False,C["muted"]))
        role=QLabel(str(profile.get("role","operator")).upper())
        role.setStyleSheet("background:#E5F8F8;color:#008F93;border-radius:7px;padding:5px 9px;font-weight:800;font-size:8pt;")
        info.addWidget(role,0,Qt.AlignLeft)
        hl.addLayout(info,1)
        o.addWidget(hero)

        details=card_frame(); dl=QVBoxLayout(details); dl.setContentsMargins(22,18,22,18); dl.setSpacing(12)
        dl.addWidget(label("Informasi akun",12,True))
        for title,key in [("Nama lengkap","nama_lengkap"),("Username","username"),("Email","email"),("Hak akses","role"),("Terdaftar sejak","created_at")]:
            row=QHBoxLayout()
            row.addWidget(label(title,9,False,C["muted"]))
            row.addStretch()
            row.addWidget(label(str(profile.get(key,"-") or "-"),10,True,C["text"]))
            dl.addLayout(row)
        o.addWidget(details)

        security=card_frame(); sl=QHBoxLayout(security); sl.setContentsMargins(18,14,18,14)
        secicon=QLabel("✓"); secicon.setFixedSize(36,36); secicon.setAlignment(Qt.AlignCenter)
        secicon.setStyleSheet("background:#E7F8EF;color:#269B63;border-radius:18px;font-size:16pt;font-weight:800;")
        sl.addWidget(secicon)
        st=QVBoxLayout(); st.addWidget(label("Keamanan akun",10,True)); st.addWidget(label("Gunakan kata sandi yang kuat dan jangan membagikan kredensial kepada pengguna lain.",8,False,C["muted"]))
        sl.addLayout(st,1)
        btn=AnimatedButton("Ubah Password","primary"); btn.clicked.connect(self.change_password); sl.addWidget(btn)
        o.addWidget(security)
        o.addStretch()
        return p

    def change_password(self):
        dlg=QDialog(self); dlg.setWindowTitle("Ubah Password"); lay=QFormLayout(dlg)
        old=QLineEdit(); old.setEchoMode(QLineEdit.Password); new=QLineEdit(); new.setEchoMode(QLineEdit.Password)
        lay.addRow("Password lama",old); lay.addRow("Password baru",new)
        buttons=QDialogButtonBox(QDialogButtonBox.Save|QDialogButtonBox.Cancel); lay.addRow(buttons)
        def save():
            rows=self.db.query("SELECT password_hash FROM users WHERE id=%s",(self.user["id"],))
            if not rows or not self.auth.verify(old.text(),rows[0]["password_hash"]): QMessageBox.warning(dlg,"Gagal","Password lama salah."); return
            if len(new.text())<8: QMessageBox.warning(dlg,"Validasi","Password baru minimal 8 karakter."); return
            self.db.query("UPDATE users SET password_hash=%s WHERE id=%s",(self.auth.hash(new.text()),self.user["id"]),fetch=False); dlg.accept(); self.toast("Password berhasil diubah.")
        buttons.accepted.connect(save); buttons.rejected.connect(dlg.reject); dlg.exec()

    def toast(self,msg,kind="success"):
        Toast(self,msg,kind)

    def page_settings(self):
        p,o=self.page_base("Pengaturan Aplikasi","Informasi sistem, koneksi database, dan preferensi tampilan")
        scroll=QScrollArea()
        scroll.setWidgetResizable(True)
        scroll.setFrameShape(QFrame.NoFrame)
        scroll.setHorizontalScrollBarPolicy(Qt.ScrollBarAlwaysOff)
        scroll.setVerticalScrollBarPolicy(Qt.ScrollBarAsNeeded)
        scroll.setStyleSheet(
            "QScrollArea{background:transparent;border:0;}"
            "QScrollBar:vertical{background:#EAF0F3;width:9px;margin:2px;}"
            "QScrollBar::handle:vertical{background:#B7C9D1;border-radius:4px;min-height:32px;}"
            "QScrollBar::handle:vertical:hover{background:#00CED1;}"
            "QScrollBar::add-line:vertical,QScrollBar::sub-line:vertical{height:0;}"
        )
        content=QWidget()
        content.setMinimumWidth(0)
        body=QVBoxLayout(content)
        body.setContentsMargins(0,4,10,14)
        body.setSpacing(14)

        hero=card_frame()
        hl=QHBoxLayout(hero); hl.setContentsMargins(20,16,20,16); hl.setSpacing(14)
        logo=QLabel("◆"); logo.setFixedSize(48,48); logo.setAlignment(Qt.AlignCenter)
        logo.setStyleSheet("background:#DDF7F7;color:#00979B;border-radius:13px;font-size:23pt;font-weight:900;")
        hl.addWidget(logo)
        identity=QVBoxLayout(); identity.setSpacing(3)
        identity.addWidget(label("SAW BANSOS",15,True,C["text"]))
        identity.addWidget(label("Social Assistance Decision Support System • PySide6 Desktop",9,False,C["muted"]))
        hl.addLayout(identity,1)
        version=QLabel("DESKTOP")
        version.setStyleSheet("background:#E8F8F8;color:#008F93;border-radius:8px;padding:7px 10px;font-weight:800;font-size:8pt;")
        hl.addWidget(version)
        body.addWidget(hero)

        dbbox=card_frame(); dl=QVBoxLayout(dbbox); dl.setContentsMargins(22,18,22,18); dl.setSpacing(9)
        title_row=QHBoxLayout()
        title_row.addWidget(label("Koneksi database",12,True)); title_row.addStretch()
        status=QLabel("●  KONFIGURASI MYSQL")
        status.setStyleSheet("background:#E8F8EF;color:#258A58;border-radius:8px;padding:6px 9px;font-size:8pt;font-weight:800;")
        title_row.addWidget(status); dl.addLayout(title_row)
        for k,v in [("Host",DB_CONFIG["host"]),("Port",DB_CONFIG["port"]),("User",DB_CONFIG["user"]),("Database",DB_CONFIG["database"])]:
            row=QHBoxLayout()
            row.addWidget(label(k,9,False,C["muted"])); row.addStretch()
            row.addWidget(label(str(v),9,True,C["text"])); dl.addLayout(row)
        dl.addWidget(label("Password database dikelola melalui BANSOS_DB_PASSWORD atau DB_CONFIG pada main.py.",8,False,C["muted"]))
        test=AnimatedButton("Uji Koneksi Database","light")
        def test_connection():
            try:
                conn=self.db.connect()
                conn.close()
                QMessageBox.information(self,"Koneksi berhasil","Aplikasi berhasil terhubung ke MySQL.")
            except Exception as e:
                QMessageBox.critical(self,"Koneksi gagal",str(e))
        test.clicked.connect(test_connection)
        dl.addWidget(test,0,Qt.AlignRight)
        body.addWidget(dbbox)

        pref=card_frame(); pl=QVBoxLayout(pref); pl.setContentsMargins(22,18,22,18); pl.setSpacing(9)
        pl.addWidget(label("Preferensi tampilan",12,True))
        for k,v in [("Framework","PySide6 / Qt for Python"),("Tema warna","Turquoise #00CED1 + Navy"),("Mode tampilan","Desktop responsif"),("Penyimpanan","MySQL melalui XAMPP")]:
            row=QHBoxLayout()
            row.addWidget(label(k,9,False,C["muted"])); row.addStretch()
            row.addWidget(label(v,9,True,C["text"])); pl.addLayout(row)
        body.addWidget(pref)

        note=QLabel("Catatan: pastikan layanan MySQL XAMPP aktif sebelum menggunakan fitur aplikasi.")
        note.setWordWrap(True)
        note.setStyleSheet("color:#718493;padding:4px 2px;font-size:9pt;")
        body.addWidget(note)
        body.addStretch(1)

        scroll.setWidget(content)
        o.addWidget(scroll,1)
        return p

    def logout(self):
        if QMessageBox.question(self,"Konfirmasi keluar","Apakah kamu yakin ingin keluar dari aplikasi?")!=QMessageBox.Yes: return
        try: self.db.log(self.user["id"],"Logout","Pengguna keluar dari aplikasi")
        except Exception: pass
        self.close(); self.login_callback()
    def login_callback(self):
        self.login=LoginWindow(self.db,self.auth,self.after_login); self.login.show()
    def after_login(self,user):
        self.user=user
        try: self.db.initialize(); self.load_scales(); self.db.log(user["id"],"Login","Pengguna masuk ke aplikasi")
        except Exception as e: QMessageBox.critical(self,"Database",str(e)); return
        self.close(); self.main=MainWindow(self.db,self.auth,user); self.main.show()

def create_first_admin(db):
    db.initialize()
    print("=== Pembuatan Administrator Pertama ===")
    name=input("Nama administrator: ").strip(); username=input("Username: ").strip(); email=input("Email: ").strip()
    password=getpass.getpass("Password (minimal 8 karakter): ")
    if not all((name,username,email)) or len(password)<8: raise ValueError("Semua data wajib diisi dan password minimal 8 karakter.")
    Auth(db).register_admin = None
    db.query("INSERT INTO users(nama_lengkap,username,email,password_hash,role) VALUES(%s,%s,%s,%s,'administrator')",(name,username,email,Auth.hash(password)),fetch=False)
    print("Administrator berhasil dibuat. Jalankan: python main.py")

def main():
    app=QApplication(sys.argv); app.setApplicationName(APP_NAME); app.setFont(QFont("Segoe UI",10))
    db=Database(); auth=Auth(db)
    if "--create-admin" in sys.argv:
        create_first_admin(db); return 0
    try:
        db.initialize()
        login=LoginWindow(db,auth,lambda user: start_main(app,db,auth,user))
        login.show()
        return app.exec()
    except Exception as e:
        QMessageBox.critical(None,"Gagal memulai aplikasi",f"Tidak dapat menyiapkan database MySQL.\n\n{e}\n\nPastikan MySQL XAMPP aktif.")
        return 1

def start_main(app,db,auth,user):
    try:
        db.initialize(); db.log(user["id"],"Login","Pengguna masuk ke aplikasi")
        window=MainWindow(db,auth,user); window.show()
        app._main_window=window
    except Exception as e: QMessageBox.critical(None,"Database",str(e))

if __name__=="__main__":
    try: sys.exit(main())
    except Exception:
        traceback.print_exc()
        input("Aplikasi berhenti. Tekan Enter untuk keluar...")
