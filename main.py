import os
import sys
from pathlib import Path
from datetime import datetime, date
import pandas as pd
import PyQt5

BASE = Path(__file__).resolve().parent

# Qt'nin Windows platform eklentisinin bulunduğu yolu otomatik belirler.
_qt_klasoru = Path(PyQt5.__file__).resolve().parent
_qwindows_dosyasi = next(_qt_klasoru.rglob("qwindows.dll"), None)
if _qwindows_dosyasi:
    _qt_platform_klasoru = _qwindows_dosyasi.parent
    os.environ["QT_QPA_PLATFORM_PLUGIN_PATH"] = str(_qt_platform_klasoru)
    os.environ["QT_PLUGIN_PATH"] = str(_qt_platform_klasoru.parent)

from PyQt5.QtCore import Qt, QDate,QTimer
from PyQt5.QtGui import QPixmap
from PyQt5.QtWidgets import (
    QApplication, QMainWindow, QDialog, QMessageBox, QFileDialog,
    QTableWidgetItem, QLabel, QFrame, QGridLayout, QSizePolicy,
    QHBoxLayout, QVBoxLayout, QCheckBox, QLineEdit, QHeaderView,QAction, QPushButton,QWidget
)
from PyQt5.uic import loadUi
from pymongo.errors import PyMongoError, DuplicateKeyError
from matplotlib.figure import Figure
from matplotlib.backends.backend_qt5agg import FigureCanvasQTAgg as FigureCanvas

from auth import giris_dogrula
from database import VeritabaniYoneticisi
from classes.models import Musteri, Arac, BakimIslemi
from excel_tools import (
    excelden_musteri_oku,
    excelden_arac_oku,
    excelden_bakim_oku,
    tabloyu_excel_kaydet,
)
from print_tools import tablo_yazdir


# Kullanıcı girişi, parola görünürlüğü ve marka sunumunu yönetir.
class GirisPenceresi(QDialog):
    def __init__(self):
        super().__init__()
        loadUi(str(BASE / "login.ui"), self)
        self._logo_ekle()
        self._parola_gorunurlugu_ekle()
        self.btnLogin.clicked.connect(self.giris_yap)
        self.txtPassword.returnPressed.connect(self.giris_yap)
        self._giris_arayuzu_parlat()
    # Giriş ekranında yeni marka logosunu dengeli boyutta gösterir.
    def _logo_ekle(self):
        logo_yolu = BASE / "assets" / "rayan_brand.png"
        if logo_yolu.exists():
            logo = QPixmap(str(logo_yolu))
            if not logo.isNull():
                self.lblLoginBrand.setText("")
                self.lblLoginBrand.setAlignment(Qt.AlignCenter)
                self.lblLoginBrand.setMinimumHeight(185)
                self.lblLoginBrand.setMaximumHeight(195)
                self.lblLoginBrand.setPixmap(
                    logo.scaled(340, 190, Qt.KeepAspectRatio, Qt.SmoothTransformation)
                )
        self.lblLoginSub.setText("GÜVENLİ OTOMOTİV SERVİS YÖNETİMİ")

    # Kullanıcının yazdığı parolayı isteğe bağlı olarak görünür yapar.
    def _parola_gorunurlugu_ekle(self):
        from PyQt5.QtGui import QPainter, QPen, QColor, QIcon, QPixmap
        from PyQt5.QtWidgets import QToolButton

        def _eye_icon(open_eye: bool) -> QIcon:
            pm = QPixmap(20, 20)
            pm.fill(Qt.transparent)
            p = QPainter(pm)
            p.setRenderHint(QPainter.Antialiasing)
            pen = QPen(QColor("#E5C99B"), 1.8)
            p.setPen(pen)
            p.drawEllipse(2, 5, 16, 10)
            if open_eye:
                p.setBrush(QColor("#E5C99B"))
                p.drawEllipse(8, 8, 4, 4)
            else:
                p.drawLine(3, 17, 17, 3)
            p.end()
            return QIcon(pm)

        self.btnTogglePassword = QToolButton(self.txtPassword)
        self.btnTogglePassword.setIcon(_eye_icon(False))
        self.btnTogglePassword.setCheckable(True)
        self.btnTogglePassword.setCursor(Qt.PointingHandCursor)
        self.btnTogglePassword.setToolTip("Şifreyi göster")
        self.btnTogglePassword.setStyleSheet(
            "QToolButton { border: none; background: transparent; padding: 0px; }"
        )
        self.btnTogglePassword.resize(24, 24)

        def _pos_btn():
            r = self.txtPassword.rect()
            self.btnTogglePassword.move(r.width() - 28, (r.height() - 24) // 2)

        _pos_btn()
        orig_resize = self.txtPassword.resizeEvent

        def _on_resize(event):
            if orig_resize:
                orig_resize(event)
            _pos_btn()

        self.txtPassword.resizeEvent = _on_resize

        margins = self.txtPassword.textMargins()
        self.txtPassword.setTextMargins(margins.left(), margins.top(), 32, margins.bottom())

        def _toggle(checked: bool):
            self.txtPassword.setEchoMode(
                QLineEdit.Normal if checked else QLineEdit.Password
            )
            self.btnTogglePassword.setIcon(_eye_icon(checked))
            self.btnTogglePassword.setToolTip("Şifreyi gizle" if checked else "Şifreyi göster")

        self.btnTogglePassword.toggled.connect(_toggle)

    def _giris_arayuzu_parlat(self):
        self.setWindowFlags(self.windowFlags() & ~Qt.WindowContextHelpButtonHint)

        self.setStyleSheet(
            self.styleSheet()
            + """
            QLineEdit {
                background-color: rgba(20, 25, 35, 0.88);
                border: 1px solid rgba(229, 201, 155, 0.28);
                border-radius: 10px;
                padding: 9px 12px;
                color: #F4EFE6;
                selection-background-color: #E5C99B;
                selection-color: #141923;
            }
            QLineEdit:focus {
                border: 1.5px solid #E5C99B;
                background-color: rgba(26, 32, 45, 0.96);
            }
            QPushButton {
                border-radius: 10px;
                padding: 10px 16px;
                font-weight: 600;
            }
            QPushButton:hover {
                border: 1px solid #E5C99B;
            }
            QPushButton:pressed {
                padding-top: 11px;
                padding-bottom: 9px;
            }
            """
        )

        if hasattr(self, "txtUsername") and self.txtUsername is not None:
            self.txtUsername.returnPressed.connect(
                lambda: self.txtPassword.setFocus() if hasattr(self, "txtPassword") else None
            )
            self.txtUsername.setFocus()

        if hasattr(self, "txtPassword") and self.txtPassword is not None:
            self.txtPassword.returnPressed.connect(self.giris_yap)

        layout = self.layout()
        if layout is not None and not hasattr(self, "lblLoginError"):
            self.lblLoginError = QLabel("", self)
            self.lblLoginError.setObjectName("lblLoginError")
            self.lblLoginError.setAlignment(Qt.AlignCenter)
            self.lblLoginError.setStyleSheet(
                "color: #F28B82; font-size: 12px; font-weight: 500; background: transparent;"
            )
            self.lblLoginError.hide()
            layout.addWidget(self.lblLoginError)
            if hasattr(self, "lblLoginError"):
                if hasattr(self, "txtUsername") and self.txtUsername is not None:
                    self.txtUsername.textChanged.connect(lambda _t: self.lblLoginError.hide())
                if hasattr(self, "txtPassword") and self.txtPassword is not None:
                    self.txtPassword.textChanged.connect(lambda _t: self.lblLoginError.hide())

    def giris_yap(self):
        if giris_dogrula(self.txtUsername.text(), self.txtPassword.text()):
            if hasattr(self, "lblLoginError"):
                self.lblLoginError.hide()
            self.accept()
        else:
            self.txtPassword.clear()
            self.txtPassword.setFocus()
            if hasattr(self, "lblLoginError"):
                self.lblLoginError.setText("Kullanıcı adı veya şifre hatalı.")
                self.lblLoginError.show()
            else:
                QMessageBox.warning(self, "Giriş Başarısız", "Kullanıcı adı veya şifre hatalı.")

# Ana pencere, ekran geçişlerini ve kullanıcı işlemlerini yönetir.
class AnaPencere(QMainWindow):
    def __init__(self, db):
        super().__init__()
        loadUi(str(BASE / "main.ui"), self)
        self.db = db
        self._arayuz_bosluklarini_duzenle()
        self._marka_logosu_kur()
        self._hero_alani_duzenle()
        self._bakim_formunu_duzenle()
        self.secili_musteri = None
        self.secili_arac = None
        self.secili_bakim = None
        self._grafik_kur()
        self._tablolar_kur()
        self._combo_kur()
        self._baglantilari_kur()
        self._hero_gorseli_yukle()
        self.dateMaintenance.setDate(QDate.currentDate())
        self.dateNextService.setDate(QDate.currentDate().addMonths(3))
        self.dateReportFrom.setDate(QDate.currentDate().addMonths(-6))
        self.dateReportTo.setDate(QDate.currentDate())
        self.sayfa_goster(0, "Genel Bakış")
        self.verileri_yenile()

    def _tablolari_hizala(self):
        tablolar = [
            self.tblUpcoming,
            self.tblRecent,
            self.tblCustomers,
            self.tblVehicles,
            self.tblMaintenance,
            self.tblReports,
        ]
        for tablo in tablolar:
            header = tablo.horizontalHeader()
            header.setStretchLastSection(False)
            header.setMinimumSectionSize(90)
            for i in range(tablo.columnCount()):
                baslik_item = tablo.horizontalHeaderItem(i)
                baslik = baslik_item.text() if baslik_item else ""
                if baslik in ("Adres", "İşlem"):
                    header.setSectionResizeMode(i, QHeaderView.Stretch)
                elif baslik in ("Plaka", "Tarih", "Yıl", "Ücret", "Toplam Ücret", "Durum", "Sonraki Bakım"):
                    header.setSectionResizeMode(i, QHeaderView.ResizeToContents)
                else:
                    header.setSectionResizeMode(i, QHeaderView.Interactive)
                    if tablo.columnWidth(i) < 130:
                        tablo.setColumnWidth(i, 145)

    # Tabloların sütunlarını, görünümünü ve seçim davranışını ayarlar.
    def _tablolar_kur(self):
        ayarlar = {
            self.tblUpcoming: ["Plaka", "Müşteri", "Sonraki Bakım", "İşlem"],
            self.tblRecent: ["Plaka", "Müşteri", "Tarih", "İşlem", "Ücret", "Durum"],
            self.tblCustomers: ["Ad Soyad", "Telefon", "E-posta", "Adres"],
            self.tblVehicles: ["Plaka", "Marka", "Model", "Yıl", "Müşteri"],
            self.tblMaintenance: ["Plaka", "Müşteri", "Tarih", "İşlem", "Ücret", "Durum", "Sonraki Bakım"],
            self.tblReports: ["Plaka", "Müşteri", "Tarih", "İşlem", "Toplam Ücret", "Durum"],
        }

        for tablo, basliklar in ayarlar.items():
            tablo.setColumnCount(len(basliklar))
            tablo.setHorizontalHeaderLabels(basliklar)
            tablo.setSelectionBehavior(tablo.SelectRows)
            tablo.setSelectionMode(tablo.SingleSelection)
            tablo.setEditTriggers(tablo.NoEditTriggers)
            tablo.setAlternatingRowColors(True)
            tablo.verticalHeader().setVisible(False)

            header = tablo.horizontalHeader()
            header.setStretchLastSection(False)
            header.setMinimumSectionSize(95)
            header.setDefaultAlignment(Qt.AlignLeft | Qt.AlignVCenter)

            for i, baslik in enumerate(basliklar):
                if baslik in ("Adres", "İşlem"):
                    header.setSectionResizeMode(i, QHeaderView.Stretch)
                elif baslik in ("Plaka", "Tarih", "Yıl", "Ücret", "Toplam Ücret", "Durum"):
                    header.setSectionResizeMode(i, QHeaderView.ResizeToContents)
                else:
                    header.setSectionResizeMode(i, QHeaderView.Interactive)
                    tablo.setColumnWidth(i, 150)
                    
    # Açılır listelerin başlangıç seçeneklerini hazırlar.
    def _combo_kur(self):
        self.cmbMaintenanceStatus.addItems(["Devam Ediyor", "Tamamlandı", "Beklemede"])
        self.cmbReportStatus.addItems(["Tümü", "Devam Ediyor", "Tamamlandı", "Beklemede"])

    # Buton sinyallerini ilgili metotlara bağlar.
    def _baglantilari_kur(self):
        self.btnDashboard.clicked.connect(lambda: self.sayfa_goster(0, "Genel Bakış"))
        self.btnCustomers.clicked.connect(lambda: self.sayfa_goster(1, "Müşteri Yönetimi"))
        self.btnVehicles.clicked.connect(lambda: self.sayfa_goster(2, "Araç Yönetimi"))
        self.btnMaintenance.clicked.connect(lambda: self.sayfa_goster(3, "Servis ve Bakım"))
        self.btnReports.clicked.connect(lambda: self.sayfa_goster(4, "Raporlama ve İstatistik"))
        self.btnLogout.clicked.connect(self.oturumu_kapat)

        self.btnCustomerSearch.clicked.connect(self.musterileri_yukle)
        self.txtCustomerSearch.returnPressed.connect(self.musterileri_yukle)
        self.btnSaveCustomer.clicked.connect(self.musteri_kaydet)
        self.btnUpdateCustomer.clicked.connect(self.musteri_guncelle)
        self.btnDeleteCustomer.clicked.connect(self.musteri_sil)
        self.btnClearCustomer.clicked.connect(self.musteri_form_temizle)
        self.btnImportCustomers.clicked.connect(self.tum_excel_aktar)
        self.btnExportCustomers.clicked.connect(lambda: self.excel_disa_aktar(self.tblCustomers, "musteriler.xlsx"))
        self.btnPrintCustomers.clicked.connect(lambda: self.yazdir(self.tblCustomers, "Müşteri Listesi"))
        self.tblCustomers.cellClicked.connect(self.musteri_sec)

        self.btnVehicleSearch.clicked.connect(self.araclari_yukle)
        self.txtVehicleSearch.returnPressed.connect(self.araclari_yukle)
        self.btnSaveVehicle.clicked.connect(self.arac_kaydet)
        self.btnUpdateVehicle.clicked.connect(self.arac_guncelle)
        self.btnDeleteVehicle.clicked.connect(self.arac_sil)
        self.btnClearVehicle.clicked.connect(self.arac_form_temizle)
        self.btnExportVehicles.clicked.connect(lambda: self.excel_disa_aktar(self.tblVehicles, "araclar.xlsx"))
        self.btnPrintVehicles.clicked.connect(lambda: self.yazdir(self.tblVehicles, "Araç Listesi"))
        self.tblVehicles.cellClicked.connect(self.arac_sec)

        self.btnMaintenanceSearch.clicked.connect(self.bakimlari_yukle)
        self.txtMaintenanceSearch.returnPressed.connect(self.bakimlari_yukle)
        self.btnSaveMaintenance.clicked.connect(self.bakim_kaydet)
        self.btnUpdateMaintenance.clicked.connect(self.bakim_guncelle)
        self.btnDeleteMaintenance.clicked.connect(self.bakim_sil)
        self.btnClearMaintenance.clicked.connect(self.bakim_form_temizle)
        self.btnExportMaintenance.clicked.connect(lambda: self.excel_disa_aktar(self.tblMaintenance, "servis_kayitlari.xlsx"))
        self.btnPrintMaintenance.clicked.connect(lambda: self.yazdir(self.tblMaintenance, "Servis ve Bakım Kayıtları"))
        self.tblMaintenance.cellClicked.connect(self.bakim_sec)

        self.btnRefreshReport.clicked.connect(self.raporu_yenile)
        self.btnExportReport.clicked.connect(lambda: self.excel_disa_aktar(self.tblReports, "servis_raporu.xlsx"))
        self.btnPrintReport.clicked.connect(lambda: self.yazdir(self.tblReports, "Servis Raporu"))

    def oturumu_kapat(self):
        app = QApplication.instance()
        prev_quit_policy = None
        if app is not None:
            prev_quit_policy = app.quitOnLastWindowClosed()
            app.setQuitOnLastWindowClosed(False)

        self.hide()
        try:
            giris = GirisPenceresi(None)
            accepted = giris.exec_() == QDialog.Accepted
            giris.deleteLater()
        finally:
            if app is not None and prev_quit_policy is not None:
                app.setQuitOnLastWindowClosed(prev_quit_policy)

        if accepted:
            self.show()
            self.raise_()
            self.activateWindow()
        else:
            if app is not None:
                app.quit()
            else:
                self.close()

    # Ana menüde seçilen ekranı gösterir.
    def sayfa_goster(self, index, baslik):
        self.stackPages.setCurrentIndex(index)
        self.lblPageTitle.setText(baslik)
        butonlar = [self.btnDashboard, self.btnCustomers, self.btnVehicles, self.btnMaintenance, self.btnReports]
        for sira, buton in enumerate(butonlar):
            buton.setProperty("active", sira == index)
            buton.style().unpolish(buton)
            buton.style().polish(buton)
        if index == 0:
            self.dashboard_yenile()
        elif index == 1:
            self.musterileri_yukle()
        elif index == 2:
            self.musteri_combo_yenile()
            self.araclari_yukle()
        elif index == 3:
            self.arac_combo_yenile()
            self.bakimlari_yukle()
        elif index == 4:
            self.raporu_yenile()

    # Ekran boyutlarını ve ortak aralıkları bütün sayfalarda dengeler.
    def _arayuz_bosluklarini_duzenle(self):
        self.setMinimumSize(1080, 650)
        self.resize(1360, 740)

        for sayfa_adi in [
            "pageDashboard", "pageCustomers", "pageVehicles",
            "pageMaintenance", "pageReports",
        ]:
            sayfa = getattr(self, sayfa_adi, None)
            if sayfa and sayfa.layout():
                sayfa.layout().setContentsMargins(18, 14, 18, 14)
                sayfa.layout().setSpacing(10)

        tablolar = [
            self.tblUpcoming, self.tblRecent, self.tblCustomers,
            self.tblVehicles, self.tblMaintenance, self.tblReports,
        ]
        for tablo in tablolar:
            tablo.setMinimumHeight(160)
            tablo.setSizePolicy(QSizePolicy.Expanding, QSizePolicy.Expanding)
            tablo.setAlternatingRowColors(True)
            tablo.setWordWrap(False)
            tablo.verticalHeader().setDefaultSectionSize(34)
            tablo.verticalHeader().setVisible(False)
            tablo.horizontalHeader().setMinimumSectionSize(82)
            tablo.horizontalHeader().setStretchLastSection(False)

        for tablo in [self.tblUpcoming, self.tblRecent]:
            tablo.setMinimumHeight(155)

        for form_adi in ["customerForm", "vehicleForm", "maintenanceForm"]:
            form = getattr(self, form_adi, None)
            if form:
                form.setSizePolicy(QSizePolicy.Preferred, QSizePolicy.Expanding)

        for govde_adi, form_adi, tablo_adi in [
            ("customerBody", "customerForm", "customerTableBox"),
            ("vehicleBody", "vehicleForm", "vehicleTableBox"),
        ]:
            govde = getattr(self, govde_adi, None)
            form = getattr(self, form_adi, None)
            tablo_alani = getattr(self, tablo_adi, None)
            if govde and govde.layout() and form and tablo_alani:
                form.setMinimumWidth(330)
                form.setMaximumWidth(400)
                tablo_alani.setMinimumWidth(420)
                govde.layout().setSpacing(12)
                govde.layout().setStretch(0, 4)
                govde.layout().setStretch(1, 7)

        if hasattr(self, "chartContainer"):
            self.chartContainer.setMinimumHeight(190)
            self.chartContainer.setSizePolicy(QSizePolicy.Expanding, QSizePolicy.Expanding)

        for arama_satiri_adi in ["customerSearchRow", "vehicleSearchRow", "maintenanceSearchRow"]:
            satir = getattr(self, arama_satiri_adi, None)
            if satir:
                for kontrol in satir.findChildren(QLineEdit):
                    kontrol.setMinimumHeight(40)
                for buton in satir.findChildren(QPushButton):
                    buton.setMinimumHeight(40)

    # Kenar menüsünde ve giriş ekranında kullanılan marka amblemini ekler.
    def _marka_logosu_kur(self):
        logo_yolu = BASE / "assets" / "rayan_mark.png"
        marka_duzeni = self.brandBox.layout()
        if logo_yolu.exists() and marka_duzeni is not None:
            logo = QLabel(self.brandBox)
            logo.setObjectName("lblBrandIcon")
            logo.setAlignment(Qt.AlignCenter)
            logo.setFixedSize(116, 76)
            logo.setPixmap(
                QPixmap(str(logo_yolu)).scaled(112, 72, Qt.KeepAspectRatio, Qt.SmoothTransformation)
            )
            marka_duzeni.insertWidget(0, logo, 0, Qt.AlignHCenter)
        self.lblBrand.setText("RAYAN")
        self.lblBrandSub.setText("AUTO SERVICE")
        self.lblBrand.setAlignment(Qt.AlignCenter)
        self.lblBrandSub.setAlignment(Qt.AlignCenter)

    # Ana sayfa görselini metin ve araç fotoğrafı arasında dengeli böler.
    def _hero_alani_duzenle(self):
        ana_duzen = self.pageDashboard.layout()
        eski_sira = ana_duzen.indexOf(self.lblHero)
        if eski_sira < 0:
            return

        ana_duzen.removeWidget(self.lblHero)
        hero_kart = QFrame(self.pageDashboard)
        hero_kart.setObjectName("heroContainer")
        hero_kart.setMinimumHeight(165)
        hero_kart.setMaximumHeight(185)

        hero_duzen = QHBoxLayout(hero_kart)
        hero_duzen.setContentsMargins(22, 12, 14, 12)
        hero_duzen.setSpacing(18)

        metin_duzen = QVBoxLayout()
        metin_duzen.setContentsMargins(0, 0, 0, 0)
        metin_duzen.setSpacing(7)
        hosgeldin = QLabel("Tekrar Hoş Geldiniz,\nRayan!")
        hosgeldin.setObjectName("lblHeroWelcome")
        hosgeldin.setWordWrap(True)
        aciklama = QLabel("Servis ve bakım süreçlerinizi tek merkezden güvenle yönetin.")
        aciklama.setObjectName("lblHeroSubtitle")
        aciklama.setWordWrap(True)
        metin_duzen.addWidget(hosgeldin)
        metin_duzen.addWidget(aciklama)
        metin_duzen.addStretch(1)

        metin_karti = QWidget(hero_kart)
        metin_karti.setLayout(metin_duzen)
        metin_karti.setMinimumWidth(260)
        metin_karti.setMaximumWidth(400)
        metin_karti.setSizePolicy(QSizePolicy.Preferred, QSizePolicy.Expanding)

        self.lblHero.setParent(hero_kart)
        self.lblHero.setObjectName("lblHeroImage")
        self.lblHero.setText("")
        self.lblHero.setScaledContents(False)
        self.lblHero.setAlignment(Qt.AlignCenter)
        self.lblHero.setMinimumSize(420, 140)
        self.lblHero.setMaximumHeight(160)
        self.lblHero.setSizePolicy(QSizePolicy.Expanding, QSizePolicy.Expanding)

        hero_duzen.addWidget(metin_karti, 0)
        hero_duzen.addWidget(self.lblHero, 1)
        ana_duzen.insertWidget(1, hero_kart)

        # İki bilgi tablosunu aynı satıra alarak yaklaşan bakım uyarılarını görünür tutar.
        for widget in [self.lblUpcomingTitle, self.tblUpcoming, self.lblRecentTitle, self.tblRecent]:
            ana_duzen.removeWidget(widget)

        liste_karti = QWidget(self.pageDashboard)
        liste_karti.setObjectName("dashboardLists")
        liste_duzeni = QHBoxLayout(liste_karti)
        liste_duzeni.setContentsMargins(0, 0, 0, 0)
        liste_duzeni.setSpacing(12)

        for baslik, tablo in [
            (self.lblUpcomingTitle, self.tblUpcoming),
            (self.lblRecentTitle, self.tblRecent),
        ]:
            panel = QFrame(liste_karti)
            panel.setObjectName("dashboardPanel")
            panel_duzeni = QVBoxLayout(panel)
            panel_duzeni.setContentsMargins(12, 10, 12, 12)
            panel_duzeni.setSpacing(7)
            baslik.setParent(panel)
            tablo.setParent(panel)
            panel_duzeni.addWidget(baslik)
            panel_duzeni.addWidget(tablo, 1)
            liste_duzeni.addWidget(panel, 1)

        ana_duzen.addWidget(liste_karti, 1)
        liste_karti.setMinimumHeight(210)
        liste_karti.setMaximumHeight(260)
        for tablo in (self.tblUpcoming, self.tblRecent):
            tablo.setMinimumHeight(155)
            tablo.setMaximumHeight(205)

        ana_duzen.setStretch(0, 0)
        ana_duzen.setStretch(1, 0)
        ana_duzen.setStretch(2, 0)
        ana_duzen.setStretch(3, 0)
        ana_duzen.addStretch(1)

        self.dashboardCards.setMinimumHeight(82)
        self.dashboardCards.setMaximumHeight(96)
        for kart in [
            self.lblTotalCustomersCard, self.lblTotalVehiclesCard,
            self.lblTotalMaintenanceCard, self.lblMonthlyRevenueCard,
        ]:
            kart.setMinimumHeight(80)
            kart.setMaximumHeight(94)

        QTimer.singleShot(0, self._hero_gorseli_yukle)

    # Araç fotoğrafını kırpmadan, oranını koruyarak görsel alana yerleştirir.
    def _hero_gorseli_yukle(self):
        if not hasattr(self, "_hero_source_pixmap"):
            yol = BASE / "assets" / "workshop_banner.png"
            self._hero_source_pixmap = QPixmap(str(yol)) if yol.exists() else QPixmap()
        pixmap = self._hero_source_pixmap
        if pixmap.isNull() or self.lblHero.width() < 10 or self.lblHero.height() < 10:
            return
        hedef = self.lblHero.size()
        scaled = pixmap.scaled(hedef, Qt.KeepAspectRatioByExpanding, Qt.SmoothTransformation)
        x = max(0, (scaled.width() - hedef.width()) // 2)
        y = max(0, (scaled.height() - hedef.height()) // 2)
        self.lblHero.setPixmap(scaled.copy(x, y, hedef.width(), hedef.height()))

    # Küçük veya büyük pencere boyutlarında görseli yeniden ölçeklendirir.
    def resizeEvent(self, event):
        super().resizeEvent(event)
        if hasattr(self, "lblHero") and hasattr(self, "_hero_source_pixmap"):
            self._hero_gorseli_yukle()

    # Servis formunu iki sütunlu ve yüksekliği dengeli bir düzene alır.
    def _bakim_formunu_duzenle(self):
        form_duzeni = self.maintenanceForm.layout()
        if form_duzeni is None:
            return

        while form_duzeni.count():
            oge = form_duzeni.takeAt(0)
            if oge.widget() is not None:
                oge.widget().setParent(self.maintenanceForm)

        form_duzeni.setContentsMargins(14, 13, 14, 13)
        form_duzeni.setSpacing(7)
        form_duzeni.addWidget(self.lblMaintenanceForm)

        alanlar_duzeni = QGridLayout()
        alanlar_duzeni.setContentsMargins(0, 0, 0, 0)
        alanlar_duzeni.setHorizontalSpacing(10)
        alanlar_duzeni.setVerticalSpacing(7)
        alanlar_duzeni.setColumnStretch(0, 1)
        alanlar_duzeni.setColumnStretch(1, 1)

        alanlar_duzeni.addWidget(self.cmbMaintenanceVehicleRow, 0, 0, 1, 2)
        alanlar_duzeni.addWidget(self.dateMaintenanceRow, 1, 0)
        alanlar_duzeni.addWidget(self.dateNextServiceRow, 1, 1)
        alanlar_duzeni.addWidget(self.txtMaintenanceDescriptionRow, 2, 0, 1, 2)
        alanlar_duzeni.addWidget(self.txtMaintenancePartsRow, 3, 0, 1, 2)
        alanlar_duzeni.addWidget(self.spnPartsCostRow, 4, 0)
        alanlar_duzeni.addWidget(self.spnLaborCostRow, 4, 1)
        alanlar_duzeni.addWidget(self.cmbMaintenanceStatusRow, 5, 0, 1, 2)
        form_duzeni.addLayout(alanlar_duzeni)

        for kontrol in [
            self.cmbMaintenanceVehicle, self.dateMaintenance, self.dateNextService,
            self.txtMaintenanceDescription, self.txtMaintenanceParts,
            self.spnPartsCost, self.spnLaborCost, self.cmbMaintenanceStatus,
        ]:
            kontrol.setMinimumHeight(40)
            kontrol.setSizePolicy(QSizePolicy.Expanding, QSizePolicy.Fixed)

        for satir in [
            self.cmbMaintenanceVehicleRow, self.dateMaintenanceRow, self.dateNextServiceRow,
            self.txtMaintenanceDescriptionRow, self.txtMaintenancePartsRow,
            self.spnPartsCostRow, self.spnLaborCostRow, self.cmbMaintenanceStatusRow,
        ]:
            satir.setSizePolicy(QSizePolicy.Expanding, QSizePolicy.Fixed)

        self.txtMaintenanceDescription.setPlaceholderText("Yapılan bakım veya onarım işlemini yazınız")
        self.txtMaintenanceParts.setPlaceholderText("Değiştirilen parçaları yazınız")

        buton_duzeni = QGridLayout()
        buton_duzeni.setContentsMargins(0, 2, 0, 0)
        buton_duzeni.setHorizontalSpacing(8)
        buton_duzeni.setVerticalSpacing(7)
        for buton in [self.btnSaveMaintenance, self.btnUpdateMaintenance,
                      self.btnDeleteMaintenance, self.btnClearMaintenance]:
            buton.setMinimumHeight(40)
            buton.setSizePolicy(QSizePolicy.Expanding, QSizePolicy.Fixed)
        buton_duzeni.addWidget(self.btnSaveMaintenance, 0, 0)
        buton_duzeni.addWidget(self.btnUpdateMaintenance, 0, 1)
        buton_duzeni.addWidget(self.btnDeleteMaintenance, 1, 0)
        buton_duzeni.addWidget(self.btnClearMaintenance, 1, 1)
        form_duzeni.addLayout(buton_duzeni)

        self.maintenanceForm.setMinimumWidth(350)
        self.maintenanceForm.setMaximumWidth(420)
        self.maintenanceForm.setMinimumWidth(350)
        self.maintenanceForm.setMaximumWidth(420)
        self.maintenanceForm.setSizePolicy(QSizePolicy.Preferred, QSizePolicy.Preferred)
        self.maintenanceTableBox.setMinimumWidth(390)
        self.maintenanceTableBox.setSizePolicy(QSizePolicy.Expanding, QSizePolicy.Expanding)
        govde_duzeni = self.maintenanceBody.layout()
        govde_duzeni.setContentsMargins(0, 0, 0, 0)
        govde_duzeni.setSpacing(12)
        govde_duzeni.setStretch(0, 4)
        govde_duzeni.setStretch(1, 7)
        self.lblMaintenanceForm.setMaximumHeight(138)
        self.lblMaintenanceForm.setSizePolicy(QSizePolicy.Expanding, QSizePolicy.Fixed)
        for attr in ("tblMaintenance", "tblServiceHistory", "tblMaintenanceRecords"):
            tablo = getattr(self, attr, None)
            if tablo is not None:
                tablo.verticalHeader().setDefaultSectionSize(32)
                tablo.setSizePolicy(QSizePolicy.Expanding, QSizePolicy.Expanding)

    # Rapor sayfasındaki grafik alanını hazırlar.
    def _grafik_kur(self):
        self.figure = Figure(figsize=(8, 2.6), tight_layout=True)
        self.canvas = FigureCanvas(self.figure)
        self.chartLayout.addWidget(self.canvas)

    # Tüm ekranlardaki kayıtları yeniden yükler.
    def verileri_yenile(self):
        self.musterileri_yukle()
        self.musteri_combo_yenile()
        self.araclari_yukle()
        self.arac_combo_yenile()
        self.bakimlari_yukle()
        self.dashboard_yenile()
        self._tablolari_hizala()

    # QTableWidget içine kayıtları ve gizli kimlikleri yerleştirir.
    def tablo_doldur(self, tablo, kayitlar, degerler, tarih_sutunlari=None):
        tablo.setRowCount(0)
        tarih_sutunlari = tarih_sutunlari or []
        for satir_no, kayit in enumerate(kayitlar):
            tablo.insertRow(satir_no)
            for sutun_no, alan in enumerate(degerler):
                deger = kayit.get(alan, "")
                if alan in tarih_sutunlari and deger:
                    deger = deger.strftime("%d.%m.%Y") if isinstance(deger, datetime) else str(deger)
                if alan == "toplam_ucret":
                    deger = f"{float(deger or 0):,.2f} ₺"
                oge = QTableWidgetItem(str(deger if deger is not None else ""))
                if sutun_no == 0:
                    oge.setData(Qt.UserRole, str(kayit.get("_id", "")))
                tablo.setItem(satir_no, sutun_no, oge)


    # Müşteri kayıtlarını arama ölçütüne göre listeler.
    def musterileri_yukle(self):
        try:
            kayitlar = self.db.musteri_listele(self.txtCustomerSearch.text())
            self.tblCustomers.setRowCount(0)
            for s, kayit in enumerate(kayitlar):
                self.tblCustomers.insertRow(s)
                for c, alan in enumerate(["ad_soyad", "telefon", "eposta", "adres"]):
                    oge = QTableWidgetItem(str(kayit.get(alan, "")))
                    if c == 0: oge.setData(Qt.UserRole, str(kayit["_id"]))
                    self.tblCustomers.setItem(s, c, oge)

        except PyMongoError as hata:
            self.hata_goster("Müşteri kayıtları alınamadı", hata)

    # Formdaki müşteri bilgilerini MongoDB'ye kaydeder.
    def musteri_kaydet(self):
        ad = self.txtCustomerName.text().strip()
        telefon = self.txtCustomerPhone.text().strip()
        if not ad or not telefon:
            QMessageBox.warning(self, "Eksik Bilgi", "Ad Soyad ve Telefon alanları zorunludur.")
            return
        belge = Musteri(ad, telefon, self.txtCustomerEmail.text(), self.txtCustomerAddress.text()).to_document()
        try:
            self.db.musteri_ekle(belge)
            self.musteri_form_temizle()
            self.verileri_yenile()
            QMessageBox.information(self, "Başarılı", "Müşteri kaydı eklendi.")
        except DuplicateKeyError:
            QMessageBox.warning(self, "Tekrarlanan Telefon", "Bu telefon numarasıyla kayıtlı bir müşteri var.")
        except PyMongoError as hata:
            self.hata_goster("Müşteri kaydedilemedi", hata)

    def excel_arac_aktar(self):
        dosya_yolu, _ = QFileDialog.getOpenFileName(
            self,
            "Araç Excel Dosyası Seç",
            "",
            "Excel Dosyaları (*.xlsx *.xls)",
        )
        if not dosya_yolu:
            return
        try:
            kayitlar = excelden_arac_oku(dosya_yolu, sheet_adi="Araclar")
            eklenen, atlanan = self.db.excel_arac_aktar(kayitlar)
            self.verileri_yenile()
            QMessageBox.information(
                self,
                "Başarılı",
                f"Araç aktarımı tamamlandı. Eklenen: {eklenen}, Atlanan: {atlanan}",
            )
        except Exception as hata:
            self.hata_goster("Araç Aktarım Hatası", hata)

    def excel_bakim_aktar(self):
        dosya_yolu, _ = QFileDialog.getOpenFileName(
            self,
            "Bakım Excel Dosyası Seç",
            "",
            "Excel Dosyaları (*.xlsx *.xls)",
        )
        if not dosya_yolu:
            return
        try:
            kayitlar = excelden_bakim_oku(dosya_yolu, sheet_adi="Bakim Kayitlari")
            eklenen, atlanan = self.db.excel_bakim_aktar(kayitlar)
            self.verileri_yenile()
            QMessageBox.information(
                self,
                "Başarılı",
                f"Bakım aktarımı tamamlandı. Eklenen: {eklenen}, Atlanan: {atlanan}",
            )
        except Exception as hata:
            self.hata_goster("Bakım Aktarım Hatası", hata)

    def tum_excel_aktar(self):
        dosya_yolu, _ = QFileDialog.getOpenFileName(
            self,
            "Excel Dosyası Seç",
            "",
            "Excel Dosyaları (*.xlsx *.xls)",
        )
        if not dosya_yolu:
            return

        try:
            sayfalar = pd.ExcelFile(dosya_yolu).sheet_names
            ozet = []

            if "Musteriler" in sayfalar:
                musteriler = excelden_musteri_oku(dosya_yolu)
                m_ek, m_at = self.db.excel_musteri_aktar(musteriler)
                ozet.append(f"Müşteri: +{m_ek} / atlanan {m_at}")

            if "Araclar" in sayfalar:
                araclar = excelden_arac_oku(dosya_yolu, sheet_adi="Araclar")
                a_ek, a_at = self.db.excel_arac_aktar(araclar)
                ozet.append(f"Araç: +{a_ek} / atlanan {a_at}")

            if "Bakim Kayitlari" in sayfalar:
                bakimlar = excelden_bakim_oku(dosya_yolu, sheet_adi="Bakim Kayitlari")
                b_ek, b_at = self.db.excel_bakim_aktar(bakimlar)
                ozet.append(f"Bakım: +{b_ek} / atlanan {b_at}")

            if not ozet:
                raise ValueError("Uygun sayfa bulunamadı (Musteriler, Araclar, Bakim Kayitlari).")

            self.verileri_yenile()
            QMessageBox.information(self, "Başarılı", "\n".join(ozet))
        except Exception as hata:
            self.hata_goster("Excel Aktarım Hatası", hata)
    # Seçili müşteri kaydını günceller.
    def musteri_guncelle(self):
        if not self.secili_musteri:
            QMessageBox.warning(self, "Seçim Gerekli", "Güncellemek için tablodan müşteri seçiniz.")
            return
        ad = self.txtCustomerName.text().strip(); telefon = self.txtCustomerPhone.text().strip()
        if not ad or not telefon:
            QMessageBox.warning(self, "Eksik Bilgi", "Ad Soyad ve Telefon alanları zorunludur."); return
        belge = {"ad_soyad": ad, "telefon": telefon, "eposta": self.txtCustomerEmail.text().strip(), "adres": self.txtCustomerAddress.text().strip()}
        try:
            self.db.musteri_guncelle(self.secili_musteri, belge)
            self.musteri_form_temizle(); self.verileri_yenile()
            QMessageBox.information(self, "Başarılı", "Müşteri bilgileri güncellendi.")
        except DuplicateKeyError:
            QMessageBox.warning(self, "Tekrarlanan Telefon", "Bu telefon numarası başka bir müşteriye ait.")
        except PyMongoError as hata:
            self.hata_goster("Müşteri güncellenemedi", hata)

    # Seçili müşteriyi, bağlı aracı yoksa siler.
    def musteri_sil(self):
        if not self.secili_musteri:
            QMessageBox.warning(self, "Seçim Gerekli", "Silmek için tablodan müşteri seçiniz."); return
        cevap = QMessageBox.question(self, "Silme Onayı", "Seçili müşteri kaydını silmek istiyor musunuz?", QMessageBox.Yes | QMessageBox.No)
        if cevap != QMessageBox.Yes: return
        try:
            self.db.musteri_sil(self.secili_musteri)
            self.musteri_form_temizle(); self.verileri_yenile()
        except (ValueError, PyMongoError) as hata:
            self.hata_goster("Müşteri silinemedi", hata)

    def musteri_sec(self, satir, sutun):
        oge = self.tblCustomers.item(satir, 0)
        if not oge: return
        self.secili_musteri = oge.data(Qt.UserRole)
        kayit = next((x for x in self.db.musteri_listele() if str(x["_id"]) == self.secili_musteri), None)
        if kayit:
            self.txtCustomerName.setText(kayit.get("ad_soyad", "")); self.txtCustomerPhone.setText(kayit.get("telefon", ""))
            self.txtCustomerEmail.setText(kayit.get("eposta", "")); self.txtCustomerAddress.setText(kayit.get("adres", ""))

    def musteri_form_temizle(self):
        self.secili_musteri = None
        for alan in [self.txtCustomerName, self.txtCustomerPhone, self.txtCustomerEmail, self.txtCustomerAddress]: alan.clear()
        self.tblCustomers.clearSelection()

    # Müşterileri Excel dosyasından içe aktarır ve yinelenen telefonları atlar.
    def excelden_musteri_aktar(self):
        yol, _ = QFileDialog.getOpenFileName(self, "Müşteri Excel Dosyasını Seç", str(BASE), "Excel Dosyaları (*.xlsx)")
        if not yol: return
        try:
            kayitlar = excelden_musteri_oku(yol)
            eklenen, atlanan = self.db.excel_musteri_aktar(kayitlar)
            self.verileri_yenile()
            QMessageBox.information(self, "Excel Aktarımı", f"Eklenen: {eklenen}\nAtlanan: {atlanan}")
        except Exception as hata:
            self.hata_goster("Excel aktarımı tamamlanamadı", hata)

    # Müşteri listesini yeniler ve araç seçim kutusunu doldurur.
    def musteri_combo_yenile(self):
        secili = self.cmbVehicleCustomer.currentData()
        self.cmbVehicleCustomer.clear()
        for kayit in self.db.musteri_listele():
            self.cmbVehicleCustomer.addItem(kayit.get("ad_soyad", ""), str(kayit["_id"]))
        if secili:
            s = self.cmbVehicleCustomer.findData(secili)
            if s >= 0: self.cmbVehicleCustomer.setCurrentIndex(s)

    # Yeni araç kaydı oluşturur.
    def arac_kaydet(self):
        musteri_id = self.cmbVehicleCustomer.currentData()
        plaka = self.txtVehiclePlate.text().strip().upper()
        marka = self.txtVehicleBrand.text().strip(); model = self.txtVehicleModel.text().strip()
        if not musteri_id or not plaka or not marka or not model:
            QMessageBox.warning(self, "Eksik Bilgi", "Müşteri, Plaka, Marka ve Model alanları zorunludur."); return
        musteri = self.db.musteriler.find_one({"_id": self.db.kimlik(musteri_id)})
        if not musteri: QMessageBox.warning(self, "Müşteri Bulunamadı", "Önce müşteri kaydı oluşturunuz."); return
        arac = Arac(musteri_id, plaka, marka, model, self.spnVehicleYear.value(), self.txtVehicleChassis.text())
        try:
            self.db.arac_ekle(arac.to_document(musteri.get("ad_soyad", "")))
            self.arac_form_temizle(); self.verileri_yenile()
            QMessageBox.information(self, "Başarılı", "Araç kaydı eklendi.")
        except DuplicateKeyError:
            QMessageBox.warning(self, "Tekrarlanan Plaka", "Bu plaka başka bir araçta kayıtlı.")
        except PyMongoError as hata: self.hata_goster("Araç kaydedilemedi", hata)

    # Seçili aracın bilgilerini günceller.
    def arac_guncelle(self):
        if not self.secili_arac:
            QMessageBox.warning(self, "Seçim Gerekli", "Güncellemek için tablodan araç seçiniz."); return
        musteri_id = self.cmbVehicleCustomer.currentData(); musteri = self.db.musteriler.find_one({"_id": self.db.kimlik(musteri_id)}) if musteri_id else None
        if not musteri or not self.txtVehiclePlate.text().strip() or not self.txtVehicleBrand.text().strip() or not self.txtVehicleModel.text().strip():
            QMessageBox.warning(self, "Eksik Bilgi", "Müşteri, Plaka, Marka ve Model alanları zorunludur."); return
        arac = Arac(musteri_id, self.txtVehiclePlate.text(), self.txtVehicleBrand.text(), self.txtVehicleModel.text(), self.spnVehicleYear.value(), self.txtVehicleChassis.text())
        try:
            self.db.arac_guncelle(self.secili_arac, arac.to_document(musteri.get("ad_soyad", "")))
            self.arac_form_temizle(); self.verileri_yenile()
            QMessageBox.information(self, "Başarılı", "Araç bilgileri güncellendi.")
        except DuplicateKeyError: QMessageBox.warning(self, "Tekrarlanan Plaka", "Bu plaka başka bir araçta kayıtlı.")
        except PyMongoError as hata: self.hata_goster("Araç güncellenemedi", hata)

    # Servis geçmişi bulunan araçların silinmesini engeller.
    def arac_sil(self):
        if not self.secili_arac: QMessageBox.warning(self, "Seçim Gerekli", "Silmek için araç seçiniz."); return
        if QMessageBox.question(self, "Silme Onayı", "Seçili aracı silmek istiyor musunuz?", QMessageBox.Yes | QMessageBox.No) != QMessageBox.Yes: return
        try:
            self.db.arac_sil(self.secili_arac); self.arac_form_temizle(); self.verileri_yenile()
        except (ValueError, PyMongoError) as hata: self.hata_goster("Araç silinemedi", hata)

    def araclari_yukle(self):
        try:
            kayitlar = self.db.arac_listele(self.txtVehicleSearch.text())
            gorunum = [{"plaka": k.get("plaka", ""), "marka": k.get("marka", ""), "model": k.get("model", ""), "yil": k.get("yil", ""), "musteri_adi": k.get("musteri_adi", ""), "_id": k["_id"]} for k in kayitlar]
            self.tblVehicles.setRowCount(0)
            for s,k in enumerate(gorunum):
                self.tblVehicles.insertRow(s)
                for c,alan in enumerate(["plaka","marka","model","yil","musteri_adi"]):
                    oge=QTableWidgetItem(str(k.get(alan,"")))
                    if c==0: oge.setData(Qt.UserRole,str(k["_id"]))
                    self.tblVehicles.setItem(s,c,oge)
                    self._tablolari_hizala()
                    h = self.tblVehicles.horizontalHeader()
                    h.setStretchLastSection(False)
                    for c in range(self.tblVehicles.columnCount()):
                        h.setSectionResizeMode(c, QHeaderView.Interactive if c != 4 else QHeaderView.Stretch)
                    widths = [110, 130, 150, 80]
                    for c, w in enumerate(widths):
                        self.tblVehicles.setColumnWidth(c, w)
        except PyMongoError as hata: self.hata_goster("Araç kayıtları alınamadı", hata)

    def arac_sec(self, satir, sutun):
        oge=self.tblVehicles.item(satir,0)
        if not oge: return
        self.secili_arac=oge.data(Qt.UserRole)
        kayit=self.db.arac_bul(self.secili_arac)
        if kayit:
            idx=self.cmbVehicleCustomer.findData(kayit.get("musteri_id"))
            if idx>=0: self.cmbVehicleCustomer.setCurrentIndex(idx)
            self.txtVehiclePlate.setText(kayit.get("plaka","")); self.txtVehicleBrand.setText(kayit.get("marka",""))
            self.txtVehicleModel.setText(kayit.get("model","")); self.spnVehicleYear.setValue(int(kayit.get("yil",2020)))
            self.txtVehicleChassis.setText(kayit.get("sasi_no",""))

    def arac_form_temizle(self):
        self.secili_arac=None
        for alan in [self.txtVehiclePlate,self.txtVehicleBrand,self.txtVehicleModel,self.txtVehicleChassis]: alan.clear()
        self.spnVehicleYear.setValue(2020); self.tblVehicles.clearSelection()

    # Servis kaydı için araç seçim kutusunu doldurur.
    def arac_combo_yenile(self):
        secili=self.cmbMaintenanceVehicle.currentData(); self.cmbMaintenanceVehicle.clear()
        for kayit in self.db.arac_listele():
            yazi=f"{kayit.get('plaka','')}  •  {kayit.get('marka','')} {kayit.get('model','')}"
            self.cmbMaintenanceVehicle.addItem(yazi,str(kayit["_id"]))
        if secili:
            idx=self.cmbMaintenanceVehicle.findData(secili)
            if idx>=0: self.cmbMaintenanceVehicle.setCurrentIndex(idx)

    # Bakım formundaki verileri kontrol ederek yeni kayıt oluşturur.
    def bakim_kaydet(self):
        arac_id=self.cmbMaintenanceVehicle.currentData(); detay=self.txtMaintenanceDescription.text().strip()
        if not arac_id or not detay:
            QMessageBox.warning(self,"Eksik Bilgi","Araç ve İşlem Açıklaması alanları zorunludur."); return
        arac=self.db.arac_bul(arac_id)
        if not arac: QMessageBox.warning(self,"Araç Bulunamadı","Önce araç kaydı oluşturunuz."); return
        tarih=self.dateMaintenance.date().toPyDate(); sonraki=self.dateNextService.date().toPyDate()
        if sonraki < tarih:
            QMessageBox.warning(self,"Tarih Hatası","Sonraki bakım tarihi işlem tarihinden önce olamaz."); return
        arac_bilgisi={"plaka":arac.get("plaka",""),"arac_bilgisi":f"{arac.get('marka','')} {arac.get('model','')}","musteri_adi":arac.get("musteri_adi","")}
        islem=BakimIslemi(arac_id,datetime.combine(tarih,datetime.min.time()),detay,self.txtMaintenanceParts.text(),self.spnPartsCost.value(),self.spnLaborCost.value(),datetime.combine(sonraki,datetime.min.time()),self.cmbMaintenanceStatus.currentText())
        try:
            self.db.bakim_ekle(islem.to_document(arac_bilgisi)); self.bakim_form_temizle(); self.verileri_yenile()
            QMessageBox.information(self,"Başarılı","Servis kaydı eklendi.")
        except PyMongoError as hata: self.hata_goster("Servis kaydı eklenemedi",hata)

    # Seçili servis kaydını günceller.
    def bakim_guncelle(self):
        if not self.secili_bakim: QMessageBox.warning(self,"Seçim Gerekli","Güncellemek için servis kaydı seçiniz."); return
        arac_id=self.cmbMaintenanceVehicle.currentData(); arac=self.db.arac_bul(arac_id) if arac_id else None
        detay=self.txtMaintenanceDescription.text().strip()
        tarih=self.dateMaintenance.date().toPyDate(); sonraki=self.dateNextService.date().toPyDate()
        if not arac or not detay or sonraki<tarih:
            QMessageBox.warning(self,"Eksik veya Hatalı Bilgi","Araç ve açıklama zorunludur; sonraki bakım tarihi işlem tarihinden önce olamaz."); return
        belge={"arac_id":str(arac_id),"plaka":arac.get("plaka",""),"arac_bilgisi":f"{arac.get('marka','')} {arac.get('model','')}","musteri_adi":arac.get("musteri_adi",""),"tarih":datetime.combine(tarih,datetime.min.time()),"islem_detayi":detay,"degisen_parca":self.txtMaintenanceParts.text().strip(),"parca_ucreti":self.spnPartsCost.value(),"iscilik_ucreti":self.spnLaborCost.value(),"toplam_ucret":self.spnPartsCost.value()+self.spnLaborCost.value(),"sonraki_bakim":datetime.combine(sonraki,datetime.min.time()),"durum":self.cmbMaintenanceStatus.currentText()}
        try:
            self.db.bakim_guncelle(self.secili_bakim,belge); self.bakim_form_temizle(); self.verileri_yenile()
            QMessageBox.information(self,"Başarılı","Servis kaydı güncellendi.")
        except PyMongoError as hata: self.hata_goster("Servis kaydı güncellenemedi",hata)

    def bakim_sil(self):
        if not self.secili_bakim: QMessageBox.warning(self,"Seçim Gerekli","Silmek için servis kaydı seçiniz."); return
        if QMessageBox.question(self,"Silme Onayı","Seçili servis kaydını silmek istiyor musunuz?",QMessageBox.Yes|QMessageBox.No)!=QMessageBox.Yes: return
        try:
            self.db.bakim_sil(self.secili_bakim); self.bakim_form_temizle(); self.verileri_yenile()
        except PyMongoError as hata: self.hata_goster("Servis kaydı silinemedi",hata)

    def bakimlari_yukle(self):
        try:
            kayitlar=self.db.bakim_listele(self.txtMaintenanceSearch.text())
            self.tblMaintenance.setRowCount(0)
            for s,k in enumerate(kayitlar):
                self.tblMaintenance.insertRow(s)
                vals=[k.get("plaka",""),k.get("musteri_adi",""),self.tarih_yaz(k.get("tarih")),k.get("islem_detayi",""),f"{float(k.get('toplam_ucret',0) or 0):,.2f} ₺",k.get("durum",""),self.tarih_yaz(k.get("sonraki_bakim"))]
                for c,val in enumerate(vals):
                    oge=QTableWidgetItem(str(val))
                    if c==0: oge.setData(Qt.UserRole,str(k["_id"]))
                    self.tblMaintenance.setItem(s,c,oge)

        except PyMongoError as hata: self.hata_goster("Servis kayıtları alınamadı",hata)

    def bakim_sec(self,satir,sutun):
        oge=self.tblMaintenance.item(satir,0)
        if not oge:return
        self.secili_bakim=oge.data(Qt.UserRole)
        kayit=self.db.bakim_kayitlari.find_one({"_id":self.db.kimlik(self.secili_bakim)})
        if not kayit:return
        idx=self.cmbMaintenanceVehicle.findData(kayit.get("arac_id"))
        if idx>=0:self.cmbMaintenanceVehicle.setCurrentIndex(idx)
        self.dateMaintenance.setDate(QDate(kayit["tarih"].year,kayit["tarih"].month,kayit["tarih"].day))
        self.txtMaintenanceDescription.setText(kayit.get("islem_detayi","")); self.txtMaintenanceParts.setText(kayit.get("degisen_parca",""))
        self.spnPartsCost.setValue(float(kayit.get("parca_ucreti",0))); self.spnLaborCost.setValue(float(kayit.get("iscilik_ucreti",0)))
        sonraki=kayit.get("sonraki_bakim") or kayit["tarih"]
        self.dateNextService.setDate(QDate(sonraki.year,sonraki.month,sonraki.day))
        idx=self.cmbMaintenanceStatus.findText(kayit.get("durum",""))
        if idx>=0:self.cmbMaintenanceStatus.setCurrentIndex(idx)

    def bakim_form_temizle(self):
        self.secili_bakim=None; self.txtMaintenanceDescription.clear(); self.txtMaintenanceParts.clear()
        self.spnPartsCost.setValue(0); self.spnLaborCost.setValue(0); self.dateMaintenance.setDate(QDate.currentDate())
        self.dateNextService.setDate(QDate.currentDate().addMonths(3)); self.tblMaintenance.clearSelection()

    # Dashboard sayaçlarını ve yaklaşan bakım listesini yeniler.
    def dashboard_yenile(self):
        try:
            toplam_musteri,toplam_arac,toplam_bakim,aylik_gelir=self.db.istatistikler()
            self.lblTotalCustomers.setText(str(toplam_musteri)); self.lblTotalVehicles.setText(str(toplam_arac))
            self.lblTotalMaintenance.setText(str(toplam_bakim)); self.lblMonthlyRevenue.setText(f"{aylik_gelir:,.2f} ₺")
            yaklasan=self.db.yaklasan_bakimlar()
            self.tblUpcoming.setRowCount(0)
            for s,k in enumerate(yaklasan):
                self.tblUpcoming.insertRow(s)
                vals=[k.get("plaka",""),k.get("musteri_adi",""),self.tarih_yaz(k.get("sonraki_bakim")),k.get("islem_detayi","")]
                for c,val in enumerate(vals): self.tblUpcoming.setItem(s,c,QTableWidgetItem(str(val)))

            son=self.db.son_bakimlar(8); self.tblRecent.setRowCount(0)
            for s,k in enumerate(son):
                self.tblRecent.insertRow(s)
                vals=[k.get("plaka",""),k.get("musteri_adi",""),self.tarih_yaz(k.get("tarih")),k.get("islem_detayi",""),f"{float(k.get('toplam_ucret',0) or 0):,.2f} ₺",k.get("durum","")]
                for c,val in enumerate(vals): self.tblRecent.setItem(s,c,QTableWidgetItem(str(val)))

        except PyMongoError as hata: self.hata_goster("Ana sayfa verileri alınamadı",hata)

    # Tarih aralığı ve durum filtresine göre rapor hazırlar.
    def raporu_yenile(self):
        try:
            baslangic=self.dateReportFrom.date().toPyDate(); bitis=self.dateReportTo.date().toPyDate()
            if bitis<baslangic:
                QMessageBox.warning(self,"Tarih Aralığı","Bitiş tarihi başlangıç tarihinden önce olamaz."); return
            bas=datetime.combine(baslangic,datetime.min.time()); son=datetime.combine(bitis,datetime.max.time())
            kayitlar=self.db.bakim_listele("",bas,son,self.cmbReportStatus.currentText())
            self.tblReports.setRowCount(0); aylik={}
            for s,k in enumerate(kayitlar):
                self.tblReports.insertRow(s)
                vals=[k.get("plaka",""),k.get("musteri_adi",""),self.tarih_yaz(k.get("tarih")),k.get("islem_detayi",""),f"{float(k.get('toplam_ucret',0) or 0):,.2f} ₺",k.get("durum","")]
                for c,val in enumerate(vals): self.tblReports.setItem(s,c,QTableWidgetItem(str(val)))
                tarih=k.get("tarih")
                if tarih:
                    anahtar=tarih.strftime("%Y-%m")
                    aylik[anahtar]=aylik.get(anahtar,0)+float(k.get("toplam_ucret",0) or 0)

            toplam=sum(float(k.get("toplam_ucret",0) or 0) for k in kayitlar)
            self.lblReportCount.setText(f"İşlem Sayısı: {len(kayitlar)}")
            self.lblReportRevenue.setText(f"Toplam Gelir: {toplam:,.2f} ₺")
            ortalama=toplam/len(kayitlar) if kayitlar else 0
            self.lblReportAverage.setText(f"İşlem Ortalaması: {ortalama:,.2f} ₺")
            self.figure.clear()
            self.figure.patch.set_facecolor("#ffffff")
            ax = self.figure.add_subplot(111)
            ax.set_facecolor("#ffffff")

            if aylik:
                anahtarlar = sorted(aylik)
                degerler = [aylik[x] for x in anahtarlar]
                x = list(range(len(anahtarlar)))
                bar_width = 0.22 if len(anahtarlar) == 1 else (0.30 if len(anahtarlar) <= 3 else 0.48)

                bars = ax.bar(
                    x,
                    degerler,
                    width=bar_width,
                    color="#e9c27d",
                    edgecolor="#d4a857",
                    linewidth=1.0,
                    zorder=3,
                )
                ax.set_xticks(x)
                ax.set_xticklabels(anahtarlar, color="#1f2937", fontsize=9, fontweight="bold")
                ax.set_xlim(-0.8, len(anahtarlar) - 0.2)
                ax.set_ylim(0, max(degerler) * 1.18)
                ax.grid(axis="y", linestyle="--", alpha=0.35, color="#cbd5e1", zorder=0)

                for bar, val in zip(bars, degerler):
                    ax.text(
                        bar.get_x() + bar.get_width() / 2,
                        val + max(degerler) * 0.02,
                        f"{val:,.0f}",
                        ha="center",
                        va="bottom",
                        fontsize=8,
                        fontweight="bold",
                        color="#111827",
                    )

            ax.set_title("Aylık Servis Geliri", color="#111827", fontsize=11, fontweight="bold", pad=10)
            ax.set_ylabel("Gelir (₺)", color="#111827", fontsize=9, fontweight="bold")
            ax.tick_params(axis="y", colors="#334155", labelsize=8)
            ax.spines["top"].set_visible(False)
            ax.spines["right"].set_visible(False)
            ax.spines["left"].set_color("#cbd5e1")
            ax.spines["bottom"].set_color("#cbd5e1")
            self.figure.subplots_adjust(left=0.14, right=0.96, top=0.82, bottom=0.20)
            self.canvas.draw()
            self._tablolari_hizala()
            header = self.tblReports.horizontalHeader()
            header.setStretchLastSection(False)
            for c in range(self.tblReports.columnCount()):
                header.setSectionResizeMode(c, QHeaderView.ResizeToContents)
            if self.tblReports.columnCount() > 3:
                header.setSectionResizeMode(3, QHeaderView.Stretch)  # İşlem
        except PyMongoError as hata: self.hata_goster("Rapor oluşturulamadı",hata)

    # Seçilen tabloyu Excel dosyası olarak dışa aktarır.
    def excel_disa_aktar(self, tablo, varsayilan):
        if tablo.columnCount()==0 or tablo.rowCount()==0:
            QMessageBox.warning(self,"Veri Yok","Dışa aktarılacak kayıt bulunamadı."); return
        yol,_=QFileDialog.getSaveFileName(self,"Excel Dosyasını Kaydet",str(BASE/"data_exports"/varsayilan),"Excel Dosyası (*.xlsx)")
        if not yol:return
        if not yol.lower().endswith(".xlsx"):yol += ".xlsx"
        try:
            tabloyu_excel_kaydet(tablo,yol); QMessageBox.information(self,"Dışa Aktarım",f"Dosya kaydedildi:\n{yol}")
        except Exception as hata:self.hata_goster("Excel dosyası oluşturulamadı",hata)

    # Görüntülenen kayıt tablosunu yazıcıya gönderir.
    def yazdir(self, tablo, baslik):
        if tablo.rowCount()==0:
            QMessageBox.warning(self,"Veri Yok","Yazdırılacak kayıt bulunamadı."); return
        try: tablo_yazdir(self,tablo,baslik)
        except Exception as hata:self.hata_goster("Yazdırma işlemi başarısız",hata)

    @staticmethod
    def tarih_yaz(deger):
        if not deger:return "-"
        return deger.strftime("%d.%m.%Y") if isinstance(deger,datetime) else str(deger)

    def hata_goster(self, baslik, hata):
        QMessageBox.critical(self,baslik,str(hata))

    def closeEvent(self, event):
        try:self.db.kapat()
        except Exception:pass
        event.accept()


def main():
    app=QApplication(sys.argv)
    app.setStyle("Fusion")
    qss=BASE/"style.qss"
    if qss.exists():app.setStyleSheet(qss.read_text(encoding="utf-8"))
    giris=GirisPenceresi()
    if giris.exec_()!=QDialog.Accepted:
        return 0
    try:
        db=VeritabaniYoneticisi()
        pencere=AnaPencere(db)
        pencere.show()
        return app.exec_()
    except PyMongoError as hata:
        QMessageBox.critical(None,"MongoDB Bağlantı Hatası",f"MongoDB sunucusuna bağlanılamadı.\n\n{hata}\n\nMongoDB Community Server hizmetinin çalıştığını kontrol ediniz.")
        return 1


if __name__ == "__main__":
    sys.exit(main())
