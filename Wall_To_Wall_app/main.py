# -*- coding: utf-8 -*-
"""
Application complète de gestion des données PRN/Excel - Version finale avec interface scanner améliorée
"""

import os
import csv
import sys
import sqlite3
from PyQt5.QtPrintSupport import QPrinter, QPrintPreviewDialog
from PyQt5.QtWidgets import (
    QApplication, QWidget, QVBoxLayout, QPushButton, QStackedWidget,
    QLineEdit,QInputDialog, QMessageBox,
    QLabel, QTableView, QProgressBar, QFileDialog, QComboBox,
    QHBoxLayout, QHeaderView, QGroupBox, QGridLayout,QFrame
)
from PyQt5.QtGui import QTextDocument, QPixmap, QIcon, QMovie, QColor, QFont, QPageLayout,QTextCursor,QPageSize
from PyQt5.QtCore import Qt, QAbstractTableModel, QTimer,QMarginsF
import pandas as pd
from io import StringIO
import re
from datetime import datetime
from hashlib import sha256
import time
import string
import traceback
import win32file  # Pour la détection USB sous Windows
import logging
from pathlib import Path
import openpyxl

# Constantes pour les chemins d'export
EXPORT_BASE_PATH = Path("C:/")  # Chemin de base sur le lecteur C:
INVENTORY_FOLDER = "INVENTORY"  # Nom du dossier pour les scans complets
GAP_FOLDER = "GAP"              # Nom du dossier pour les GAP
BACKUP_FOLDER = "BACKUP"        # Nom du dossier de backup
def ensure_export_folders_exist():
    """Crée les dossiers d'export s'ils n'existent pas"""
    try:
        # Dossier principal inventory
        inventory_path = EXPORT_BASE_PATH / INVENTORY_FOLDER
        inventory_path.mkdir(parents=True, exist_ok=True)
        
        # Dossier principal gap
        gap_path = EXPORT_BASE_PATH / GAP_FOLDER
        gap_path.mkdir(parents=True, exist_ok=True)
        
        # Dossier backup
        backup_path = EXPORT_BASE_PATH / BACKUP_FOLDER
        backup_path.mkdir(parents=True, exist_ok=True)
        
        return True
    except Exception as e:
        logging.error(f"Erreur création dossiers export: {e}")
        return False
def is_frozen():
    """Détecte si l'application est exécutée comme un exécutable PyInstaller"""
    return getattr(sys, 'frozen', False)

def resource_path(relative_path):
    """Get absolute path to resource"""
    try:
        base_path = sys._MEIPASS if is_frozen() else os.path.abspath(".")
    except Exception:
        base_path = os.path.abspath(".")
    
    path = os.path.join(base_path, relative_path)
    # Créer les dossiers parents si nécessaire
    os.makedirs(os.path.dirname(path), exist_ok=True)
    return path

def get_app_data_path():
    """Retourne le chemin pour la DB et les logs (dossier utilisateur en mode exécutable)"""
    if getattr(sys, 'frozen', False):
        # En mode exécutable, utilise le dossier AppData/Roaming
        base_path = Path(os.getenv('APPDATA')) / "CycleCountApp"
    else:
        # En mode développement, utilise le dossier du script
        base_path = Path(__file__).parent
    
    base_path.mkdir(parents=True, exist_ok=True)
    return base_path

def get_db_path():
    """Get path to database file"""
    return str(get_app_data_path() / "app_data.db")

def get_log_path():
    """Get path to log file"""
    return str(get_app_data_path() / "app_log.log")

def get_assets_path():
    """Get path to assets folder"""
    assets_path = Path(resource_path("assets"))
    if not assets_path.exists():
        assets_path.mkdir(parents=True, exist_ok=True)
    return assets_path


class LoadingSpinner(QWidget):
    def __init__(self):
        super().__init__()
        self.setWindowFlags(Qt.Window | Qt.WindowStaysOnTopHint | Qt.FramelessWindowHint)
        self.setAttribute(Qt.WA_TranslucentBackground)
        self.setFixedSize(200, 200)
        
        layout = QVBoxLayout()
        self.setLayout(layout)
        
        self.label = QLabel()
        spinner_path = str(get_assets_path() / "spinner.gif")
        self.movie = QMovie(spinner_path)
        self.label.setMovie(self.movie)
        layout.addWidget(self.label, 0, Qt.AlignCenter)
        
        self.message = QLabel("Loading...")
        self.message.setAlignment(Qt.AlignCenter)
        layout.addWidget(self.message, 0, Qt.AlignCenter)
    
    def start(self, message="Loading..."):
        self.message.setText(message)
        self.movie.start()
        self.show()
        QApplication.processEvents()
    
    def stop(self):
        self.movie.stop()
        self.hide()

class StartupWindow(QWidget):
    def __init__(self):
        super().__init__()
        logo_path = str(get_assets_path() / "logoLear.jpg")
        self.setWindowIcon(QIcon(logo_path))
        self.setWindowTitle("Cycle Count")
        self.setMinimumSize(900,700)
        self.setStyleSheet("background-color: black; color: white;")
        
        self.setup_ui()
    
    def setup_ui(self):
        layout = QVBoxLayout()
        
        # Logo
        logo = QLabel()
        logo_path = str(get_assets_path() / "logoLear.jpg")
        pixmap = QPixmap(logo_path).scaled(200, 200, Qt.KeepAspectRatio)
        logo.setPixmap(pixmap)
        logo.setAlignment(Qt.AlignCenter)
        layout.addWidget(logo)
        
        # Title frame
        title_frame = QFrame()
        title_frame.setStyleSheet("""
            QFrame {
                border: 2px solid red;
                border-radius: 10px;
                padding: 5px;
                background-color: rgba(0, 0, 0, 150);
            }
        """)
        title_layout = QHBoxLayout(title_frame)
        title_layout.setContentsMargins(10, 5, 10, 5)

        title = QLabel("Cycle-Count")
        title.setAlignment(Qt.AlignCenter)
        title.setStyleSheet("""
            QLabel {
                font-size: 50px;
                font-weight: bold;
                color: red;
            }
        """)
        title_layout.addWidget(title)
        layout.addWidget(title_frame, alignment=Qt.AlignCenter)
        
        # Buttons
        button_style = """
            QPushButton {
                background-color: red;
                color: black;
                padding: 15px;
                border-radius: 20px;
                font-size: 20px;
                font-weight: bold;
                margin: 20px 80px;
            }
            QPushButton:hover {
                background-color: #ff3333;
            }
        """
        
        admin_btn = QPushButton("Admin")
        admin_btn.setStyleSheet(button_style)
        admin_btn.clicked.connect(self.open_admin_interface)
        
        scanner_btn = QPushButton("Gap Agent")
        scanner_btn.setStyleSheet(button_style)
        scanner_btn.clicked.connect(self.open_scanner_interface)
        
        layout.addWidget(admin_btn)
        layout.addWidget(scanner_btn)
        
        self.setLayout(layout)
    
    def open_admin_interface(self):
        self.hide()
        self.login_window = LoginWindow()
        self.login_window.show()
    
    def open_scanner_interface(self):
        self.hide()
        self.scanner_window = ScannerInterface()
        self.scanner_window.showMaximized()

class LoginWindow(QWidget):
    def __init__(self):
        super().__init__()
        logo_path = str(get_assets_path() / "logoLear.jpg")
        self.setWindowIcon(QIcon(logo_path))
        self.setWindowTitle("Login - Administration")
        self.resize(700, 700)
        self.setWindowState(Qt.WindowMaximized)
        self.setStyleSheet("background-color: black; color: white;")
        
        self.spinner = LoadingSpinner()
        self.db_path = get_db_path()
        self.init_db()
        
        layout = QVBoxLayout()

        logo = QLabel()
        pixmap = QPixmap(logo_path).scaled(180, 200, Qt.KeepAspectRatio)
        logo.setPixmap(pixmap)
        logo.setAlignment(Qt.AlignCenter)

        self.username = QLineEdit()
        self.username.setPlaceholderText("Username")
        self.username.returnPressed.connect(self.check_login)

        self.password = QLineEdit()
        self.password.setPlaceholderText("Password")
        self.password.setEchoMode(QLineEdit.Password)
        self.password.returnPressed.connect(self.check_login)

        self.login_button = QPushButton("Log in")
        self.login_button.clicked.connect(self.check_login)
        
        self.back_button = QPushButton("Return")
        self.back_button.clicked.connect(self.go_back)

        for widget in [self.username, self.password, self.login_button, self.back_button]:
            widget.setStyleSheet("""
                QLineEdit, QPushButton {
                    background-color: red;
                    padding: 10px;
                    font-size: 14px;
                    border-radius: 10px;
                }
                QPushButton {
                    color: black;
                }
                QPushButton:hover {
                    background-color: #ff3333;
                }
            """)

        layout.addWidget(logo)
        layout.addWidget(self.username)
        layout.addWidget(self.password)
        layout.addWidget(self.login_button)
        layout.addWidget(self.back_button)

        self.setLayout(layout)
        
    def init_db(self):
        """Initialize the users table if it doesn't exist"""
        try:
            conn = sqlite3.connect(self.db_path)
            cursor = conn.cursor()
            
            cursor.execute("""
                CREATE TABLE IF NOT EXISTS users (
                    username TEXT PRIMARY KEY,
                    password_hash TEXT NOT NULL
                )
            """)
            
            cursor.execute("SELECT 1 FROM users WHERE username = 'admin'")
            if not cursor.fetchone():
                default_password = "admin123"
                password_hash = sha256(default_password.encode()).hexdigest()
                cursor.execute(
                    "INSERT INTO users (username, password_hash) VALUES (?, ?)",
                    ('admin', password_hash)
                )
                conn.commit()
                
        except sqlite3.Error as e:
            logging.error(f"Database initialization error: {e}")
        finally:
            if conn:
                conn.close()

    def check_login(self):
        try:
            username = self.username.text()
            password = self.password.text()
            
            if not username:
                QMessageBox.warning(self, "Error", "Please enter a username.")
                return
                
            if not password:
                QMessageBox.warning(self, "Error", "Please enter a password.")
                return
                    
            self.spinner.start("Checking credentials...")
            QApplication.processEvents()
            
            conn = sqlite3.connect(self.db_path)
            cursor = conn.cursor()
            
            cursor.execute(
                "SELECT password_hash FROM users WHERE username = ?",
                (username,)
            )
            result = cursor.fetchone()
            
            if result:
                stored_hash = result[0]
                input_hash = sha256(password.encode()).hexdigest()
                
                if input_hash == stored_hash:
                    self.spinner.start("Loading...")
                    QTimer.singleShot(1500, self.open_main_app)
                else:
                    self.spinner.stop()
                    QMessageBox.warning(self, "Error", "Incorrect password.")
            else:
                self.spinner.stop()
                QMessageBox.warning(self, "Error", "Username not found.")
                
        except Exception as e:
            self.spinner.stop()
            QMessageBox.critical(self, "Error", f"Connection error: {str(e)}")
            logging.error(f"Login error: {e}")
        finally:
            if 'conn' in locals() and conn:
                conn.close()
    
    def open_main_app(self):
        self.spinner.stop()
        self.hide()
        self.main_window = MainApplication()
        self.main_window.showMaximized()  # Modification ici
            
    def go_back(self):
        """Return to the startup screen"""
        self.hide()
        self.startup_window = StartupWindow()
        self.startup_window.show()


class ScannerInterface(QWidget):
    def __init__(self):
        super().__init__()
        logo_path = str(get_assets_path() / "logoLear.jpg")
        self.setWindowIcon(QIcon(logo_path))
        self.setWindowTitle("Scanner")
        self.resize(1000, 800)
        self.setWindowState(Qt.WindowMaximized)
        self.db_path = get_db_path()  # Modifié ici
        self.current_rack = None
        self.current_designation = None
        #self.usb_path = None
        self.last_scan_time = 0
        self.scan_cooldown = 2
        self.scanner_connected = False
        self.scanned_lines = []
        self.unique_circuits = set()
        ensure_export_folders_exist()
        
        # Configuration du logging avec le nouveau chemin
        logging.basicConfig(
            filename=get_log_path(),
            level=logging.INFO,
            format='%(asctime)s - %(levelname)s - %(message)s'
        )
        self.setup_ui()
        self.setup_scanner_monitor()
        self.setup_usb_monitor()
        self.update_scanner_status()
        self.export_button = QPushButton("Export scans")
        self.export_button.clicked.connect(self.export_to_csv)  # ✅ Correct connection
    def check_database_integrity(self):
        """Vérifie que la base de données est accessible et contient les tables nécessaires"""
        try:
            conn = sqlite3.connect(self.db_path)
            cursor = conn.cursor()
            
            # Vérifier l'existence des tables
            cursor.execute("SELECT name FROM sqlite_master WHERE type='table' AND name='stock_data'")
            if not cursor.fetchone():
                QMessageBox.critical(self, "Erreur BD", "La table stock_data est manquante dans la base de données!")
                logging.error("Table stock_data manquante dans la base de données")
            
            cursor.execute("SELECT name FROM sqlite_master WHERE type='table' AND name='projets'")
            if not cursor.fetchone():
                logging.warning("Table projets manquante dans la base de données")
                
        except sqlite3.Error as e:
            QMessageBox.critical(self, "Erreur BD", f"Impossible d'accéder à la base de données: {str(e)}")
            logging.error(f"Erreur d'accès à la base de données: {e}")
        finally:
            if conn:
                conn.close()
    
    def setup_ui(self):
        self.setStyleSheet("""
            QWidget {
                background-color: black;
                color: white;
            }
            QLabel {
                font-size: 18px;
                margin: 10px;
            }
            QPushButton {
                background-color: red;
                color: black;
                padding: 10px;
                border-radius: 5px;
                font-size: 16px;
                font-weight: bold;
                margin: 5px;
            }
            QPushButton:hover {
                background-color: #ff3333;
            }
            QGroupBox {
                border: 2px solid red;
                border-radius: 5px;
                margin-top: 10px;
                font-size: 16px;
                font-weight: bold;
            }
            QGroupBox::title {
                subcontrol-origin: margin;
                left: 10px;
                padding: 0 3px;
            }
            QLineEdit {
                background-color: white;
                color: black;
                padding: 5px;
                font-size: 16px;
            }
            QFrame#titleFrame {
                border: 2px solid red;
                border-radius: 10px;
                padding: 5px;
                background-color: rgba(0, 0, 0, 150);
            }
        """)
        
        layout = QVBoxLayout()
        
        # Logo et titre encadré
        logo = QLabel()
        logo_path = str(get_assets_path() / "logoLear.jpg")
        pixmap = QPixmap(logo_path).scaled(100, 100, Qt.KeepAspectRatio)
        logo.setPixmap(pixmap)
        logo.setAlignment(Qt.AlignCenter)
        
        # Cadre pour le titre "Scanner"
        title_frame = QFrame()
        title_frame.setStyleSheet("""
            QFrame {
                border: 2px solid red;
                border-radius: 10px;
                padding: 5px;
                background-color: rgba(0, 0, 0, 150);
            }
        """)
        title_frame.setObjectName("titleFrame")
        title_layout = QHBoxLayout(title_frame)
        title_layout.setContentsMargins(10, 5, 10, 5)
        title = QLabel("Scanner")
        title.setAlignment(Qt.AlignCenter)
        title.setStyleSheet("font-size: 24px; font-weight: bold; color: red;")
        title_layout.addWidget(title)
        
        layout.addWidget(logo)
        layout.addWidget(title_frame, 0, Qt.AlignCenter)
        
        # Groupe d'affichage des informations
        info_group = QGroupBox(" Scanner status")
        info_layout = QVBoxLayout()
        
        self.scanner_status_label = QLabel("Scanner status: Verification...")
        self.scanner_status_label.setStyleSheet("font-size: 20px; color: yellow;")
        
        self.detection_label = QLabel("Rack Status: No rack detected")
        self.detection_label.setStyleSheet("font-size: 20px; color: red;")
        
        self.info_label = QLabel("No rack detected")
        self.info_label.setStyleSheet("font-size: 24px; color: red; font-weight: bold;")
        
        self.designation_label = QLabel("")
        self.designation_label.setStyleSheet("font-size: 32px; color: white; font-weight: bold;")
        
        info_layout.addWidget(self.scanner_status_label)
        info_layout.addWidget(self.detection_label)
        info_layout.addWidget(self.info_label)
        info_layout.addWidget(self.designation_label)
        info_group.setLayout(info_layout)
        
        layout.addWidget(info_group)
        
        # Groupe pour les statistiques
        stats_group = QGroupBox("Statistiques")
        stats_layout = QGridLayout()
        
        self.total_scans_label = QLabel("Total scans: 0")
        self.total_scans_label.setStyleSheet("font-size: 18px; color: white;")
        
        self.unique_scans_label = QLabel("Unique scans: 0")
        self.unique_scans_label.setStyleSheet("font-size: 18px; color: white;")
        
        self.system_count_label = QLabel("System Count: 0")
        self.system_count_label.setStyleSheet("font-size: 18px; color: white;")
        
        self.gap_label = QLabel("GAP (missings): 0")
        self.gap_label.setStyleSheet("font-size: 18px; color: red;")
        
        stats_layout.addWidget(self.total_scans_label, 0, 0)
        stats_layout.addWidget(self.unique_scans_label, 1, 0)
        stats_layout.addWidget(self.system_count_label, 2, 0)
        stats_layout.addWidget(self.gap_label, 3, 0)
        
        stats_group.setLayout(stats_layout)
        layout.addWidget(stats_group)
        
        # Boutons dans l'ordre demandé
        buttons_layout = QHBoxLayout()
        
        self.export_button = QPushButton("Export scans")
        self.export_button.setStyleSheet("""
            QPushButton {
                background-color: #ff3333;
                color: black;
                padding: 10px;
                border-radius: 5px;
                font-size: 16px;
                font-weight: bold;
            }
            QPushButton:hover {
                background-color: #ff6666;
            }
        """)
        self.export_button.clicked.connect(self.export_to_csv)
        buttons_layout.addWidget(self.export_button)
        
        self.gap_button = QPushButton("Export GAP")
        self.gap_button.setStyleSheet("""
            QPushButton {
                background-color: #ff3333;
                color: black;
                padding: 10px;
                border-radius: 5px;
                font-size: 16px;
                font-weight: bold;
            }
            QPushButton:hover {
                background-color: #ff6666;
            }
        """)
        self.gap_button.clicked.connect(self.export_gap_to_csv)
        buttons_layout.addWidget(self.gap_button)
        
        self.print_button = QPushButton("Print GAP")
        self.print_button.setStyleSheet("""
            QPushButton {
                background-color: #ff3333;
                color: black;
                padding: 10px;
                border-radius: 5px;
                font-size: 16px;
                font-weight: bold;
            }
            QPushButton:hover {
                background-color: #ff6666;
            }
        """)
        self.print_button.clicked.connect(self.print_gap_report)
        buttons_layout.addWidget(self.print_button)
        
        self.clear_button = QPushButton("Empty scanner")
        self.clear_button.setStyleSheet("""
            QPushButton {
                background-color: #ff3333;
                color: black;
                padding: 10px;
                border-radius: 5px;
                font-size: 16px;
                font-weight: bold;
            }
            QPushButton:hover {
                background-color: #ff6666;
            }
        """)
        self.clear_button.clicked.connect(self.clear_scans)
        buttons_layout.addWidget(self.clear_button)
        
        layout.addLayout(buttons_layout)
        
        # Bouton retour centré en bas
        back_button = QPushButton("Return")
        back_button.setStyleSheet("""
            QPushButton {
                background-color: #ff3333;
                color: black;
                padding: 10px;
                border-radius: 5px;
                font-size: 16px;
                font-weight: bold;
            }
            QPushButton:hover {
                background-color: #ff6666;
            }
        """)
        back_button.clicked.connect(self.go_back)
        
        layout.addWidget(back_button, alignment=Qt.AlignCenter)
        
        self.setLayout(layout)
        
    def export_gap_to_csv(self):
        """Exporte automatiquement les GAP vers le dossier gap avec tri par position"""
        if not self.current_rack:
            QMessageBox.warning(self, "Avertissement", "Aucun rack détecté pour l'export GAP")
            return
            
        if not ensure_export_folders_exist():
            QMessageBox.critical(self, "Erreur", "Impossible de créer les dossiers d'export!")
            return
        
        try:
            # Générer un nom de fichier basé sur le rack et la date
            timestamp = datetime.now().strftime('%Y%m%d_%H%M%S')
            filename = f"{self.current_rack.replace(' ', '_')}_gap_{timestamp}.csv"
            
            # Chemin principal dans gap
            main_path = EXPORT_BASE_PATH / GAP_FOLDER / filename
            
            conn = sqlite3.connect(self.db_path)
            cursor = conn.cursor()
            
            rack_prefix = self.current_rack.split('-')[0] if '-' in self.current_rack else self.current_rack
            
            # 1. Obtenir les circuits manquants (dans le système mais pas scannés)
            cursor.execute("""
                SELECT DISTINCT Label_Nbr 
                FROM stock_data 
                WHERE WH_Loc LIKE ? || '%'
            """, (rack_prefix + '%',))
            
            expected_circuits = {str(row[0]) for row in cursor.fetchall()}
            missing_in_scan = expected_circuits - self.unique_circuits
            
            if not missing_in_scan:
                QMessageBox.information(self, "Aucun GAP", "Aucun circuit manquant détecté!")
                return
            
            # 2. Sélectionner les colonnes nécessaires
            selected_columns = ['Circuit', 'Fam', 'WH_Loc', 'Status', 'Label_Nbr']
            columns_str = ', '.join(selected_columns)
            
            # 3. Récupérer les données des circuits manquants
            placeholders = ','.join(['?']*len(missing_in_scan))
            cursor.execute(f"""
                SELECT {columns_str} 
                FROM stock_data 
                WHERE Label_Nbr IN ({placeholders})
                ORDER BY 
                    SUBSTR(WH_Loc, 1, INSTR(WH_Loc || '-', '-') - 1),  -- Trier par rack
                    CAST(SUBSTR(WH_Loc, INSTR(WH_Loc, '-') + 1) AS INTEGER)  -- Trier par position numérique
            """, tuple(missing_in_scan))
            
            data = []
            for row in cursor.fetchall():
                data.append(dict(zip(selected_columns, row)))
            
            # 4. Créer le DataFrame et formater les données
            df = pd.DataFrame(data)
            
            # Diviser WH_Loc en rack et position et trier
            df[['Rack', 'Position']] = df['WH_Loc'].str.split('-', n=1, expand=True)
            df.drop('WH_Loc', axis=1, inplace=True)
            
            # Convertir Position en numérique pour un tri correct
            df['Position'] = pd.to_numeric(df['Position'], errors='coerce')
            
            # Trier par position (ordre croissant)
            df = df.sort_values(by=['Position'])
            
            # Réorganiser les colonnes
            final_columns = ['Circuit', 'Fam', 'Rack', 'Position', 'Status', 'Label_Nbr']
            df = df[final_columns]
            
            # Exporter uniquement vers le dossier GAP
            df.to_csv(main_path, index=False, encoding='utf-8-sig', sep=',')
            
            QMessageBox.information(
                self, 
                "Export GAP réussi", 
                f"Export des circuits manquants réussi vers:\n{main_path}\n\n"
                f"Nombre de circuits manquants: {len(missing_in_scan)}"
            )
            
        except PermissionError:
            QMessageBox.critical(
                self, 
                "Erreur de permission", 
                "Impossible d'écrire le fichier. Permission refusée."
            )
        except Exception as e:
            QMessageBox.critical(
                self, 
                "Erreur d'export GAP", 
                f"Une erreur est survenue lors de l'export GAP:\n{str(e)}"
            )
            logging.error(f"Erreur export_gap_to_csv: {e}\n{traceback.format_exc()}")
        finally:
            if 'conn' in locals() and conn:
                conn.close()
                
    def print_gap_report(self):
        """Imprime le rapport GAP en format A4 portrait avec un style professionnel, trié par position"""
        if not self.current_rack:
            QMessageBox.warning(self, "Avertissement", "Aucun rack détecté pour l'impression!")
            return

        try:
            # Récupérer les données GAP complètes triées par position
            gap_data, columns = self.get_complete_gap_data()
            if not gap_data:
                QMessageBox.information(self, "Aucun GAP", "Aucun circuit GAP à imprimer!")
                return

            # Créer un document pour l'impression
            document = QTextDocument()
        
            # Style CSS professionnel
            style = """
            <style>
                body { 
                    font-family: 'Arial', sans-serif; 
                    margin: 10mm;
                    position: relative;
                    min-height: 100%;
                    padding-bottom: 20mm;
                }
                .header { 
                    text-align: center; 
                    margin-bottom: 30px;
                    padding-bottom: 20px;
                    border-bottom: 2px solid #e0e0e0;
                }
                .company-title {
                    color: #FF0000;
                    font-size: 26pt;
                    font-weight: bold;
                    margin-bottom: 15px;
                    letter-spacing: 1px;
                    padding-top: 20px;
                }
                .report-title {
                    color: #333;
                    font-size: 18pt;
                    font-weight: bold;
                    margin: 25px 0 15px 0;
                }
                .subtitle {
                    color: #555;
                    font-size: 13pt;
                    margin: 15px 0 25px 0;
                }
                .info-line {
                    background-color: #f5f5f5;
                    padding: 8px;
                    text-align: center;
                    font-size: 10pt;
                    margin: 25px 0;
                    border-radius: 4px;
                    border: 1px solid #e0e0e0;
                }
                table {
                    width: 100%;
                    border-collapse: collapse;
                    margin: 30px 0 20px 0;
                    font-size: 9pt;
                    table-layout: fixed;
                }
                th {
                    background-color: #344;
                    color: white;
                    padding: 10px;
                    border: 5px solid #ddd;
                    text-align: center;
                    font-weight: bold;
                }
                td {
                    padding: 10px;
                    border: 5px solid #cdd;
                }
                .missing { 
                    background-color: #ddd; 
        
                }
                .unknown { 
                    background-color: #ddd; 
                }
                .small-col { 
                    width: 35px; 
                    text-align: center;
                }
                .check-col {
                    width: 50px;
                    text-align: center;
                }
                .page-number {
                    position: fixed;
                    bottom: 10mm;
                    right: 10mm;
                    font-size: 9pt;
                    font-weight: bold;
                    color: #666;
                }
                .nowrap { 
                    white-space: nowrap; 
                }
                .spacer {
                    height: 20px;
                }
                .section-separator {
                    margin: 30px 0;
                    border-top: 1px solid #e0e0e0;
                }
            </style>
            """
            
            # Construction du HTML avec données triées
            html = f"""
            <html>
            <head>{style}</head>
            <body>
                <div class="header">
                    <div class="company-title">LEAR CORPORATION</div>
                    <div class="section-separator"></div>
                    <div class="report-title">RAPPORT D'INVENTAIRE - GAP</div>
                    <div class="subtitle">
                        {self.current_designation or 'Projet non spécifié'} | Rack: {self.current_rack}
                    </div>
                </div>
                
                <div class="section-separator"></div>
                
                <div class="info-line">
                    <span class="nowrap">Date: {datetime.now().strftime('%d/%m/%Y %H:%M')}</span> | 
                    <span class="nowrap">Total GAP: {len(gap_data)}</span>
                </div>
                
                <div class="section-separator"></div>
                
                <table>
                    <thead>
                        <tr>
                            <th class="small-col">N°</th>
                            <th>Circuit</th>
                            <th>Famille</th>
                            <th>Rack</th>
                            <th>Position</th>
                            <th>Statut</th>
                            <th>Label N°</th>
                            <th class="check-col">Check</th>
                        </tr>
                    </thead>
                    <tbody>
            """
            
            # Données du tableau triées par position (déjà triées dans get_complete_gap_data)
            for i, row in enumerate(gap_data, 1):
                status = row.get('Status', '')
                row_class = 'unknown' if status == 'UNKNOWN' else ''
                
                html += f"""
                <tr class="{row_class}">
                    <td class="small-col">{i}</td>
                    <td>{row.get('Circuit', '')}</td>
                    <td>{row.get('Fam', '')}</td>
                    <td>{row.get('rack', '')}</td>
                    <td>{row.get('position', '')}</td>
                    <td>{status}</td>
                    <td>{row.get('Label_Nbr', '')}</td>
                    <td class="check-col">{row.get('check', '')}</td>
                </tr>
                """
            
            html += """
                    </tbody>
                </table>
                
                <div class="page-number"></div>
            </body>
            </html>
            """
            
            document.setHtml(html)
            
            # Configuration imprimante A4 portrait
            printer = QPrinter(QPrinter.HighResolution)
            printer.setPageOrientation(QPageLayout.Portrait)
            printer.setPageSize(QPageSize(QPageSize.A4))
            printer.setDocName(f"Rapport_GAP_{self.current_rack}")
            
            # Prévisualisation
            preview = QPrintPreviewDialog(printer, self)
            preview.setWindowTitle("Aperçu du Rapport GAP")
            preview.resize(800, 1000)
            
            def print_document():
                # Ajuster les marges pour l'impression
                margin = 10  # mm
                layout = QPageLayout(
                    QPageSize(QPageSize.A4),
                    QPageLayout.Portrait,
                    QMarginsF(margin, margin, margin, margin),
                    QPageLayout.Millimeter
                )
                printer.setPageLayout(layout)
                
                # Fonction pour ajouter les numéros de page
                def add_page_numbers():
                    # Créer une copie pour calculer le nombre total de pages
                    temp_doc = QTextDocument()
                    temp_doc.setHtml(document.toHtml())
                    temp_doc.setPageSize(printer.pageRect(QPrinter.DevicePixel).size())
                    
                    # Calculer le nombre total de pages
                    temp_doc.setUseDesignMetrics(True)
                    temp_doc.documentLayout().setPaintDevice(printer)
                    total_pages = temp_doc.pageCount()
                    
                    # Parcourir toutes les pages pour ajouter la numérotation
                    cursor = QTextCursor(document)
                    cursor.beginEditBlock()
                    
                    page_num = 1
                    while True:
                        # Trouver le marqueur de numéro de page
                        cursor = document.find('<div class="page-number">', cursor)
                        if cursor.isNull():
                            break
                        
                        # Insérer le numéro de page
                        cursor.movePosition(QTextCursor.Right, QTextCursor.KeepAnchor, len('<div class="page-number">'))
                        cursor.removeSelectedText()
                        cursor.insertHtml(f'<div class="page-number">{page_num}/{total_pages}</div>')
                        
                        page_num += 1
                    
                    cursor.endEditBlock()
                
                # Ajouter les numéros de page avant impression
                add_page_numbers()
                document.print_(printer)
            
            preview.paintRequested.connect(print_document)
            preview.exec_()
            
        except Exception as e:
            QMessageBox.critical(self, "Erreur", f"Erreur d'impression:\n{str(e)}")
            logging.error(f"Erreur rapport GAP: {e}\n{traceback.format_exc()}")
                    
    def get_complete_gap_data(self):
        """Récupère uniquement les circuits manquants avec colonnes spécifiques et colonne check, triés par position"""
        if not self.current_rack:
            return [], []
        
        conn = None
        try:
            conn = sqlite3.connect(self.db_path)
            cursor = conn.cursor()
            
            rack_prefix = self.current_rack.split('-')[0] if '-' in self.current_rack else self.current_rack
            
            # 1. Obtenir tous les circuits pour ce rack avec les colonnes nécessaires, triés par position
            cursor.execute("""
                SELECT Circuit, Fam, WH_Loc, Status, Label_Nbr 
                FROM stock_data 
                WHERE WH_Loc LIKE ? || '%'
                ORDER BY 
                    CAST(SUBSTR(WH_Loc, INSTR(WH_Loc, '-') + 1) AS INTEGER)  -- Trier uniquement par position numérique
            """, (rack_prefix + '%',))
            
            # Créer un dictionnaire avec Label_Nbr comme clé
            all_circuits = {}
            for row in cursor.fetchall():
                row_dict = {
                    'Circuit': row[0],
                    'Fam': row[1],
                    'WH_Loc': row[2],
                    'Status': row[3],
                    'Label_Nbr': str(row[4])  # Convertir en string pour la comparaison
                }
                all_circuits[row_dict['Label_Nbr']] = row_dict
            
            # 2. Identifier uniquement les circuits manquants
            missing_in_scan = set(all_circuits.keys()) - self.unique_circuits
            
            data = []
            
            # Circuits manquants seulement
            for label_nbr in missing_in_scan:
                circuit_data = all_circuits[label_nbr].copy()
                # Diviser WH_Loc en rack et position
                wh_loc_parts = circuit_data['WH_Loc'].split('-')
                rack = wh_loc_parts[0] if len(wh_loc_parts) > 0 else ''
                position = wh_loc_parts[1] if len(wh_loc_parts) > 1 else ''
                
                formatted_data = {
                    'Circuit': circuit_data['Circuit'],
                    'Fam': circuit_data['Fam'],
                    'rack': rack,
                    'position': position,
                    'Status': circuit_data['Status'],
                    'Label_Nbr': label_nbr,
                    'check': ''  # Colonne check vide par défaut
                }
                data.append(formatted_data)
            
            # Trier les données uniquement par position numérique (ordre croissant)
            data.sort(key=lambda x: (
                int(x['position']) if x['position'].isdigit() else float('inf')
            ))
            
            # Colonnes finales pour l'impression (incluant 'check')
            print_columns = ['Circuit', 'Fam', 'rack', 'position', 'Status', 'Label_Nbr', 'check']
            
            return data, print_columns
                
        except sqlite3.Error as e:
            logging.error(f"Erreur SQL lors de la récupération des GAP: {e}")
            return [], []
        except Exception as e:
            logging.error(f"Erreur inattendue: {e}")
            return [], []
        finally:
            if conn:
                conn.close()
                
    def export_to_csv(self):
        """Exporte automatiquement les données scannées vers le dossier inventory avec backup"""
        if not self.current_rack or not self.scanned_lines:
            QMessageBox.warning(self, "Avertissement", "Aucune donnée à exporter!")
            return
            
        if not ensure_export_folders_exist():
            QMessageBox.critical(self, "Erreur", "Impossible de créer les dossiers d'export!")
            return
        
        try:
            # Générer un nom de fichier basé sur le rack et la date
            timestamp = datetime.now().strftime('%Y%m%d_%H%M%S')
            filename = f"{self.current_rack.replace(' ', '_')}_scans_{timestamp}.csv"
            
            # Chemin principal dans inventory
            main_path = EXPORT_BASE_PATH / INVENTORY_FOLDER / filename
            
            # Chemin de backup
            backup_path = EXPORT_BASE_PATH / BACKUP_FOLDER / filename
            
            # Récupérer la désignation formatée
            formatted_designation = (self.current_designation or "N/A").replace('-', '_')
            
            # Créer le fichier CSV avec la structure simplifiée
            with open(main_path, 'w', newline='', encoding='utf-8') as csvfile:
                writer = csv.writer(csvfile)
                
                # Écrire la première ligne avec les infos du rack
                writer.writerow([
                    "R",
                    "In rack",
                    "No",
                    f"{formatted_designation}_{self.current_rack}",
                    self.current_rack
                ])
                
                # Écrire chaque scan
                for label_nbr in self.scanned_lines:
                    writer.writerow([
                        "R",
                        "In rack",
                        "No",
                        f"{formatted_designation}_{self.current_rack}",
                        label_nbr
                    ])
            
            # Faire une copie pour le backup
            with open(backup_path, 'w', newline='', encoding='utf-8') as csvfile:
                writer = csv.writer(csvfile)
                
                # Écrire la première ligne avec les infos du rack
                writer.writerow([
                    "R",
                    "In rack",
                    "No",
                    f"{formatted_designation}_{self.current_rack}",
                    self.current_rack
                ])
                
                # Écrire chaque scan
                for label_nbr in self.scanned_lines:
                    writer.writerow([
                        "R",
                        "In rack",
                        "No",
                        f"{formatted_designation}_{self.current_rack}",
                        label_nbr
                    ])
            
            QMessageBox.information(
                self, 
                "Export réussi", 
                f"Données exportées avec succès vers:\n{main_path}\n\n"
                f"Total scans: {len(self.scanned_lines)}\n"
                f"Circuits uniques: {len(self.unique_circuits)}"
            )
            
        except PermissionError:
            QMessageBox.critical(
                self, 
                "Erreur de permission", 
                "Impossible d'écrire les fichiers. Permission refusée."
            )
        except Exception as e:
            QMessageBox.critical(
                self, 
                "Erreur d'export", 
                f"Une erreur est survenue lors de l'export:\n{str(e)}"
            )
            logging.error(f"Erreur export_to_csv: {e}\n{traceback.format_exc()}")

    def update_stats_display(self):
        """Met à jour l'affichage des statistiques"""
        try:
            # 1. Nombre total de scans
            total_scans = len(self.scanned_lines)
            self.total_scans_label.setText(f"Total scans: {total_scans}")
            
            # 2. Nombre de circuits uniques
            unique_count = len(self.unique_circuits)
            self.unique_scans_label.setText(f"Unique scans: {unique_count}")
            
            # Si aucun scan ou aucun rack, réinitialiser l'affichage
            if total_scans == 0 or not self.current_rack:
                self.system_count_label.setText("System Count: 0")
                self.gap_label.setText("GAP (manquants): 0")
                self.detection_label.setText("Statut: Prêt pour nouveau scan")
                self.detection_label.setStyleSheet("font-size: 20px; color: yellow;")
                
                if not self.current_rack:
                    self.info_label.setText("Aucun rack détecté")
                    self.info_label.setStyleSheet("font-size: 24px; color: red; font-weight: bold;")
                    self.designation_label.setText("")
                return
                
            # 3. Statistiques basées sur le stock système (seulement si on a des scans)
            if self.current_rack:
                conn = sqlite3.connect(self.db_path)
                cursor = conn.cursor()
                
                rack_prefix = self.current_rack.split('-')[0] if '-' in self.current_rack else self.current_rack
                
                # Compter les Label_Nbr distincts pour ce rack
                cursor.execute("""
                    SELECT COUNT(DISTINCT Label_Nbr) 
                    FROM stock_data 
                    WHERE WH_Loc LIKE ? || '%'
                """, (rack_prefix + '%',))
                
                db_count = cursor.fetchone()[0] or 0
                self.system_count_label.setText(f"System Count: {db_count}")
                
                # 4. Calcul du GAP amélioré
                if self.unique_circuits:
                    # Récupérer tous les Label_Nbr attendus
                    cursor.execute("""
                        SELECT DISTINCT Label_Nbr 
                        FROM stock_data 
                        WHERE WH_Loc LIKE ? || '%'
                    """, (rack_prefix + '%',))
                    
                    expected_labels = {str(row[0]) for row in cursor.fetchall()}
                    
                    # Deux types de GAP:
                    # 1. Codes attendus non scannés (manquants)
                    missing_in_scan = expected_labels - self.unique_circuits
                    
                    # 2. Codes scannés non trouvés en base (inconnus)
                    unknown_in_system = self.unique_circuits - expected_labels
                    
                    gap_count = len(missing_in_scan) + len(unknown_in_system)
                    
                    # Affichage détaillé du GAP
                    gap_text = f"GAP: {gap_count} ("
                    details = []
                    if missing_in_scan:
                        details.append(f"{len(missing_in_scan)} manquants")
                    if unknown_in_system:
                        details.append(f"{len(unknown_in_system)} inconnus")
                    gap_text += ", ".join(details) + ")"
                    
                    self.gap_label.setText(gap_text)
                    
                    # Mise à jour du statut avec détails
                    if gap_count == 0:
                        self.detection_label.setText("Statut: Scan complet (0 GAP)")
                        self.detection_label.setStyleSheet("font-size: 20px; color: green;")
                    else:
                        self.detection_label.setText(f"Statut: GAP détecté ({gap_text})")
                        self.detection_label.setStyleSheet("font-size: 20px; color: red;")
                        
                        # Log des GAP détectés
                        logging.warning(f"GAP détecté - {gap_text}")
                        if unknown_in_system:
                            logging.info(f"Codes inconnus dans le système: {unknown_in_system}")
                else:
                    self.gap_label.setText("GAP: -")
                    self.detection_label.setText("Statut: Aucun circuit valide scanné")
                    self.detection_label.setStyleSheet("font-size: 20px; color: red;")
                
                conn.close()
            else:
                self.system_count_label.setText("System Count: -")
                self.gap_label.setText("GAP: -")
                self.detection_label.setText("Statut: Aucun rack détecté")
                self.detection_label.setStyleSheet("font-size: 20px; color: red;")
                
        except sqlite3.Error as e:
            logging.error(f"Erreur SQL dans update_stats_display: {e}")
            self.system_count_label.setText("System Count: Erreur DB")
            self.gap_label.setText("GAP: -")
            self.detection_label.setText("Statut: Erreur base de données")
            self.detection_label.setStyleSheet("font-size: 20px; color: red;")
        except Exception as e:
            logging.error(f"Erreur inattendue dans update_stats_display: {e}")
            self.system_count_label.setText("System Count: Erreur")
            self.gap_label.setText("GAP: -")
            self.detection_label.setText("Statut: Erreur système")
            self.detection_label.setStyleSheet("font-size: 20px; color: red;")

    def update_scanner_status(self):
        """Met à jour l'affichage du statut du scanner"""
        if self.scanner_connected:
            self.scanner_status_label.setText("Statut Scanner: Scanner branché")
            self.scanner_status_label.setStyleSheet("font-size: 20px; color: green;")
        else:
            self.scanner_status_label.setText("Statut Scanner: Aucun scanner branché")
            self.scanner_status_label.setStyleSheet("font-size: 20px; color: red;")
            self.reset_scanner_state()
    
    def process_scan_file(self, file_path):
        """Traite le fichier de scan avec détection améliorée du rack"""
        current_time = time.time()
        if current_time - self.last_scan_time < self.scan_cooldown:
            return
            
        try:
            # Détection du format du fichier
            file_ext = os.path.splitext(file_path)[1].lower()
            
            lines = []
            if file_ext == '.txt':
                with open(file_path, 'r') as f:
                    lines = [line.strip() for line in f.readlines() if line.strip()]
            elif file_ext == '.csv':
                with open(file_path, 'r') as f:
                    reader = csv.reader(f)
                    lines = [row[-1].strip() for row in reader if row and row[-1].strip()]
            
            if not lines:
                return

            
            # Détection du rack
            rack_detected = False
            potential_rack = None
            
            for line in lines:
                # Pour les fichiers CSV, line est déjà le dernier élément
                # Pour les fichiers TXT, on split par virgule
                if file_ext == '.txt':
                    parts = line.split(',')
                    code = parts[-1].strip() if parts else line
                else:
                    code = line
                    
                # Critères pour identifier un rack
                if (not code.isdigit() and 
                    2 <= len(code) <= 8 and 
                    any(c.isalpha() for c in code)):
                    
                    potential_rack = code
                    rack_detected = True
                    break
        
            if not rack_detected and lines:
                # Mise à jour de l'interface sans message box
                self.detection_label.setText("Statut Rack: Rack introuvé")
                self.detection_label.setStyleSheet("font-size: 20px; color: red;")
                self.info_label.setText("Veuillez scanner le rack")
                return
            
            if potential_rack and potential_rack != self.current_rack:
                self.current_rack = potential_rack
                self.scanned_lines = []
                self.unique_circuits = set()
                self.process_rack(potential_rack)
            
            # Traitement des circuits
            new_lines = []
            new_circuits = set()
            
            for line in lines:
                if file_ext == '.txt':
                    parts = line.split(',')
                    code = parts[-1].strip() if parts else line
                else:
                    code = line
                    
                if code != potential_rack and code.isdigit():
                    new_lines.append(code)
                    new_circuits.add(code)
            
            if new_lines:
                self.scanned_lines = new_lines
                self.unique_circuits = new_circuits
                self.last_scan_time = current_time
                self.update_stats_display()
            
        except Exception as e:
            logging.error(f"Erreur de lecture: {e}")

    def clear_scans(self):
        """Réinitialise l'interface et efface le fichier de scan"""
        try:
            # Liste des chemins possibles du fichier de scan
            possible_files = []
            if self.usb_path:
                usb_path = Path(self.usb_path)
                possible_files = [
                    usb_path / "BARCODES.TXT",
                    usb_path / "BARCODES.CSV",
                    usb_path / "Scanned_Barcodes" / "BARCODES.TXT",
                    usb_path / "Scanned_Barcodes" / "BARCODES.CSV",
                    usb_path / "Scanned Barcodes" / "BARCODES.TXT",
                    usb_path / "Scanned Barcodes" / "BARCODES.CSV"
                ]
            
            # Effacer le fichier s'il existe
            file_cleared = False
            for scan_file in possible_files:
                if scan_file.exists():
                    try:
                        # Ouvrir en mode 'w' pour écraser le contenu
                        with open(scan_file, 'w', encoding='utf-8') as f:
                            f.write('')  # Écrire une chaîne vide
                        file_cleared = True
                        logging.info(f"Fichier vidé: {scan_file}")
                    except Exception as e:
                        logging.error(f"Erreur vidage fichier {scan_file}: {e}")
            
            # Réinitialiser les données en mémoire
            self.scanned_lines = []
            self.unique_circuits = set()
            self.current_rack = None
            self.current_designation = None
            
            # Mettre à jour l'interface
            self.update_interface_after_clear()
            
            if file_cleared:
                QMessageBox.information(self, "Succès", "Scanner vidé avec succès")
            else:
                QMessageBox.information(self, "Information", "Scanner réinitialisé (fichier non trouvé)")
                
        except Exception as e:
            QMessageBox.warning(self, "Erreur", f"Erreur lors de la réinitialisation: {str(e)}")
            logging.error(f"Erreur clear_scans: {e}\n{traceback.format_exc()}")
    
    def update_interface_after_clear(self):
        """Met à jour l'interface après une réinitialisation"""
        # Réinitialiser tous les labels
        self.info_label.setText("Scanner is empty")
        self.info_label.setStyleSheet("font-size: 24px; color: yellow; font-weight: bold;")
        
        self.designation_label.setText("")
        
        self.detection_label.setText("Statut Rack: Aucun rack détecté")
        self.detection_label.setStyleSheet("font-size: 20px; color: red;")
        
        # Réinitialiser les statistiques
        self.total_scans_label.setText("Total scans: 0")
        self.unique_scans_label.setText("Unique scans: 0")
        self.system_count_label.setText("System Count: 0")
        self.gap_label.setText("GAP (manquants): 0")
        
        # Remettre le statut du scanner
        self.update_scanner_status()

    def reset_scanner_state(self):
        """Réinitialise complètement l'état du scanner lorsqu'il est débranché"""
        self.current_rack = None
        self.current_designation = None
        self.scanned_lines = []
        self.unique_circuits = set()
        self.usb_path = None
        self.last_scan_time = 0
        
        # Réinitialiser l'interface
        self.detection_label.setText("Statut Rack: Aucun rack détecté")
        self.detection_label.setStyleSheet("font-size: 20px; color: red;")
        self.info_label.setText("Aucun rack détecté")
        self.designation_label.setText("")
        
        # Réinitialiser complètement les statistiques
        self.total_scans_label.setText("Total scans: 0")
        self.unique_scans_label.setText("Unique scans: 0")
        self.system_count_label.setText("System Count: 0")
        self.gap_label.setText("GAP (missings): 0")
        
        logging.info("Scanner débranché - état complètement réinitialisé")
    
    def setup_scanner_monitor(self):
        """Configure la surveillance du scanner - version USB uniquement"""
        self.usb_timer = QTimer()
        self.usb_timer.timeout.connect(self.check_usb_drives)
        self.usb_timer.start(500)  # Vérifie toutes les 500ms
    
    def setup_usb_monitor(self):
        """Configure la surveillance des lecteurs USB"""
        self.usb_timer = QTimer()
        self.usb_timer.timeout.connect(self.check_usb_drives)
        self.usb_timer.start(1000)  # Vérifie toutes les secondes
    
    def check_usb_drives(self):
        """Vérifie les lecteurs USB pour le fichier BARCODES"""
        scanner_found = False
        
        if sys.platform == 'win32':
            for drive in string.ascii_uppercase:
                path = f"{drive}:\\"
                if os.path.exists(path):
                    try:
                        drive_type = win32file.GetDriveType(path)
                        if drive_type == win32file.DRIVE_REMOVABLE:
                            # Vérifier directement les fichiers possibles
                            possible_files = [
                                os.path.join(path, "BARCODES.TXT"),
                                os.path.join(path, "BARCODES.CSV"),
                                os.path.join(path, "Scanned_Barcodes", "BARCODES.TXT"),
                                os.path.join(path, "Scanned_Barcodes", "BARCODES.CSV"),
                                os.path.join(path, "Scanned Barcodes", "BARCODES.TXT"),
                                os.path.join(path, "Scanned Barcodes", "BARCODES.CSV")
                            ]
                            
                            for file_path in possible_files:
                                if os.path.exists(file_path):
                                    self.usb_path = path
                                    scanner_found = True
                                    self.process_scan_file(file_path)
                                    break
                    except Exception as e:
                        logging.error(f"Erreur vérification lecteur {drive}: {e}")
        
        # Mettre à jour le statut du scanner
        if scanner_found != self.scanner_connected:
            self.scanner_connected = scanner_found
            self.update_scanner_status()
        
        # Réinitialiser si le scanner est débranché
        if not scanner_found and self.scanner_connected:
            self.reset_scanner_state()
    
    def check_for_scans(self):
        """Vérifie uniquement les fichiers sur USB"""
        if not self.scanner_connected:
            return
        
        # Liste des chemins possibles sur USB
        possible_files = []
        if self.usb_path:
            usb_path = Path(self.usb_path)
            possible_files = [
                usb_path / "BARCODES.TXT",
                usb_path / "BARCODES.CSV",
                usb_path / "Scanned_Barcodes" / "BARCODES.TXT",
                usb_path / "Scanned_Barcodes" / "BARCODES.CSV",
                usb_path / "Scanned Barcodes" / "BARCODES.TXT",
                usb_path / "Scanned Barcodes" / "BARCODES.CSV"
            ]
        
        for scan_file in possible_files:
            if scan_file.exists():
                self.process_scan_file(str(scan_file))
                break
        
    def process_rack(self, rack_name):
        """Traite le rack détecté et affiche les informations"""
        if not rack_name:
            self.detection_label.setText("Statut Rack: Code invalide")
            self.detection_label.setStyleSheet("font-size: 20px; color: red;")
            self.info_label.setText("Code rack invalide")
            self.designation_label.setText("")
            self.unique_circuits = set()
            self.update_stats_display()
            return
            
        conn = None
        try:
            conn = sqlite3.connect(self.db_path)
            cursor = conn.cursor()
            
            # Vérifier si le rack existe dans la table projets
            cursor.execute("SELECT Designation FROM projets WHERE Rack = ? LIMIT 1", (rack_name,))
            result = cursor.fetchone()
            
            if result:
                self.current_designation = result[0]
                display_text = f"{self.current_designation}_{rack_name}"
                self.designation_label.setText(display_text)
                self.detection_label.setText("Statut Rack: Rack détecté")
                self.detection_label.setStyleSheet("font-size: 20px; color: green;")
                self.info_label.setText(f"Rack: {rack_name}")
            else:
                self.current_designation = None
                self.designation_label.setText("")
                self.detection_label.setText("Statut Rack: Rack inconnu")
                self.detection_label.setStyleSheet("font-size: 20px; color: red;")
                self.info_label.setText(f"Rack: {rack_name} (non enregistré)")
                
            self.update_stats_display()
            
        except sqlite3.Error as e:
            self.detection_label.setText("Statut Rack: Erreur BD")
            self.detection_label.setStyleSheet("font-size: 20px; color: red;")
            logging.error(f"Erreur SQL: {e}")
        except Exception as e:
            self.detection_label.setText("Statut Rack: Erreur système")
            self.detection_label.setStyleSheet("font-size: 20px; color: red;")
            logging.error(f"Erreur inattendue: {e}")
        finally:
            if conn:
                conn.close()
    
    def go_back(self):
        self.usb_timer.stop()
        self.startup_window = StartupWindow()
        self.startup_window.showMaximized()  # Modification ici
        self.close()

class PandasModel(QAbstractTableModel):
    """Modèle pour afficher les données pandas dans QTableView"""
    def __init__(self, df):
        super().__init__()
        self._df = df

    def rowCount(self, parent=None):
        return len(self._df.index)

    def columnCount(self, parent=None):
        return len(self._df.columns)

    def data(self, index, role=Qt.DisplayRole):
        if index.isValid() and role == Qt.DisplayRole:
            return str(self._df.iloc[index.row(), index.column()])
        return None

    def headerData(self, col, orientation, role):
        if orientation == Qt.Horizontal and role == Qt.DisplayRole:
            return self._df.columns[col]
        elif orientation == Qt.Horizontal and role == Qt.ForegroundRole:
            return QColor(Qt.black)
        elif orientation == Qt.Horizontal and role == Qt.FontRole:
            font = self._font if hasattr(self, '_font') else None
            if not font:
                font = self._font = QFont()
                font.setBold(True)
                font.setPointSize(10)
            return font
        return None

class DataDisplayPage(QWidget):
    def __init__(self, parent=None):
        super().__init__(parent)
        self.parent = parent
        self.setup_ui()
        
    def setup_ui(self):
        layout = QVBoxLayout()
        
        # Bouton de retour uniquement
        nav_layout = QHBoxLayout()
        
        self.back_button = QPushButton("Retour")
        self.back_button.setStyleSheet("""
            QPushButton {
                background-color: red;
                color: black;
                padding: 8px;
                border-radius: 5px;
                font-weight: bold;
            }
            QPushButton:hover {
                background-color: #ff3333;
            }
        """)
        self.back_button.clicked.connect(self.go_back)
        
        nav_layout.addWidget(self.back_button)
        nav_layout.addStretch()
        layout.addLayout(nav_layout)
        
        # Table
        self.table = QTableView()
        self.table.setSortingEnabled(True)
        self.table.horizontalHeader().setSectionResizeMode(QHeaderView.Interactive)
        
        # Style pour les en-têtes de colonnes
        self.table.horizontalHeader().setStyleSheet("""
            QHeaderView::section {
                background-color: red;
                color: black;
                padding: 5px;
                border: 1px solid black;
                font-weight: bold;
            }
        """)
        
        # Style pour le tableau
        self.table.setStyleSheet("""
            QTableView {
                background-color: white;
                color: black;
                gridline-color: gray;
            }
            QTableView::item {
                padding: 5px;
            }
        """)
        
        layout.addWidget(self.table)
        
        self.setLayout(layout)
    
    def go_back(self):
        self.parent.stacked_widget.setCurrentIndex(0)
    
    def display_data(self, df):
        self.model = PandasModel(df)
        self.table.setModel(self.model)
        self.table.resizeColumnsToContents()

    def showEvent(self, event):
        # Obtenir la géométrie de l'écran disponible
        screen = QApplication.primaryScreen().availableGeometry()
        
        # Calculer la taille (90% de l'écran) et convertir en entiers
        width = int(screen.width() * 0.9)
        height = int(screen.height() * 0.9)
        
        # Appliquer la taille
        self.resize(width, height)
        
        # Centrer la fenêtre
        self.move(
            int(screen.center().x() - width / 2),
            int(screen.center().y() - height / 2)
        )
        
        event.accept()

class MainApplication(QWidget):
    def __init__(self):
        super().__init__()
        logo_path = str(get_assets_path() / "logoLear.jpg")
        self.setWindowIcon(QIcon(logo_path))
        self.setWindowTitle("Admin Interface - Data Processing")
        self.resize(1000, 900)  # Taille initiale
        self.setWindowState(Qt.WindowMaximized)  # Ouverture maximisée
        
        self.db_path = get_db_path()  
        self.current_df = None
        self.spinner = LoadingSpinner()
        self.init_db()
        self.setup_ui()
        self.load_initial_data()
    
    def setup_ui(self):
        self.setStyleSheet("""
            QWidget {
                background-color: black;
                color: white;
            }
            QPushButton {
                background-color: red;
                color: black;
                padding: 12px;
                border-radius: 25px;
                font-size: 14px;
                font-weight: bold;
            }
            QPushButton:hover {
                background-color: #ff3333;
            }
            QComboBox {
                background-color: red;
                color: black;
                padding: 8px;
                font-size: 14px;
                border-radius: 10px;
            }
            QTableView {
                background-color: white;
                color: black;
            }
            QLineEdit {
                background-color: white;
                color: black;
                padding: 5px;
            }
            QLabel {
                color: white;
            }
        """)

        # Widget empilé pour les pages
        self.stacked_widget = QStackedWidget()
        
        # Page principale
        self.main_page = QWidget()
        self.setup_main_page()
        self.stacked_widget.addWidget(self.main_page)
        
        # Page d'affichage des données
        self.data_page = DataDisplayPage(self)
        self.stacked_widget.addWidget(self.data_page)
        
        # Layout principal
        main_layout = QVBoxLayout()
        main_layout.addWidget(self.stacked_widget)
        self.setLayout(main_layout)
        
    
    def setup_main_page(self):
        layout = QVBoxLayout()
        layout.setContentsMargins(20, 20, 20, 20)
        layout.setSpacing(30)
        
        # Logo
        logo = QLabel()
        logo_path = str(get_assets_path() / "logoLear.jpg")
        pixmap = QPixmap(logo_path).scaled(200, 200, Qt.KeepAspectRatio)
        logo.setPixmap(pixmap)
        logo.setAlignment(Qt.AlignCenter)
        layout.addWidget(logo)
        
        # Titre encadré
        title_frame = QFrame()
        title_frame.setStyleSheet("""
            QFrame {
                border: 2px solid red;
                border-radius: 10px;
                padding: 5px;
                background-color: rgba(0, 0, 0, 150);
            }
        """)
        title_layout = QHBoxLayout(title_frame)
        title_layout.setContentsMargins(10, 5, 10, 5)

        title = QLabel("🧾 Data Processing")
        title.setAlignment(Qt.AlignCenter)
        title.setStyleSheet("""
            QLabel {
                font-size: 30px;
                font-weight: bold;
                color: red;
            }
        """)
        title_layout.addWidget(title)
        layout.addWidget(title_frame, alignment=Qt.AlignCenter)
        
        # Style pour les boutons principaux (uniforme)
        main_button_style = """
            QPushButton {
                background-color: qlineargradient(x1:0, y1:0, x2:1, y2:1,
                                        stop:0 black, stop:0 red);
                color: black;
                padding: 15px;
                border: 2px solid black;
                border-radius: 25px;
                font-size: 18px;
                font-weight: bold;
                min-width: 300px;
                min-height: 70px;
            }
            QPushButton:hover {
                background-color: white;
                border: 2px solid black;
            }
        """

        # Création des boutons principaux
        self.prn_button = QPushButton("Process PRN file")
        self.prn_button.setStyleSheet(main_button_style)
        self.prn_button.clicked.connect(self.process_prn_file)

        self.excel_button = QPushButton("Import Projects")
        self.excel_button.setStyleSheet(main_button_style)
        self.excel_button.clicked.connect(self.import_excel_file)

        self.show_data_button = QPushButton("Show Data")
        self.show_data_button.setStyleSheet(main_button_style)
        self.show_data_button.clicked.connect(self.show_data_page)

        self.consolidate_button = QPushButton("Consolidate Scans")
        self.consolidate_button.setStyleSheet(main_button_style)
        self.consolidate_button.clicked.connect(self.merge_csv_files)

        self.consolidate_gap_button = QPushButton("Consolidate GAP")
        self.consolidate_gap_button.setStyleSheet(main_button_style)
        self.consolidate_gap_button.clicked.connect(self.merge_gap_files)

        # Nouvelle disposition des boutons - 2 colonnes avec espacement équilibré
        buttons_grid = QGridLayout()
        buttons_grid.setSpacing(20)
        buttons_grid.setContentsMargins(50, 0, 50, 0)  # Marges gauche/droite

        # Première ligne - Process PRN et Import Projects
        buttons_grid.addWidget(self.prn_button, 0, 0)
        buttons_grid.addWidget(self.excel_button, 0, 1)

        # Deuxième ligne - Consolidate Scans et Consolidate GAP
        buttons_grid.addWidget(self.consolidate_button, 1, 0)
        buttons_grid.addWidget(self.consolidate_gap_button, 1, 1)

        # Troisième ligne - Show Data centré sur les 2 colonnes
        buttons_grid.addWidget(self.show_data_button, 2, 0, 1, 2, Qt.AlignCenter)

        # Conteneur pour la grille de boutons
        buttons_container = QWidget()
        buttons_container.setLayout(buttons_grid)
        layout.addWidget(buttons_container, alignment=Qt.AlignCenter)
        
        # Barre de sélection et boutons secondaires (ligne du bas)
        bottom_layout = QHBoxLayout()
        bottom_layout.setSpacing(15)
        
        # Sélecteur de données
        self.data_selector = QComboBox()
        self.data_selector.addItems(["Show Stock Data", "Show Projects Data"])
        self.data_selector.setStyleSheet("""
            QComboBox {
                background-color: red;
                color: black;
                padding: 8px;
                font-size: 14px;
                border-radius: 10px;
                min-width: 200px;
            }
        """)
        
        # Boutons secondaires
        self.change_pass_button = QPushButton("Change Password")
        self.change_pass_button.setStyleSheet("""
            QPushButton {
                background-color: red;
                color: black;
                padding: 8px 12px;
                border-radius: 15px;
                font-size: 14px;
                font-weight: bold;
                min-width: 150px;
            }
            QPushButton:hover {
                background-color: #ff3333;
            }
        """)
        self.change_pass_button.clicked.connect(self.change_password)

        self.logout_button = QPushButton("Logout")
        self.logout_button.setStyleSheet("""
            QPushButton {
                background-color: red;
                color: black;
                padding: 8px 12px;
                border-radius: 15px;
                font-size: 14px;
                font-weight: bold;
                min-width: 150px;
            }
            QPushButton:hover {
                background-color: #ff3333;
            }
        """)
        self.logout_button.clicked.connect(self.logout)
        
        # Ajout des éléments à la ligne du bas
        bottom_layout.addWidget(self.data_selector)
        bottom_layout.addStretch()
        bottom_layout.addWidget(self.change_pass_button)
        bottom_layout.addWidget(self.logout_button)
        
        layout.addLayout(bottom_layout)
        
        # Barre de progression
        self.progress_bar = QProgressBar()
        self.progress_bar.setValue(0)
        self.progress_bar.setVisible(False)
        self.progress_bar.setStyleSheet("""
            QProgressBar {
                border: 2px solid grey;
                border-radius: 5px;
                background-color: black;
                height: 20px;
            }
            QProgressBar::chunk {
                background-color: red;
                width: 10px;
            }
        """)
        layout.addWidget(self.progress_bar)
        
        self.main_page.setLayout(layout)
    
    def logout(self):
        """Retour à l'écran de login"""
        self.close()
        self.login_window = LoginWindow()
        self.login_window.show()
    
    def show_data_page(self):
        self.spinner.start("Loading...")
        QTimer.singleShot(1000, self.load_and_show_data)
    
    def load_and_show_data(self):
        conn = None
        try:
            index = self.data_selector.currentIndex()
            conn = sqlite3.connect(self.db_path)
            
            if index == 0:
                df = pd.read_sql("SELECT * FROM stock_data", conn)
            else:
                df = pd.read_sql("SELECT * FROM projets", conn)
            
            self.current_df = df
            self.data_page.display_data(df)
            self.stacked_widget.setCurrentIndex(1)
            
        except Exception as e:
            QMessageBox.warning(self, "Erreur", f"Erreur lors du chargement : {str(e)}")
            logging.error(f"Erreur lors du chargement des données: {e}")
        finally:
            self.spinner.stop()
            if conn:
                conn.close()

    def merge_csv_files(self):
        """Fusionne les fichiers CSV d'un dossier en un seul fichier en conservant toutes les lignes"""
        try:
            # Demander le dossier source
            source_dir = QFileDialog.getExistingDirectory(
                self,
                "Sélectionner le dossier contenant les fichiers CSV à fusionner",
                str(EXPORT_BASE_PATH),
                QFileDialog.ShowDirsOnly
            )
            
            if not source_dir:
                return
                
            # Vérifier les fichiers CSV
            csv_files = [f for f in Path(source_dir).glob('*.csv') if f.is_file()]
            if not csv_files:
                QMessageBox.warning(self, "Avertissement", "Aucun fichier CSV trouvé!")
                return
                
            # Demander le fichier de sortie
            default_name = f"merged_{datetime.now().strftime('%Y%m%d_%H%M%S')}.csv"
            output_path, _ = QFileDialog.getSaveFileName(
                self,
                "Enregistrer sous",
                str(EXPORT_BASE_PATH / default_name),
                "Fichiers CSV (*.csv)"
            )
            
            if not output_path:
                return
                
            self.spinner.start("Loading...")
            QApplication.processEvents()
            
            # Écrire tous les fichiers sans sauter d'en-têtes
            with open(output_path, 'w', newline='', encoding='utf-8-sig') as out_file:
                writer = csv.writer(out_file)
                
                for i, csv_file in enumerate(csv_files):
                    try:
                        with open(csv_file, 'r', newline='', encoding='utf-8-sig') as in_file:
                            reader = csv.reader(in_file)
                            
                            # Écrire toutes les lignes du fichier
                            for row in reader:
                                writer.writerow(row)
                                
                    except Exception as e:
                        logging.warning(f"Erreur lecture {csv_file.name}: {e}")
                        continue
                        
            self.spinner.stop()
            QMessageBox.information(
                self,
                "Succes",
                f"Consolidation finished!\n\n"
                f"Consolidated files: {len(csv_files)}\n"
                f"Saved in: {output_path}"
            )
            
        except Exception as e:
            self.spinner.stop()
            QMessageBox.critical(
                self,
                "Erreur",
                f"Erreur lors de la fusion:\n{str(e)}"
            )
            logging.error(f"Erreur merge_csv_files: {e}\n{traceback.format_exc()}")
    def merge_gap_files(self):
        """Fusionne les fichiers GAP en un seul fichier avec les colonnes complètes"""
        try:
            # Demander le dossier source des fichiers GAP
            source_dir = QFileDialog.getExistingDirectory(
                self,
                "Sélectionner le dossier contenant les fichiers GAP à fusionner",
                str(EXPORT_BASE_PATH / GAP_FOLDER),
                QFileDialog.ShowDirsOnly
            )
            
            if not source_dir:
                return
                
            # Vérifier les fichiers CSV dans le dossier GAP
            gap_files = [f for f in Path(source_dir).glob('*_gap_*.csv') if f.is_file()]
            if not gap_files:
                QMessageBox.warning(self, "Avertissement", "Aucun fichier GAP trouvé!")
                return
                
            # Demander le fichier de sortie
            default_name = f"merged_gap_{datetime.now().strftime('%Y%m%d_%H%M%S')}.csv"
            output_path, _ = QFileDialog.getSaveFileName(
                self,
                "Enregistrer le fichier GAP fusionné",
                str(EXPORT_BASE_PATH / default_name),
                "Fichiers CSV (*.csv)"
            )
            
            if not output_path:
                return
                
            self.spinner.start("Fusion des GAP en cours...")
            QApplication.processEvents()
            
            # Liste pour stocker tous les DataFrames
            dfs = []
            
            # Lire chaque fichier GAP
            for gap_file in gap_files:
                try:
                    df = pd.read_csv(gap_file)
                    dfs.append(df)
                except Exception as e:
                    logging.warning(f"Erreur lecture {gap_file.name}: {e}")
                    continue
                    
            if not dfs:
                self.spinner.stop()
                QMessageBox.warning(self, "Avertissement", "Aucune donnée GAP valide à fusionner!")
                return
                
            # Fusionner tous les DataFrames
            merged_df = pd.concat(dfs, ignore_index=True)
            
            # Sauvegarder le fichier fusionné
            merged_df.to_csv(output_path, index=False, encoding='utf-8-sig')
            
            self.spinner.stop()
            QMessageBox.information(
                self,
                "Succès",
                f"Fusion des GAP terminée!\n\n"
                f"Fichiers fusionnés: {len(dfs)}\n"
                f"Enregistré sous: {output_path}\n"
                f"Total circuits GAP: {len(merged_df)}"
            )
            
        except Exception as e:
            self.spinner.stop()
            QMessageBox.critical(
                self,
                "Erreur",
                f"Erreur lors de la fusion des GAP:\n{str(e)}"
            )
            logging.error(f"Erreur merge_gap_files: {e}\n{traceback.format_exc()}")
    def init_db(self):
        try:
            conn = sqlite3.connect(self.db_path)
            cursor = conn.cursor()

            cursor.execute("""
                CREATE TABLE IF NOT EXISTS stock_data (
                    Cut_Mch VARCHAR(100), 
                    Circuit VARCHAR(100), 
                    Fam VARCHAR(60), 
                    Effdate VARCHAR(60),
                    Status VARCHAR(60), 
                    WH_Loc VARCHAR(60), 
                    Inv_Loc VARCHAR(60),
                    Label_Nbr VARCHAR(20), 
                    Qty INT, 
                    P_Ord1 VARCHAR(20), 
                    P_Ord2 VARCHAR(20), 
                    KBN_Lot VARCHAR(30)
                )
            """)

            cursor.execute("""
                CREATE TABLE IF NOT EXISTS projets (
                    Family VARCHAR(30),
                    Rack VARCHAR(60), 
                    Designation VARCHAR(60)
                )
            """)

            cursor.execute("""
                CREATE TABLE IF NOT EXISTS users (
                    username TEXT PRIMARY KEY,
                    password_hash TEXT NOT NULL
                )
            """)

            conn.commit()
        except sqlite3.Error as e:
            QMessageBox.critical(self, "Erreur DB", f"Erreur d'initialisation : {str(e)}")
        finally:
            if conn:
                conn.close()

    def load_initial_data(self):
        """Charge les données au démarrage de l'application"""
        try:
            conn = sqlite3.connect(self.db_path)
            
            stock_df = pd.read_sql("SELECT * FROM stock_data LIMIT 1", conn)
            if not stock_df.empty:
                self.data_selector.setCurrentIndex(0)
                return
            
            projets_df = pd.read_sql("SELECT * FROM projets LIMIT 1", conn)
            if not projets_df.empty:
                self.data_selector.setCurrentIndex(1)
                
        except Exception as e:
            QMessageBox.warning(self, "Chargement", f"Aucune donnée à afficher : {str(e)}")
        finally:
            if conn:
                conn.close()

    def change_password(self):
        old_password, ok = QInputDialog.getText(
            self, 
            'Vérification', 
            'Entrez votre ancien mot de passe :',
            QLineEdit.Password
        )
        
        if not ok or not old_password:
            return
            
        try:
            conn = sqlite3.connect(self.db_path)
            cursor = conn.cursor()
            
            cursor.execute(
                "SELECT password_hash FROM users WHERE username = 'admin'"
            )
            result = cursor.fetchone()
            
            if not result:
                QMessageBox.warning(self, "Erreur", "Utilisateur admin introuvable")
                return
                
            stored_hash = result[0]
            input_hash = sha256(old_password.encode()).hexdigest()
            
            if input_hash != stored_hash:
                QMessageBox.warning(self, "Erreur", "Ancien mot de passe incorrect")
                return
                
            new_password, ok = QInputDialog.getText(
                self, 
                'Changer le mot de passe', 
                'Entrez le nouveau mot de passe :',
                QLineEdit.Password
            )
            
            if not ok or not new_password:
                return
                
            confirm_password, ok = QInputDialog.getText(
                self, 
                'Confirmation', 
                'Confirmez le nouveau mot de passe :',
                QLineEdit.Password
            )
            
            if not ok or not confirm_password:
                return
                
            if new_password != confirm_password:
                QMessageBox.warning(self, "Erreur", "Les mots de passe ne correspondent pas")
                return
                
            new_hash = sha256(new_password.encode()).hexdigest()
            cursor.execute(
                "UPDATE users SET password_hash = ? WHERE username = 'admin'",
                (new_hash,)
            )
            conn.commit()
            
            QMessageBox.information(
                self, 
                "Succès", 
                "Mot de passe changé avec succès"
            )
            
        except Exception as e:
            QMessageBox.critical(
                self, 
                "Erreur", 
                f"Erreur lors du changement de mot de passe : {str(e)}"
            )
            if conn:
                conn.rollback()
        finally:
            if conn:
                conn.close()

    def import_excel_file(self):
        fichier, _ = QFileDialog.getOpenFileName(
            self, 
            "Importer fichier Excel", 
            "", 
            "Fichiers Excel (*.xlsx *.xls)"
        )
        
        if not fichier:
            return
            
        try:
            self.spinner.start("Importation du fichier Excel...")
            QApplication.processEvents()
            
            conn = sqlite3.connect(self.db_path)
            df = pd.read_excel(fichier)
            df.columns = df.columns.str.strip()
            df = df.loc[:, ~df.columns.str.contains('^Unnamed', case=False)]
            
            colonnes_attendues = ['Family', 'Rack', 'Designation']
            if not all(col in df.columns for col in colonnes_attendues):
                QMessageBox.warning(
                    self, 
                    "Avertissement", 
                    "Le fichier ne contient pas les colonnes requises (Family, Rack, Designation)."
                )
                return

            df.to_sql('projets', conn, if_exists='replace', index=False)
            conn.commit()
            
            self.current_df = df
            self.data_selector.setCurrentIndex(1)
            
            self.spinner.stop()  # Arrêt du spinner avant le message
            QMessageBox.information(
                self, 
                "Succès", 
                "Fichier Excel importé avec succès.\n"
                f"{len(df)} enregistrements ajoutés."
            )
            
        except Exception as e:
            self.spinner.stop()
            QMessageBox.critical(
                self, 
                "Erreur", 
                f"Erreur lors de l'importation :\n{str(e)}"
            )
            if conn:
                conn.rollback()
        finally:
            if conn:
                conn.close()

    def process_prn_file(self):
        try:
            file_path, _ = QFileDialog.getOpenFileName(
                self, 
                "Sélectionner un fichier PRN", 
                "", 
                "Fichiers PRN (*.prn)"
            )
            
            if not file_path:
                return
    
            self.progress_bar.setVisible(True)
            self.progress_bar.setValue(10)
            QApplication.processEvents()
    
            self.spinner.start("Traitement...")
            QApplication.processEvents()
    
            with open(file_path, 'r', encoding='utf-8', errors='ignore') as f:
                all_lines = f.readlines()
    
            self.progress_bar.setValue(30)
            QApplication.processEvents()
    
            valid_lines = [line for line in all_lines if line.strip() and re.match(r'^[A-Z0-9]{5,}\s{2,}', line)]
            valid_content = ''.join(valid_lines)
            
            colspecs = [
                (0, 8), (9, 27), (28, 31), (32, 40), (41, 49),
                (50, 58), (59, 67), (68, 84), (85, 90),
                (91, 96), (97, 105), (106, 114)
            ]
            column_names = [
                "Cut_Mch", "Circuit", "Fam", "Effdate", "Status",
                "WH_Loc", "Inv_Loc", "Label_Nbr", "Qty", "P_Ord1", "P_Ord2", "KBN_Lot"
            ]
    
            self.progress_bar.setValue(50)
            QApplication.processEvents()
    
            df = pd.read_fwf(StringIO(valid_content), colspecs=colspecs, header=None, dtype={7: str, 11: str})
            df.columns = column_names
            df = df[df['Status'].str.strip().isin(["IN RACK", "SUPPLIER", "TRANSIT"])]
    
            self.progress_bar.setValue(70)
            QApplication.processEvents()
    
            conn = sqlite3.connect(self.db_path)
            
            df.to_sql("stock_data", conn, if_exists="replace", index=False)
            conn.commit()
    
            self.progress_bar.setValue(90)
            QApplication.processEvents()
    
            self.current_df = df
            self.data_selector.setCurrentIndex(0)
            
            self.spinner.stop()
            QMessageBox.information(
                self, 
                "Succès", 
                f"Données Stock sauvegardées ({len(df)} enregistrements)."
            )
            
        except Exception as e:
            self.spinner.stop()
            QMessageBox.critical(
                self, 
                "Erreur", 
                f"Erreur lors du traitement :\n{str(e)}"
            )
            if conn:
                conn.rollback()
        finally:
            self.progress_bar.setVisible(False)
            if conn:
                conn.close()


if __name__ == "__main__":
    # Configurer le logging avant tout
    logging.basicConfig(
        filename=get_log_path(),
        level=logging.INFO,
        format='%(asctime)s - %(levelname)s - %(message)s'
    )
    
    try:
        app = QApplication(sys.argv)
        startup_window = StartupWindow()
        startup_window.show()
        sys.exit(app.exec_())
    except Exception as e:
        logging.critical(f"Erreur au lancement: {str(e)}\n{traceback.format_exc()}")
        QMessageBox.critical(None, "Erreur", f"Impossible de démarrer l'application:\n{str(e)}")