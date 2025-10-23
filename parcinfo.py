import sys
import sqlite3
import pandas as pd
from datetime import datetime
from PyQt5 import QtWidgets, QtCore, QtGui
from PyQt5.QtWidgets import (QApplication, QMainWindow, QWidget, QVBoxLayout, QHBoxLayout, 
                             QTableWidget, QTableWidgetItem, QPushButton, QLabel, QLineEdit, 
                             QMessageBox, QComboBox, QDateEdit, QHeaderView, QTabWidget,
                             QFileDialog, QToolBar, QStatusBar, QAction, QDialog, QFormLayout,
                             QDialogButtonBox, QDialog)
from PyQt5.QtCore import Qt, QDate
from PyQt5.QtGui import QIcon, QFont, QPalette, QColor
import matplotlib.pyplot as plt
from reportlab.pdfgen import canvas
from reportlab.lib.pagesizes import letter
from docx import Document
import os
import hashlib

class LoginDialog(QDialog):
    
    def __init__(self, parent=None):
        super().__init__(parent)
        self.setWindowTitle("Connexion Administrateur")
        self.setFixedSize(400, 200)
        self.setModal(True)
        
        # Configuration des identifiants (à remplacer par une base de données en production)
        self.correct_username = "admin"
        self.correct_password_hash = self.hash_password("admin")  # Mot de passe par défaut
        
        self.setup_ui()
        
    def hash_password(self, password):
        """Hash le mot de passe avec SHA-256 pour la sécurité"""
        return hashlib.sha256(password.encode()).hexdigest()
        
    def setup_ui(self):
        """Configure l'interface utilisateur du login"""
        layout = QVBoxLayout()
        
        # Titre
        title_label = QLabel("Connexion Administrateur")
        title_label.setAlignment(Qt.AlignCenter)
        title_label.setStyleSheet("font-size: 16px; font-weight: bold; color: #2c3e50; margin: 10px;")
        layout.addWidget(title_label)
        
        # Formulaire
        form_layout = QFormLayout()
        
        # Champ utilisateur
        self.username_input = QLineEdit()
        self.username_input.setPlaceholderText("Entrez votre nom d'utilisateur")
        self.username_input.setStyleSheet("padding: 8px; border: 1px solid #bdc3c7; border-radius: 4px;")
        form_layout.addRow("Utilisateur:", self.username_input)
        
        # Champ mot de passe
        self.password_input = QLineEdit()
        self.password_input.setPlaceholderText("Entrez votre mot de passe")
        self.password_input.setEchoMode(QLineEdit.Password)
        self.password_input.setStyleSheet("padding: 8px; border: 1px solid #bdc3c7; border-radius: 4px;")
        form_layout.addRow("Mot de passe:", self.password_input)
        
        layout.addLayout(form_layout)
        
        # Boutons
        button_layout = QHBoxLayout()
        
        self.login_button = QPushButton("Se connecter")
        self.login_button.setStyleSheet("""
            QPushButton {
                background-color: #3498db;
                color: white;
                border: none;
                padding: 10px;
                border-radius: 4px;
                font-weight: bold;
            }
            QPushButton:hover {
                background-color: #2980b9;
            }
            QPushButton:pressed {
                background-color: #21618c;
            }
        """)
        self.login_button.clicked.connect(self.authenticate)
        
        self.cancel_button = QPushButton("Annuler")
        self.cancel_button.setStyleSheet("""
            QPushButton {
                background-color: #95a5a6;
                color: white;
                border: none;
                padding: 10px;
                border-radius: 4px;
            }
            QPushButton:hover {
                background-color: #7f8c8d;
            }
        """)
        self.cancel_button.clicked.connect(self.reject)
        
        button_layout.addWidget(self.login_button)
        button_layout.addWidget(self.cancel_button)
        layout.addLayout(button_layout)
        
        # Raccourci clavier : Enter pour valider
        self.login_button.setDefault(True)
        
        self.setLayout(layout)
        
    def authenticate(self):
        """Authentifie l'utilisateur"""
        username = self.username_input.text().strip()
        password = self.password_input.text()
        
        if not username or not password:
            QMessageBox.warning(self, "Champs manquants", 
                              "Veuillez remplir tous les champs.")
            return
            
        # Vérification des identifiants
        password_hash = self.hash_password(password)
        
        if username == self.correct_username and password_hash == self.correct_password_hash:
            QMessageBox.information(self, "Connexion réussie", 
                                  "Authentification réussie! Accès à l'application autorisé.")
            self.accept()  # Ferme le dialogue avec le statut "accepté"
        else:
            QMessageBox.critical(self, "Échec de connexion", 
                               "Nom d'utilisateur ou mot de passe incorrect.")
            self.password_input.clear()
            self.username_input.selectAll()
            self.username_input.setFocus()

class ColumnNamesDialog(QDialog):
    def __init__(self, current_names, parent=None):
        super().__init__(parent)
        self.setWindowTitle("Configurer les noms des colonnes")
        self.setModal(True)
        self.layout = QFormLayout(self)
        
        self.fields = {}
        for key, value in current_names.items():
            self.fields[key] = QLineEdit(value)
            self.layout.addRow(f"{key}:", self.fields[key])
        
        buttons = QDialogButtonBox(QDialogButtonBox.Ok | QDialogButtonBox.Cancel)
        buttons.accepted.connect(self.accept)
        buttons.rejected.connect(self.reject)
        self.layout.addRow(buttons)
    
    def get_names(self):
        return {key: field.text() for key, field in self.fields.items()}

class BTPStockApp(QMainWindow):
    def __init__(self):
        super().__init__()
        
        # Vérification de l'authentification avant d'initialiser l'application
        if not self.check_authentication():
            sys.exit(0)  # Quitte l'application si l'authentification échoue
            
        self.setWindowTitle("Gestion de Parc Informatique ")
        self.setGeometry(100, 100, 1200, 700)
        
        # Noms des colonnes (modifiables)
        self.column_names = {
            'nom_machine': 'Nom Machine',
            'numero_machine': 'Numéro Machine',
            'modele': 'Modèle',
            'nom_chauffeur': 'Nom Propriétaire',
            'entretien_simple': 'Entretien Simple',
            'entretien_complet': 'Entretien Complet',
            'nom_chantier': 'Nom Département'
        }
        
        self.initUI()
        self.createDatabase()
        self.loadData()
        
    def check_authentication(self):
        """
        Vérifie l'authentification de l'utilisateur
        Retourne True si authentifié, False sinon
        """
        login_dialog = LoginDialog()
        result = login_dialog.exec_()  # Ouvre le dialogue modal
        
        if result == QDialog.Accepted:
            return True
        else:
            QMessageBox.information(None, "Au revoir", 
                                  "Application fermée. Authentification requise.")
            return False
        
    def initUI(self):
        # Configuration du style
        self.setStyleSheet("""
            QMainWindow {
                background-color: #f0f0f0;
            }
            QTableWidget {
                background-color: white;
                alternate-background-color: #f0f0f0;
                gridline-color: #d0d0d0;
                border: 1px solid #c0c0c0;
            }
            QHeaderView::section {
                background-color: #3f51b5;
                color: white;
                padding: 4px;
                border: 1px solid #c0c0c0;
                font-weight: bold;
            }
            QPushButton {
                background-color: #3f51b5;
                color: white;
                border: none;
                padding: 8px 16px;
                border-radius: 4px;
                font-weight: bold;
            }
            QPushButton:hover {
                background-color: #303f9f;
            }
            QPushButton:pressed {
                background-color: #283593;
            }
            QLineEdit, QDateEdit, QComboBox {
                padding: 6px;
                border: 1px solid #c0c0c0;
                border-radius: 4px;
            }
            QLabel {
                font-weight: bold;
                color: #333333;
            }
        """)
        
        # Widget central et layout principal
        central_widget = QWidget()
        self.setCentralWidget(central_widget)
        main_layout = QVBoxLayout(central_widget)
        
        # Barre d'outils
        toolbar = QToolBar()
        self.addToolBar(toolbar)
        
        # Actions
        export_excel_action = QAction('Excel', self)
        export_excel_action.triggered.connect(self.exportToExcel)
        toolbar.addAction(export_excel_action)
        
        export_pdf_action = QAction('PDF', self)
        export_pdf_action.triggered.connect(self.exportToPDF)
        toolbar.addAction(export_pdf_action)
        
        export_word_action = QAction('Word', self)
        export_word_action.triggered.connect(self.exportToWord)
        toolbar.addAction(export_word_action)
        
        config_columns_action = QAction('Configurer colonnes', self)
        config_columns_action.triggered.connect(self.configureColumnNames)
        toolbar.addAction(config_columns_action)
        
        # Ajout d'une action de déconnexion
        logout_action = QAction('Déconnexion', self)
        logout_action.triggered.connect(self.logout)
        toolbar.addAction(logout_action)
        
        # Formulaire d'ajout
        form_widget = QWidget()
        form_layout = QHBoxLayout(form_widget)
        
        self.nom_machine_input = QLineEdit()
        self.nom_machine_input.setPlaceholderText(self.column_names['nom_machine'])
        form_layout.addWidget(self.nom_machine_input)
        
        self.numero_machine_input = QLineEdit()
        self.numero_machine_input.setPlaceholderText(self.column_names['numero_machine'])
        form_layout.addWidget(self.numero_machine_input)
        
        self.modele_input = QLineEdit()
        self.modele_input.setPlaceholderText(self.column_names['modele'])
        form_layout.addWidget(self.modele_input)
        
        self.nom_chauffeur_input = QLineEdit()
        self.nom_chauffeur_input.setPlaceholderText(self.column_names['nom_chauffeur'])
        form_layout.addWidget(self.nom_chauffeur_input)
        
        self.entretien_simple_input = QLineEdit()
        self.entretien_simple_input.setPlaceholderText(self.column_names['entretien_simple'])
        form_layout.addWidget(self.entretien_simple_input)
        
        self.entretien_complet_input = QLineEdit()
        self.entretien_complet_input.setPlaceholderText(self.column_names['entretien_complet'])
        form_layout.addWidget(self.entretien_complet_input)
        
        self.nom_chantier_input = QLineEdit()
        self.nom_chantier_input.setPlaceholderText(self.column_names['nom_chantier'])
        form_layout.addWidget(self.nom_chantier_input)
        
        add_button = QPushButton("Ajouter")
        add_button.clicked.connect(self.addEquipment)
        form_layout.addWidget(add_button)
        
        main_layout.addWidget(form_widget)
        
        # Tableau de données
        self.table = QTableWidget()
        self.table.setColumnCount(8)
        self.updateTableHeaders()
        self.table.horizontalHeader().setSectionResizeMode(QHeaderView.Stretch)
        self.table.setAlternatingRowColors(True)
        self.table.setSelectionBehavior(QTableWidget.SelectRows)
        main_layout.addWidget(self.table)
        
        # Boutons d'action
        button_widget = QWidget()
        button_layout = QHBoxLayout(button_widget)
        
        delete_button = QPushButton("Supprimer")
        delete_button.clicked.connect(self.deleteEquipment)
        button_layout.addWidget(delete_button)
        
        edit_button = QPushButton("Modifier")
        edit_button.clicked.connect(self.editEquipment)
        button_layout.addWidget(edit_button)
        
        refresh_button = QPushButton("Actualiser")
        refresh_button.clicked.connect(self.loadData)
        button_layout.addWidget(refresh_button)
        
        main_layout.addWidget(button_widget)
        
        # Barre de statut
        self.statusBar = QStatusBar()
        self.setStatusBar(self.statusBar)
        self.statusBar.showMessage("Connecté en tant qu'administrateur - Prêt")
        
    def logout(self):
        """Déconnecte l'utilisateur et ferme l'application"""
        reply = QMessageBox.question(self, "Déconnexion", 
                                   "Êtes-vous sûr de vouloir vous déconnecter?",
                                   QMessageBox.Yes | QMessageBox.No)
        
        if reply == QMessageBox.Yes:
            self.close()
    
    def updateTableHeaders(self):
        headers = [
            "ID",
            self.column_names['nom_machine'],
            self.column_names['numero_machine'],
            self.column_names['modele'],
            self.column_names['nom_chauffeur'],
            self.column_names['entretien_simple'],
            self.column_names['entretien_complet'],
            self.column_names['nom_chantier']
        ]
        self.table.setHorizontalHeaderLabels(headers)
        
    def configureColumnNames(self):
        dialog = ColumnNamesDialog(self.column_names, self)
        if dialog.exec_() == QDialog.Accepted:
            self.column_names = dialog.get_names()
            self.updateTableHeaders()
            self.loadData()
            QMessageBox.information(self, "Succès", "Noms des colonnes mis à jour avec succès!")
        
    def createDatabase(self):
        self.conn = sqlite3.connect('btp_stock.db')
        self.cursor = self.conn.cursor()
        self.cursor.execute('''
            CREATE TABLE IF NOT EXISTS equipements (
                id INTEGER PRIMARY KEY AUTOINCREMENT,
                nom_machine TEXT,
                numero_machine INTEGER,
                modele TEXT,
                nom_chauffeur TEXT,
                entretien_simple TEXT,
                entretien_complet TEXT,
                nom_chantier TEXT
            )
        ''')
        self.conn.commit()
        
    def loadData(self):
        self.cursor.execute("SELECT * FROM equipements")
        data = self.cursor.fetchall()
        
        self.table.setRowCount(len(data))
        for row_idx, row_data in enumerate(data):
            for col_idx, col_data in enumerate(row_data):
                self.table.setItem(row_idx, col_idx, QTableWidgetItem(str(col_data)))
                
        self.statusBar.showMessage(f"{len(data)} équipements chargés - Connecté en tant qu'administrateur")
        
    def addEquipment(self):
        nom_machine = self.nom_machine_input.text()
        numero_machine = self.numero_machine_input.text()
        modele = self.modele_input.text()
        nom_chauffeur = self.nom_chauffeur_input.text()
        entretien_simple = self.entretien_simple_input.text()
        entretien_complet = self.entretien_complet_input.text()
        nom_chantier = self.nom_chantier_input.text()
        
        if not nom_machine or not numero_machine:
            QMessageBox.warning(self, "Erreur", "Le nom et le numéro de machine sont obligatoires!")
            return
            
        try:
            self.cursor.execute('''
                INSERT INTO equipements (nom_machine, numero_machine, modele, nom_chauffeur, entretien_simple, entretien_complet, nom_chantier)
                VALUES (?, ?, ?, ?, ?, ?, ?)
            ''', (nom_machine, numero_machine, modele, nom_chauffeur, entretien_simple, entretien_complet, nom_chantier))
            self.conn.commit()
            
            # Réinitialiser les champs
            self.nom_machine_input.clear()
            self.numero_machine_input.clear()
            self.modele_input.clear()
            self.nom_chauffeur_input.clear()
            self.entretien_simple_input.clear()
            self.entretien_complet_input.clear()
            self.nom_chantier_input.clear()
            
            self.loadData()
            self.statusBar.showMessage("Équipement ajouté avec succès")
            
        except Exception as e:
            QMessageBox.critical(self, "Erreur", f"Erreur lors de l'ajout: {str(e)}")
            
    def deleteEquipment(self):
        selected_rows = self.table.selectionModel().selectedRows()
        if not selected_rows:
            QMessageBox.warning(self, "Erreur", "Veuillez sélectionner un équipement à supprimer!")
            return
            
        reply = QMessageBox.question(self, "Confirmation", 
                                    "Êtes-vous sûr de vouloir supprimer cet équipement?",
                                    QMessageBox.Yes | QMessageBox.No)
        
        if reply == QMessageBox.Yes:
            for selected_row in selected_rows:
                row_idx = selected_row.row()
                equip_id = self.table.item(row_idx, 0).text()
                
                self.cursor.execute("DELETE FROM equipements WHERE id=?", (equip_id,))
                self.conn.commit()
                
            self.loadData()
            self.statusBar.showMessage("Équipement(s) supprimé(s) avec succès")
            
    def editEquipment(self):
        selected_rows = self.table.selectionModel().selectedRows()
        if not selected_rows or len(selected_rows) > 1:
            QMessageBox.warning(self, "Erreur", "Veuillez sélectionner un seul équipement à modifier!")
            return
            
        row_idx = selected_rows[0].row()
        equip_id = self.table.item(row_idx, 0).text()
        
        # Créer un dialogue de modification
        dialog = QDialog(self)
        dialog.setWindowTitle("Modifier l'équipement")
        dialog.setModal(True)
        layout = QFormLayout(dialog)
        
        # Récupérer les données actuelles
        self.cursor.execute("SELECT * FROM equipements WHERE id=?", (equip_id,))
        equip_data = self.cursor.fetchone()
        
        # Créer les champs de saisie avec les valeurs actuelles
        nom_machine_edit = QLineEdit(equip_data[1])
        numero_machine_edit = QLineEdit(str(equip_data[2]))
        modele_edit = QLineEdit(equip_data[3])
        nom_chauffeur_edit = QLineEdit(equip_data[4])
        entretien_simple_edit = QLineEdit(equip_data[5])
        entretien_complet_edit = QLineEdit(equip_data[6])
        nom_chantier_edit = QLineEdit(equip_data[7])
        
        layout.addRow(f"{self.column_names['nom_machine']}:", nom_machine_edit)
        layout.addRow(f"{self.column_names['numero_machine']}:", numero_machine_edit)
        layout.addRow(f"{self.column_names['modele']}:", modele_edit)
        layout.addRow(f"{self.column_names['nom_chauffeur']}:", nom_chauffeur_edit)
        layout.addRow(f"{self.column_names['entretien_simple']}:", entretien_simple_edit)
        layout.addRow(f"{self.column_names['entretien_complet']}:", entretien_complet_edit)
        layout.addRow(f"{self.column_names['nom_chantier']}:", nom_chantier_edit)
        
        buttons = QDialogButtonBox(QDialogButtonBox.Ok | QDialogButtonBox.Cancel)
        buttons.accepted.connect(dialog.accept)
        buttons.rejected.connect(dialog.reject)
        layout.addRow(buttons)
        
        if dialog.exec_() == QDialog.Accepted:
            try:
                self.cursor.execute('''
                    UPDATE equipements 
                    SET nom_machine=?, numero_machine=?, modele=?, nom_chauffeur=?, 
                        entretien_simple=?, entretien_complet=?, nom_chantier=?
                    WHERE id=?
                ''', (nom_machine_edit.text(), numero_machine_edit.text(), 
                      modele_edit.text(), nom_chauffeur_edit.text(),
                      entretien_simple_edit.text(), entretien_complet_edit.text(),
                      nom_chantier_edit.text(), equip_id))
                self.conn.commit()
                
                self.loadData()
                self.statusBar.showMessage("Équipement modifié avec succès")
                
            except Exception as e:
                QMessageBox.critical(self, "Erreur", f"Erreur lors de la modification: {str(e)}")
                
    def exportToExcel(self):
        try:
            file_path, _ = QFileDialog.getSaveFileName(
                self, "Exporter vers Excel", "", "Fichiers Excel (*.xlsx)"
            )
            
            if file_path:
                self.cursor.execute("SELECT * FROM equipements")
                data = self.cursor.fetchall()
                
                columns = [
                    "ID",
                    self.column_names['nom_machine'],
                    self.column_names['numero_machine'],
                    self.column_names['modele'],
                    self.column_names['nom_chauffeur'],
                    self.column_names['entretien_simple'],
                    self.column_names['entretien_complet'],
                    self.column_names['nom_chantier']
                ]
                
                df = pd.DataFrame(data, columns=columns)
                df.to_excel(file_path, index=False)
                
                self.statusBar.showMessage(f"Données exportées vers {file_path}")
                QMessageBox.information(self, "Succès", "Exportation Excel terminée avec succès!")
                
        except Exception as e:
            QMessageBox.critical(self, "Erreur", f"Erreur lors de l'export Excel: {str(e)}")
            
    def exportToPDF(self):
        try:
            file_path, _ = QFileDialog.getSaveFileName(
                self, "Exporter vers PDF", "", "Fichiers PDF (*.pdf)"
            )
            
            if file_path:
                self.cursor.execute("SELECT * FROM equipements")
                data = self.cursor.fetchall()
                
                c = canvas.Canvas(file_path, pagesize=letter)
                width, height = letter
                
                # En-tête
                c.setFont("Helvetica-Bold", 16)
                c.drawString(100, height - 50, "Rapport des équipements BTP")
                c.setFont("Helvetica", 10)
                c.drawString(100, height - 70, f"Généré le {datetime.now().strftime('%d/%m/%Y %H:%M')}")
                
                # Colonnes
                columns = [
                    "ID",
                    self.column_names['nom_machine'],
                    self.column_names['numero_machine'],
                    self.column_names['modele'],
                    self.column_names['nom_chauffeur'],
                    self.column_names['entretien_simple'],
                    self.column_names['entretien_complet'],
                    self.column_names['nom_chantier']
                ]
                
                y = height - 100
                c.setFont("Helvetica-Bold", 10)
                
                # Dessiner les en-têtes de colonnes
                col_widths = [30, 100, 80, 80, 100, 100, 100, 100]
                x = 30
                
                for i, column in enumerate(columns):
                    c.drawString(x, y, column)
                    x += col_widths[i]
                
                y -= 20
                c.setFont("Helvetica", 8)
                
                # Dessiner les données
                for row in data:
                    if y < 100:
                        c.showPage()
                        y = height - 50
                        c.setFont("Helvetica", 8)
                    
                    x = 30
                    for i, value in enumerate(row):
                        c.drawString(x, y, str(value))
                        x += col_widths[i]
                    
                    y -= 15
                
                c.save()
                self.statusBar.showMessage(f"Données exportées vers {file_path}")
                QMessageBox.information(self, "Succès", "Exportation PDF terminée avec succès!")
                
        except Exception as e:
            QMessageBox.critical(self, "Erreur", f"Erreur lors de l'export PDF: {str(e)}")
            
    def exportToWord(self):
        try:
            file_path, _ = QFileDialog.getSaveFileName(
                self, "Exporter vers Word", "", "Fichiers Word (*.docx)"
            )
            
            if file_path:
                self.cursor.execute("SELECT * FROM equipements")
                data = self.cursor.fetchall()
                
                doc = Document()
                doc.add_heading('Rapport des équipements BTP', 0)
                
                # Tableau
                table = doc.add_table(rows=1, cols=8)
                table.style = 'Table Grid'
                
                # En-têtes
                headers = [
                    "ID",
                    self.column_names['nom_machine'],
                    self.column_names['numero_machine'],
                    self.column_names['modele'],
                    self.column_names['nom_chauffeur'],
                    self.column_names['entretien_simple'],
                    self.column_names['entretien_complet'],
                    self.column_names['nom_chantier']
                ]
                
                hdr_cells = table.rows[0].cells
                for i, header in enumerate(headers):
                    hdr_cells[i].text = header
                
                # Données
                for row_data in data:
                    row_cells = table.add_row().cells
                    for i, cell_value in enumerate(row_data):
                        row_cells[i].text = str(cell_value)
                
                doc.add_paragraph(f"Généré le {datetime.now().strftime('%d/%m/%Y %H:%M')}")
                doc.save(file_path)
                
                self.statusBar.showMessage(f"Données exportées vers {file_path}")
                QMessageBox.information(self, "Succès", "Exportation Word terminée avec succès!")
                
        except Exception as e:
            QMessageBox.critical(self, "Erreur", f"Erreur lors de l'export Word: {str(e)}")
            
    def closeEvent(self, event):
        """Gère la fermeture de l'application"""
        reply = QMessageBox.question(self, "Fermeture", 
                                   "Êtes-vous sûr de vouloir fermer l'application?",
                                   QMessageBox.Yes | QMessageBox.No)
        
        if reply == QMessageBox.Yes:
            self.conn.close()
            event.accept()
        else:
            event.ignore()

if __name__ == "__main__":
    app = QApplication(sys.argv)
    
    # Appliquer une palette de couleurs modernes
    palette = QPalette()
    palette.setColor(QPalette.Window, QColor(240, 240, 240))
    palette.setColor(QPalette.WindowText, QColor(0, 0, 0))
    palette.setColor(QPalette.Base, QColor(255, 255, 255))
    palette.setColor(QPalette.AlternateBase, QColor(240, 240, 240))
    palette.setColor(QPalette.ToolTipBase, QColor(255, 255, 220))
    palette.setColor(QPalette.ToolTipText, QColor(0, 0, 0))
    palette.setColor(QPalette.Text, QColor(0, 0, 0))
    palette.setColor(QPalette.Button, QColor(63, 81, 181))
    palette.setColor(QPalette.ButtonText, QColor(255, 255, 255))
    palette.setColor(QPalette.BrightText, QColor(255, 0, 0))
    palette.setColor(QPalette.Highlight, QColor(63, 81, 181))
    palette.setColor(QPalette.HighlightedText, QColor(255, 255, 255))
    app.setPalette(palette)
    
    window = BTPStockApp()
    window.show()
    sys.exit(app.exec_())