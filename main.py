import sys
import datetime
from PySide6.QtWidgets import (QApplication, QMainWindow, QWidget, QVBoxLayout, 
                             QPushButton, QLabel, QLineEdit, QFormLayout, 
                             QMessageBox, QDialog, QHBoxLayout)
from PySide6.QtCore import Qt, QUrl
from PySide6.QtGui import QDesktopServices
import pathlib
import calcular_invoice

class InvoiceDialog(QDialog):
    def __init__(self, parent=None):
        super().__init__(parent)
        self.setWindowTitle("Calcular Invoice - Empresa Tools")
        self.setMinimumWidth(400)
        
        layout = QVBoxLayout(self)
        
        # Form Layout for inputs
        form_layout = QFormLayout()
        
        config = calcular_invoice.load_config()
        valor_hora_padrao = config.get("valor_hora_padrao", 88.89)
        mes_padrao = (datetime.datetime.today().replace(day=1) - datetime.timedelta(days=1)).strftime("%Y%m")
        
        self.month_input = QLineEdit()
        self.month_input.setPlaceholderText(mes_padrao)
        self.month_input.setText(mes_padrao)
        
        self.rate_input = QLineEdit()
        self.rate_input.setPlaceholderText(str(valor_hora_padrao))
        self.rate_input.setText(str(valor_hora_padrao))
        
        form_layout.addRow("Mês (YYYYMM):", self.month_input)
        form_layout.addRow("Valor da Hora:", self.rate_input)
        
        layout.addLayout(form_layout)
        
        # Status Label
        self.status_label = QLabel("Aguardando início...")
        self.status_label.setStyleSheet("color: gray;")
        self.status_label.setWordWrap(True)
        layout.addWidget(self.status_label)
        
        # Buttons
        btn_layout = QHBoxLayout()
        self.run_btn = QPushButton("Processar")
        self.run_btn.clicked.connect(self.run_process)
        self.run_btn.setStyleSheet("padding: 10px; font-weight: bold;")
        
        btn_layout.addWidget(self.run_btn)
        layout.addLayout(btn_layout)

    def update_status(self, msg):
        self.status_label.setText(msg)
        # Force UI update
        QApplication.processEvents()

    def run_process(self):
        month = self.month_input.text().strip()
        rate_str = self.rate_input.text().strip().replace(',', '.')
        
        try:
            rate = float(rate_str)
        except ValueError:
            QMessageBox.critical(self, "Erro", "Valor da hora inválido.")
            return

        self.run_btn.setEnabled(False)
        self.update_status("Iniciando processamento...")
        
        success, message = calcular_invoice.process_invoice(month, rate, self.update_status)
        
        if success:
            self.update_status("Concluído com sucesso.")
            # Construct the result path (must match calcular_invoice logic)
            res_path = pathlib.Path(f"timesheet/{month}/resultado/resultado.xlsx").absolute()
            
            res = QMessageBox.question(self, "Sucesso", 
                                     f"{message}\n\nDeseja abrir o arquivo agora?",
                                     QMessageBox.Yes | QMessageBox.No)
            
            if res == QMessageBox.Yes:
                QDesktopServices.openUrl(QUrl.fromLocalFile(str(res_path)))
        else:
            if "Arquivos não encontrados" in message:
                QMessageBox.warning(self, "Arquivos Faltando", message)
                self.update_status("Aguardando arquivos...")
            else:
                QMessageBox.critical(self, "Erro", message)
                self.update_status("Erro no processamento.")
        
        self.run_btn.setEnabled(True)

class MainWindow(QMainWindow):
    def __init__(self):
        super().__init__()
        self.setWindowTitle("Empresa Tools")
        self.resize(400, 300)
        
        central_widget = QWidget()
        self.setCentralWidget(central_widget)
        
        layout = QVBoxLayout(central_widget)
        layout.setAlignment(Qt.AlignmentFlag.AlignCenter)
        
        title_label = QLabel("Menu de Aplicações")
        title_label.setStyleSheet("font-size: 20px; font-weight: bold; margin-bottom: 20px;")
        layout.addWidget(title_label)
        
        # Buttons for each application
        self.btn_invoice = QPushButton("Calcular Invoice (Timesheet)")
        self.btn_invoice.setMinimumHeight(50)
        self.btn_invoice.clicked.connect(self.open_invoice_tool)
        layout.addWidget(self.btn_invoice)
        
        # Placeholder for future buttons
        # btn_future = QPushButton("2. Outra Ferramenta (Em breve)")
        # btn_future.setEnabled(False)
        # layout.addWidget(btn_future)
        
        layout.addStretch()
        
        footer = QLabel("v2.0 - Empresa Tools GUI by Guilherme Viana Freire")
        footer.setStyleSheet("color: gray; font-size: 10px;")
        layout.addWidget(footer, alignment=Qt.AlignmentFlag.AlignHCenter)

    def open_invoice_tool(self):
        dialog = InvoiceDialog(self)
        dialog.exec()

def main():
    app = QApplication(sys.argv)
    window = MainWindow()
    window.show()
    sys.exit(app.exec())

if __name__ == "__main__":
    main()
