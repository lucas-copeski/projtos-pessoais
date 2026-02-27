import sys
import json
from pathlib import Path
from typing import List, Dict

from PyQt5 import QtCore, QtWidgets
from PyQt5.QtWidgets import (
    QApplication,
    QWidget,
    QVBoxLayout,
    QHBoxLayout,
    QLabel,
    QLineEdit,
    QDoubleSpinBox,
    QPushButton,
    QListWidget,
        QTabWidget,
    QListWidgetItem,
    QInputDialog,
    QMessageBox,
)

import matplotlib
matplotlib.use("Qt5Agg")
from matplotlib.backends.backend_qt5agg import FigureCanvasQTAgg as FigureCanvas
from matplotlib.figure import Figure
import os
import csv
from openpyxl import Workbook

DATA_FILE = Path("data.json")

class FinanceManager(QWidget):
    def __init__(self):
        super().__init__()
        self.setWindowTitle("Gerenciador de Gastos e Renda")
        self.resize(900, 560)

        self.data: List[Dict] = []
        self.load_data()
        self.salary_value: float = 0.0

        # Root layout with top bar (salary) and main content
        root_layout = QVBoxLayout()

        # Top bar: salary display at top-right
        top_bar = QHBoxLayout()
        top_bar.addStretch()
        self.salary_label = QLabel("Salário: R$ 0.00")
        self.salary_label.setStyleSheet("font-weight:600; font-size:14px; color:#0f172a")
        top_bar.addWidget(self.salary_label)
        root_layout.addLayout(top_bar)

        main_layout = QHBoxLayout()

        # Left: form + list
        left = QVBoxLayout()

        form_layout = QHBoxLayout()
        self.name_input = QLineEdit()
        self.name_input.setPlaceholderText("Nome / Categoria (ex: Alimentação)")
        self.value_input = QDoubleSpinBox()
        self.value_input.setMaximum(1_000_000_000)
        self.value_input.setPrefix("R$ ")
        self.value_input.setDecimals(2)

        form_layout.addWidget(self.name_input)
        form_layout.addWidget(self.value_input)

        buttons_layout = QHBoxLayout()
        self.add_income_btn = QPushButton("Adicionar Renda")
        self.add_fixed_salary_btn = QPushButton("Adicionar Salário Fixo")
        self.add_extra_income_btn = QPushButton("Adicionar Renda Extra")
        self.add_expense_btn = QPushButton("Adicionar Gasto")
        self.export_btn = QPushButton("Exportar (CSV/XLSX)")
        self.remove_btn = QPushButton("Remover Selecionado")
        self.clear_btn = QPushButton("Limpar Tudo")

        buttons_layout.addWidget(self.add_fixed_salary_btn)
        buttons_layout.addWidget(self.add_income_btn)
        buttons_layout.addWidget(self.add_extra_income_btn)
        buttons_layout.addWidget(self.add_expense_btn)
        buttons_layout.addWidget(self.export_btn)
        buttons_layout.addWidget(self.remove_btn)
        buttons_layout.addWidget(self.clear_btn)

        # marcar botão de gasto para estilo de perigo
        self.add_expense_btn.setObjectName("danger")

        left.addLayout(form_layout)
        left.addLayout(buttons_layout)

        self.list_widget = QListWidget()
        left.addWidget(QLabel("Entradas"))
        left.addWidget(self.list_widget)

        # Bottom summary
        summary_layout = QHBoxLayout()
        self.income_label = QLabel("Total Renda: R$ 0.00")
        self.expense_label = QLabel("Total Gasto: R$ 0.00")

        summary_layout.addWidget(self.income_label)
        summary_layout.addWidget(self.expense_label)

        left.addLayout(summary_layout)

        # Right: Pie chart
        right = QVBoxLayout()
        right.addWidget(QLabel("Gráfico de Distribuição de Gastos"))
        self.figure = Figure(figsize=(5, 4))
        self.canvas = FigureCanvas(self.figure)
        right.addWidget(self.canvas)

        main_layout.addLayout(left, 2)
        main_layout.addLayout(right, 3)

        # Tabs: resumo (main) and rendas
        tabs = QTabWidget()

        summary_widget = QWidget()
        summary_widget.setLayout(main_layout)
        tabs.addTab(summary_widget, "Resumo")

        # Rendas tab: gráfico e lista de rendas
        incomes_widget = QWidget()
        incomes_layout = QVBoxLayout()
        incomes_layout.addWidget(QLabel("Rendas e Renda Extra"))
        self.income_figure = Figure(figsize=(5, 3))
        self.income_canvas = FigureCanvas(self.income_figure)
        incomes_layout.addWidget(self.income_canvas)
        self.incomes_list = QListWidget()
        incomes_layout.addWidget(self.incomes_list)
        incomes_widget.setLayout(incomes_layout)
        tabs.addTab(incomes_widget, "Rendas")

        root_layout.addWidget(tabs)
        self.setLayout(root_layout)

        # Aplicar estilo moderno simples
        self.setStyleSheet(
            "QWidget{font-family:Segoe UI, Arial; font-size:11pt; background:#f8fafc}"
            "QLabel{color:#0f172a}"
            "QPushButton{background-color:#2563eb;color:white;padding:8px 12px;border-radius:8px}" 
            "QPushButton#danger{background-color:#ef4444}"
            "QListWidget{background:white;border-radius:8px;padding:6px}"
        )

        # Connect
        self.add_income_btn.clicked.connect(lambda: self.add_entry(is_income=True))
        self.add_fixed_salary_btn.clicked.connect(self.add_fixed_salary)
        self.add_extra_income_btn.clicked.connect(self.add_extra_income)
        self.add_expense_btn.clicked.connect(lambda: self.add_entry(is_income=False))
        self.export_btn.clicked.connect(self.export_data)
        self.remove_btn.clicked.connect(self.remove_selected)
        self.clear_btn.clicked.connect(self.clear_all)
        self.list_widget.itemDoubleClicked.connect(self.toggle_sign)

        # perguntar salário agora que a UI existe
        self.ask_salary()

        self.refresh_ui()

    def load_data(self):
        if DATA_FILE.exists():
            try:
                with open(DATA_FILE, "r", encoding="utf-8") as f:
                    self.data = json.load(f)
            except Exception:
                self.data = []
        else:
            self.data = []

    def save_data(self):
        try:
            with open(DATA_FILE, "w", encoding="utf-8") as f:
                json.dump(self.data, f, ensure_ascii=False, indent=2)
        except Exception as e:
            QMessageBox.warning(self, "Erro", f"Não foi possível salvar: {e}")

    def add_fixed_salary(self):
        # Define o salário (mantido apenas no topo, não como entrada)
        value = float(self.value_input.value())
        if value <= 0:
            QMessageBox.information(self, "Atenção", "Informe um valor maior que zero para o salário.")
            return
        self.salary_value = value
        self.value_input.setValue(0)
        self.save_data()
        self.refresh_ui()

    def add_extra_income(self):
        # Adiciona uma entrada com nome "Renda Extra"
        name = "Renda Extra"
        value = float(self.value_input.value())
        if value <= 0:
            QMessageBox.information(self, "Atenção", "Informe um valor maior que zero para a renda extra.")
            return
        entry = {"name": name, "value": value}
        self.data.append(entry)
        self.name_input.clear()
        self.value_input.setValue(0)
        self.save_data()
        self.refresh_ui()

    def ask_salary(self):
        val, ok = QInputDialog.getDouble(self, "Salário", "Informe seu salário mensal:", decimals=2, min=0.0)
        if ok:
            self.salary_value = float(val)
        else:
            self.salary_value = 0.0
        self.refresh_ui()

    def add_entry(self, is_income: bool):
        name = self.name_input.text().strip()
        value = float(self.value_input.value())
        if not name:
            QMessageBox.information(self, "Atenção", "Informe o nome/categoria da entrada.")
            return
        if value <= 0:
            QMessageBox.information(self, "Atenção", "Informe um valor maior que zero.")
            return
        entry = {"name": name, "value": value if is_income else -value}
        self.data.append(entry)
        self.name_input.clear()
        self.value_input.setValue(0)
        self.save_data()
        self.refresh_ui()

    def remove_selected(self):
        item = self.list_widget.currentItem()
        if not item:
            QMessageBox.information(self, "Atenção", "Selecione um item para remover.")
            return
        idx = self.list_widget.row(item)
        del self.data[idx]
        self.save_data()
        self.refresh_ui()

    def clear_all(self):
        ret = QMessageBox.question(self, "Confirmação", "Limpar todos os dados?")
        if ret == QMessageBox.Yes:
            self.data = []
            self.save_data()
            self.refresh_ui()

    def toggle_sign(self, item: QListWidgetItem):
        idx = self.list_widget.row(item)
        self.data[idx]["value"] = -self.data[idx]["value"]
        self.save_data()
        self.refresh_ui()

    def refresh_ui(self):
        self.list_widget.clear()
        total_income = 0.0
        total_expense = 0.0
        for d in self.data:
            val = float(d["value"])
            if val >= 0:
                total_income += val
            else:
                total_expense += -val
            display = f"{d['name']} — {'R$ ' + format(abs(val), '.2f')} ({'Renda' if val>=0 else 'Gasto'})"
            self.list_widget.addItem(display)
        # atualizar totais
        balance = total_income + self.salary_value - total_expense
        self.income_label.setText(f"Total Renda: R$ {total_income:,.2f}")
        self.expense_label.setText(f"Total Gasto: R$ {total_expense:,.2f}")
        self.salary_label.setText(f"Salário: R$ {self.salary_value:,.2f}")

        # atualizar gráficos
        self.update_pie_chart()
        self.update_income_chart()

    def update_pie_chart(self):
        # Show distribution of expenses by name/category
        expenses = {}
        for d in self.data:
            val = float(d["value"])
            if val < 0:
                name = d["name"]
                expenses[name] = expenses.get(name, 0.0) + (-val)

        self.figure.clear()
        ax = self.figure.add_subplot(111)
        if expenses:
            labels = list(expenses.keys())
            sizes = list(expenses.values())
            ax.pie(sizes, labels=labels, autopct="%1.1f%%", startangle=90)
            ax.axis("equal")
        else:
            ax.text(0.5, 0.5, "Sem gastos para mostrar", ha="center", va="center", fontsize=12)
            ax.axis("off")
        self.canvas.draw()

    def update_income_chart(self):
        # Mostrar comparativo: Salário / Renda Extra
        extra_sum = 0.0
        for d in self.data:
            val = float(d["value"])
            if val > 0 and d["name"] == "Renda Extra":
                extra_sum += val
            elif val > 0 and d["name"] != "Salário Fixo" and d["name"] != "Renda Extra":
                # considerar demais entradas de renda como renda extra para fins do gráfico
                extra_sum += val

        incomes = {
            "Salário": float(self.salary_value),
            "Renda Extra": extra_sum,
        }

        # atualizar lista de rendas
        self.incomes_list.clear()
        for k, v in incomes.items():
            self.incomes_list.addItem(f"{k} — R$ {v:,.2f}")

        # desenhar gráfico de barras
        self.income_figure.clear()
        ax = self.income_figure.add_subplot(111)
        labels = list(incomes.keys())
        sizes = list(incomes.values())
        ax.bar(labels, sizes, color=['#10b981', '#f59e0b'])
        ax.set_ylabel('Valor (R$)')
        ax.set_title('Rendas')
        self.income_canvas.draw()

    def export_data(self):
        # Cria pasta de exportação
        out_dir = Path("exports")
        out_dir.mkdir(exist_ok=True)

        # Exportar todas as entradas para CSV
        entries_csv = out_dir / "entries.csv"
        with open(entries_csv, "w", newline='', encoding='utf-8') as f:
            writer = csv.writer(f)
            writer.writerow(["Nome/Descrição", "Valor (R$)", "Tipo"])
            for d in self.data:
                val = float(d["value"])
                tipo = "Renda" if val >= 0 else "Gasto"
                writer.writerow([d["name"], f"{val:.2f}", tipo])

        # Exportar todas as entradas para XLSX
        entries_xlsx = out_dir / "entries.xlsx"
        wb = Workbook()
        ws = wb.active
        ws.append(["Nome/Descrição", "Valor (R$)", "Tipo"])
        for d in self.data:
            val = float(d["value"])
            tipo = "Renda" if val >= 0 else "Gasto"
            ws.append([d["name"], float(f"{val:.2f}"), tipo])
        wb.save(entries_xlsx)

        # Exportar resumo de rendas (salário + renda extra)
        incomes_csv = out_dir / "incomes.csv"
        with open(incomes_csv, "w", newline='', encoding='utf-8') as f:
            writer = csv.writer(f)
            writer.writerow(["Tipo", "Valor (R$)"])
            writer.writerow(["Salário", f"{self.salary_value:.2f}"])
            # calcular soma de renda extra
            extra_sum = 0.0
            for d in self.data:
                val = float(d["value"])
                if val > 0 and d["name"] == "Renda Extra":
                    extra_sum += val
                elif val > 0 and d["name"] != "Salário Fixo" and d["name"] != "Renda Extra":
                    extra_sum += val
            writer.writerow(["Renda Extra", f"{extra_sum:.2f}"])

        incomes_xlsx = out_dir / "incomes.xlsx"
        wb2 = Workbook()
        ws2 = wb2.active
        ws2.append(["Tipo", "Valor (R$)"])
        ws2.append(["Salário", float(f"{self.salary_value:.2f}")])
        ws2.append(["Renda Extra", float(f"{extra_sum:.2f}")])
        wb2.save(incomes_xlsx)

        QMessageBox.information(self, "Exportado", f"Arquivos exportados em: {out_dir.resolve()}")


def main():
    app = QApplication(sys.argv)
    win = FinanceManager()
    win.show()
    sys.exit(app.exec_())

if __name__ == "__main__":
    main()
