from openpyxl import load_workbook
import os, Workbook
import os

BASE_DIR = os.path.dirname(os.path.abspath(__file__))
PLANILHA = os.getenv("DATA_FILE", os.path.join(BASE_DIR, "data", "app_data.xlsx"))
ABA_TEACHERS = "Teachers"

class Teacher:
    def __init__(self, nome: str, salvar=True):
        self._nome = nome
        if salvar:
            self.salvar_excel()

    def salvar_excel(self):
        """Adiciona o teacher na aba Teachers se não existir."""
        wb = self._carregar_workbook()
        ws = self._garantir_aba(wb)

        for row in ws.iter_rows(min_row=2, values_only=True):
            if row[0] and row[0].lower() == self._nome.lower():
                return  # já existe

        ws.append([self._nome])
        wb.save(PLANILHA)

    def deletar_excel(self):
        """Remove o teacher da aba Teachers."""
        wb = self._carregar_workbook()
        ws = self._garantir_aba(wb)

        for i, row in enumerate(ws.iter_rows(min_row=2), start=2):
            if row[0].value and row[0].value.lower() == self._nome.lower():
                ws.delete_rows(i)
                wb.save(PLANILHA)
                return

        raise ValueError(f"Teacher '{self._nome}' não encontrado na planilha.")

    @staticmethod
    def listar() -> list[str]:
        """Retorna lista de nomes de todos os teachers cadastrados."""
        if not os.path.exists(PLANILHA):
            return []
        wb = load_workbook(PLANILHA)
        if ABA_TEACHERS not in wb.sheetnames:
            return []
        ws = wb[ABA_TEACHERS]
        return [row[0] for row in ws.iter_rows(min_row=2, values_only=True) if row[0]]

    @staticmethod
    def _carregar_workbook():
        if not os.path.exists(PLANILHA):
            wb = Workbook()
            ws = wb.active
            ws.title = "Alunos"
            ws.append(["Nome", "Teacher", "Valor", "Início"])
            wb.save(PLANILHA)
        return load_workbook(PLANILHA)

    @staticmethod
    def _garantir_aba(wb):
        if ABA_TEACHERS not in wb.sheetnames:
            ws = wb.create_sheet(ABA_TEACHERS)
            ws.append(["Nome"])
        return wb[ABA_TEACHERS]

    @property
    def nome(self):
        return self._nome

    @nome.setter
    def nome(self, nome):
        self._nome = nome

    def __str__(self):
        return f"Teacher: {self._nome}"

    def __repr__(self):
        return f"Teacher(nome={self._nome!r})"
