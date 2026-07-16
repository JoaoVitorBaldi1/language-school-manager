from teacher import Teacher
from datetime import date
from openpyxl import load_workbook
import os

BASE_DIR = os.path.dirname(os.path.abspath(__file__))
PLANILHA = os.getenv("DATA_FILE", os.path.join(BASE_DIR, "data", "app_data.xlsx"))

class Aluno:    
    def __init__(self, nome: str, teacher: Teacher, inicio: date, valor: float, salvar=True):
        self._nome = nome
        self._teacher = teacher
        self._inicio = inicio
        self._valor = valor

        if salvar:
            self.salvar_excel()

    # ------------------------------------------------------------------ #
    #  Planilha                                                            #
    # ------------------------------------------------------------------ #

    def salvar_excel(self):
        """Adiciona uma nova linha na planilha com os dados do aluno."""
        wb = load_workbook(PLANILHA)
        ws = wb.active

        ws.append([
            self._nome,
            self._teacher.nome,
            self._valor,
            self._inicio,
        ])

        wb.save(PLANILHA)

    def atualizar_excel(self):
        """Localiza a linha do aluno pelo nome e atualiza todos os campos."""
        wb = load_workbook(PLANILHA)
        ws = wb.active

        for row in ws.iter_rows():
            # Coluna A (índice 0) é o nome do aluno
            if row[0].value == self._nome:
                row[0].value = self._nome
                row[1].value = self._teacher.nome
                row[2].value = self._valor
                row[3].value = self._inicio
                wb.save(PLANILHA)
                return

        # Se não encontrou o aluno, avisa — pode ser um nome desatualizado
        raise ValueError(f"Aluno '{self._nome}' não encontrado na planilha.")

    def deletar_excel(self):
        """Remove a linha do aluno da planilha."""
        wb = load_workbook(PLANILHA)
        ws = wb.active

        for i, row in enumerate(ws.iter_rows(), start=1):
            if row[0].value == self._nome:
                ws.delete_rows(i)
                wb.save(PLANILHA)
                return

        raise ValueError(f"Aluno '{self._nome}' não encontrado na planilha.")

    def __str__(self):
        return (
            f"Aluno: {self._nome} | "
            f"Teacher: {self._teacher.nome} | "
            f"Início: {self._inicio} | "
            f"Valor: R$ {self._valor:.2f}"
        )

    def __repr__(self):
        return (
            f"Aluno(nome={self._nome!r}, teacher={self._teacher!r}, "
            f"inicio={self._inicio!r}, valor={self._valor!r})"
        )

    # ------------------------------------------------------------------ #
    #  Propriedades                                                        #
    # ------------------------------------------------------------------ #

    @property
    def nome(self):
        return self._nome

    @nome.setter
    def nome(self, nome):
        self._nome = nome
        self.atualizar_excel()

    @nome.deleter
    def nome(self):
        del self._nome

    @property
    def teacher(self):
        return self._teacher

    @teacher.setter
    def teacher(self, teacher):
        if not isinstance(teacher, Teacher):
            raise TypeError("Teacher tem que ser um objeto Teacher")
        self._teacher = teacher
        self.atualizar_excel()

    @teacher.deleter
    def teacher(self):
        del self._teacher

    @property
    def valor(self):
        return self._valor

    @valor.setter
    def valor(self, valor):
        if valor < 0:
            raise ValueError("O valor da mensalidade não pode ser negativo.")
        self._valor = valor
        self.atualizar_excel()

    @property
    def inicio(self):
        return self._inicio

    @inicio.setter
    def inicio(self, inicio):
        if not isinstance(inicio, date):
            raise TypeError("inicio tem que ser um objeto date.")
        self._inicio = inicio
        self.atualizar_excel()

    # ------------------------------------------------------------------ #
    #  Métodos auxiliares                                                  #
    # ------------------------------------------------------------------ #

    def mudarTeacher(self, novoTeacher: Teacher):
        """Atalho para trocar o teacher"""
        self.teacher = novoTeacher

    def mudarValor(self,valor:float):
        """Atalho para trocar o valor()"""
        self.valor = valor