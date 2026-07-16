from flask import Flask, jsonify, request, send_from_directory
from flask_cors import CORS
from openpyxl import load_workbook, Workbook
from openpyxl.styles import Font, PatternFill, Alignment, Border, Side
from openpyxl.utils import get_column_letter
from datetime import datetime, date
import calendar
import json
import os
import shutil

BASE_DIR = os.path.dirname(os.path.abspath(__file__))
STATIC_DIR = os.path.join(BASE_DIR, "static")
DATA_DIR = os.path.join(BASE_DIR, "data")
PLANILHA = os.getenv("DATA_FILE", os.path.join(DATA_DIR, "app_data.xlsx"))
PLANILHA_EXEMPLO = os.path.join(DATA_DIR, "sample_data.xlsx")

app = Flask(__name__, static_folder=STATIC_DIR)
CORS(app)
ABA_ALUNOS    = "Alunos"
ABA_TEACHERS  = "Teachers"
ABA_EMPRESAS  = "Empresas"

HEADER_BG          = "1F3864"
TEACHER_BG         = "2E75B6"
ROW_COLORS         = ["FFFFFF", "D9E1F2"]
ROW_CANCELADO      = "F5E6E6"
DEFAULT_EMPRESA_BG = "757171"

# Colunas da aba Alunos:
# 1:Nome 2:Início 3:Empresa 4:Teacher 5:Valor 6:Dias 7:Horário
# 8:Duração(min) 9:Aulas/Semana 10:Status 11:Data Cancelamento 12:Tempo Estudo

HEADERS = ["Nome","Início","Empresa","Teacher","Valor","Dias","Horário",
           "Duração (min)","Aulas/Semana","Status","Data Cancelamento","Tempo Estudo"]
WIDTHS  = [22, 12, 16, 20, 10, 30, 14, 14, 13, 10, 18, 20]

# ── Formatação ────────────────────────────────────────────────────────────

def _borda():
    s = Side(style="thin", color="BFBFBF")
    return Border(left=s, right=s, top=s, bottom=s)

def _aplicar_formatacao(ws):
    for ci, (h, w) in enumerate(zip(HEADERS, WIDTHS), 1):
        c = ws.cell(1, ci)
        c.value     = h
        c.font      = Font(name="Arial", bold=True, color="FFFFFF", size=11)
        c.fill      = PatternFill("solid", fgColor=HEADER_BG)
        c.alignment = Alignment(horizontal="center", vertical="center")
        c.border    = _borda()
        ws.column_dimensions[get_column_letter(ci)].width = w
    ws.row_dimensions[1].height = 22

    emp_cores = _ler_cores_empresas()
    for ri in range(2, ws.max_row + 1):
        status = ws.cell(ri, 10).value or "Ativo"
        cancelado = status == "Cancelado"
        bg = ROW_CANCELADO if cancelado else ROW_COLORS[ri % 2]

        for ci in range(1, len(HEADERS) + 1):
            c = ws.cell(ri, ci)
            c.border    = _borda()
            c.font      = Font(name="Arial", size=10, color="999999" if cancelado else "000000")
            c.alignment = Alignment(vertical="center", horizontal="left")
            c.fill      = PatternFill("solid", fgColor=bg)

        # Empresa (col 3)
        c = ws.cell(ri, 3)
        emp = c.value or ""
        if not cancelado:
            if emp and emp in emp_cores:
                bg_e, fg_e = emp_cores[emp]
            elif emp:
                bg_e, fg_e = DEFAULT_EMPRESA_BG, "FFFFFF"
            else:
                bg_e, fg_e = bg, "000000"
            c.fill = PatternFill("solid", fgColor=bg_e)
            c.font = Font(name="Arial", bold=bool(emp), color=fg_e, size=10)
        c.alignment = Alignment(horizontal="center", vertical="center")

        # Teacher (col 4)
        if not cancelado:
            c = ws.cell(ri, 4)
            c.fill = PatternFill("solid", fgColor=TEACHER_BG)
            c.font = Font(name="Arial", bold=True, color="FFFFFF", size=10)
            c.alignment = Alignment(horizontal="center", vertical="center")

        # Valor (col 5)
        c = ws.cell(ri, 5)
        c.alignment     = Alignment(horizontal="right", vertical="center")
        c.font          = Font(name="Arial", bold=True, size=10, color="999999" if cancelado else "000000")
        c.number_format = '#,##0.00'

        # Status (col 10) — badge colorido
        c = ws.cell(ri, 10)
        if cancelado:
            c.fill = PatternFill("solid", fgColor="C00000")
            c.font = Font(name="Arial", bold=True, color="FFFFFF", size=10)
        else:
            c.fill = PatternFill("solid", fgColor="375623")
            c.font = Font(name="Arial", bold=True, color="FFFFFF", size=10)
        c.alignment = Alignment(horizontal="center", vertical="center")

        # Centro
        for ci in (8, 9):
            ws.cell(ri, ci).alignment = Alignment(horizontal="center", vertical="center")
        ws.cell(ri, 11).alignment = Alignment(horizontal="center", vertical="center")

        ws.row_dimensions[ri].height = 18

    ws.freeze_panes = "A2"
    ws.auto_filter.ref = f"A1:L{ws.max_row}"

def _ler_cores_empresas():
    if not os.path.exists(PLANILHA):
        return {}
    try:
        wb = load_workbook(PLANILHA)
        if ABA_EMPRESAS not in wb.sheetnames:
            return {}
        ws = wb[ABA_EMPRESAS]
        return {r[0]: (r[1] or DEFAULT_EMPRESA_BG, r[2] or "FFFFFF")
                for r in ws.iter_rows(min_row=2, values_only=True) if r[0]}
    except:
        return {}

# ── Helpers ───────────────────────────────────────────────────────────────

def _tempo_estudo(inicio_str, cancelamento_str):
    """Calcula tempo estudado em formato legível."""
    try:
        d_inicio = date.fromisoformat(str(inicio_str)[:10])
        d_cancel = date.fromisoformat(str(cancelamento_str)[:10])
        delta    = d_cancel - d_inicio
        meses    = delta.days // 30
        dias     = delta.days % 30
        if meses >= 12:
            anos  = meses // 12
            meses = meses % 12
            return f"{anos}a {meses}m" if meses else f"{anos} ano{'s' if anos>1 else ''}"
        if meses > 0:
            return f"{meses} {'mês' if meses==1 else 'meses'}{f' e {dias}d' if dias else ''}"
        return f"{delta.days} dia{'s' if delta.days!=1 else ''}"
    except:
        return ""

def garantir_planilha():
    os.makedirs(DATA_DIR, exist_ok=True)

    # A base de trabalho não é versionada. No primeiro uso, ela é criada
    # a partir da base fictícia de demonstração.
    if not os.path.exists(PLANILHA) and os.path.exists(PLANILHA_EXEMPLO):
        shutil.copyfile(PLANILHA_EXEMPLO, PLANILHA)

    if not os.path.exists(PLANILHA):
        wb = Workbook()
        ws = wb.active; ws.title = ABA_ALUNOS
        ws.append(HEADERS)
        _aplicar_formatacao(ws)
        wb.create_sheet(ABA_TEACHERS).append(["Nome"])
        wb.create_sheet(ABA_EMPRESAS).append(["Nome","Cor BG","Cor Fonte"])
        wb.save(PLANILHA)
        return
    wb = load_workbook(PLANILHA)
    changed = False
    if ABA_ALUNOS not in wb.sheetnames:
        ws = wb.create_sheet(ABA_ALUNOS, 0)
        ws.append(HEADERS)
        _aplicar_formatacao(ws); changed = True
    if ABA_TEACHERS not in wb.sheetnames:
        wb.create_sheet(ABA_TEACHERS).append(["Nome"]); changed = True
    if ABA_EMPRESAS not in wb.sheetnames:
        wb.create_sheet(ABA_EMPRESAS).append(["Nome","Cor BG","Cor Fonte"]); changed = True
    if changed:
        wb.save(PLANILHA)

def _parse_aluno(row):
    inicio = row[1]
    if isinstance(inicio, datetime): inicio = inicio.date()
    dias_raw = row[5] or "[]"
    try:
        dias = json.loads(dias_raw) if isinstance(dias_raw, str) else []
    except:
        dias = []
    dt_cancel = row[10]
    if isinstance(dt_cancel, datetime): dt_cancel = dt_cancel.date()
    return {
        "nome":              row[0],
        "inicio":            str(inicio) if inicio else "",
        "empresa":           row[2] or "",
        "teacher":           row[3] or "",
        "valor":             row[4] or 0,
        "dias":              dias,
        "horario":           row[6] or "",
        "duracao":           row[7] or 0,
        "aulas_semana":      row[8] or 0,
        "status":            row[9] or "Ativo",
        "data_cancelamento": str(dt_cancel) if dt_cancel else "",
        "tempo_estudo":      row[11] or "",
    }

def ler_alunos():
    garantir_planilha()
    wb = load_workbook(PLANILHA)
    ws = wb[ABA_ALUNOS]
    return [_parse_aluno(row) for row in ws.iter_rows(min_row=2, values_only=True) if row[0]]

def ler_teachers():
    garantir_planilha()
    wb = load_workbook(PLANILHA)
    ws = wb[ABA_TEACHERS]
    return [r[0] for r in ws.iter_rows(min_row=2, values_only=True) if r[0]]

def ler_empresas():
    garantir_planilha()
    wb = load_workbook(PLANILHA)
    ws = wb[ABA_EMPRESAS]
    return [{"nome": r[0], "cor_bg": r[1] or DEFAULT_EMPRESA_BG, "cor_fonte": r[2] or "FFFFFF"}
            for r in ws.iter_rows(min_row=2, values_only=True) if r[0]]

def salvar_e_formatar(wb):
    _aplicar_formatacao(wb[ABA_ALUNOS])
    wb.save(PLANILHA)

# ── Cálculo de horas (apenas alunos ativos) ───────────────────────────────

def calcular_horas_mes(alunos, ano=None, mes=None):
    hoje = date.today()
    ano  = ano or hoje.year
    mes  = mes or hoje.month
    _, dias_no_mes = calendar.monthrange(ano, mes)
    dia_map = {"Segunda":0,"Terça":1,"Quarta":2,"Quinta":3,"Sexta":4,"Sábado":5,"Domingo":6}
    ocorrencias = {i: 0 for i in range(7)}
    for d in range(1, dias_no_mes + 1):
        ocorrencias[date(ano, mes, d).weekday()] += 1

    resultado = {}
    for a in alunos:
        if a.get("status") == "Cancelado":
            continue
        teacher = a["teacher"]
        if not teacher or not a["dias"] or not a["duracao"]:
            continue
        total_min = sum(
            ocorrencias.get(dia_map.get(dia_nome, -1), 0) * int(a["duracao"])
            for dia_nome in a["dias"]
        )
        horas = round(total_min / 60, 1)
        if teacher not in resultado:
            resultado[teacher] = {"teacher": teacher, "horas": 0, "alunos": []}
        resultado[teacher]["horas"] = round(resultado[teacher]["horas"] + horas, 1)
        resultado[teacher]["alunos"].append({
            "nome": a["nome"], "dias": a["dias"],
            "horario": a["horario"], "duracao": a["duracao"], "horas_mes": horas,
        })
    return list(resultado.values())

# ── Frontend ──────────────────────────────────────────────────────────────

@app.route("/")
def index():
    return send_from_directory(app.static_folder, "index.html")

# ── Alunos ────────────────────────────────────────────────────────────────

@app.route("/alunos", methods=["GET"])
def get_alunos():
    return jsonify(ler_alunos())

@app.route("/alunos", methods=["POST"])
def criar_aluno():
    data = request.json
    garantir_planilha()
    if data.get("teacher") and data["teacher"] not in ler_teachers():
        return jsonify({"erro": f"Teacher '{data['teacher']}' não cadastrado."}), 422
    if data.get("empresa") and data["empresa"] not in [e["nome"] for e in ler_empresas()]:
        return jsonify({"erro": f"Empresa '{data['empresa']}' não cadastrada."}), 422
    wb = load_workbook(PLANILHA)
    ws = wb[ABA_ALUNOS]
    for row in ws.iter_rows(min_row=2, values_only=True):
        if row[0] and row[0].lower() == data["nome"].lower():
            return jsonify({"erro": "Já existe um aluno com esse nome."}), 409
    inicio     = datetime.strptime(data["inicio"], "%Y-%m-%d").date() if data.get("inicio") else None
    dias       = json.dumps(data.get("dias", []), ensure_ascii=False)
    aulas_sem  = len(data.get("dias", []))
    ws.append([
        data["nome"], inicio, data.get("empresa",""), data.get("teacher",""),
        float(data.get("valor", 0)), dias, data.get("horario",""),
        int(data.get("duracao", 0)), aulas_sem, "Ativo", None, None
    ])
    salvar_e_formatar(wb)
    return jsonify({"mensagem": "Aluno cadastrado com sucesso!"}), 201

@app.route("/alunos/<nome>", methods=["PUT"])
def atualizar_aluno(nome):
    data = request.json
    garantir_planilha()
    if "teacher" in data and data["teacher"] and data["teacher"] not in ler_teachers():
        return jsonify({"erro": f"Teacher '{data['teacher']}' não cadastrado."}), 422
    if "empresa" in data and data["empresa"] and data["empresa"] not in [e["nome"] for e in ler_empresas()]:
        return jsonify({"erro": f"Empresa '{data['empresa']}' não cadastrada."}), 422
    wb = load_workbook(PLANILHA)
    ws = wb[ABA_ALUNOS]
    for row in ws.iter_rows(min_row=2):
        if row[0].value and row[0].value.lower() == nome.lower():
            if "nome"    in data: row[0].value  = data["nome"]
            if "inicio"  in data and data["inicio"]:
                row[1].value = datetime.strptime(data["inicio"], "%Y-%m-%d").date()
            if "empresa" in data: row[2].value  = data["empresa"]
            if "teacher" in data: row[3].value  = data["teacher"]
            if "valor"   in data: row[4].value  = float(data["valor"])
            if "dias"    in data:
                row[5].value = json.dumps(data["dias"], ensure_ascii=False)
                row[8].value = len(data["dias"])
            if "horario" in data: row[6].value  = data["horario"]
            if "duracao" in data: row[7].value  = int(data["duracao"])
            salvar_e_formatar(wb)
            return jsonify({"mensagem": "Aluno atualizado com sucesso!"})
    return jsonify({"erro": "Aluno não encontrado."}), 404

@app.route("/alunos/<nome>/cancelar", methods=["POST"])
def cancelar_aluno(nome):
    garantir_planilha()
    wb = load_workbook(PLANILHA)
    ws = wb[ABA_ALUNOS]
    hoje = date.today()
    for row in ws.iter_rows(min_row=2):
        if row[0].value and row[0].value.lower() == nome.lower():
            inicio_val = row[1].value
            if isinstance(inicio_val, datetime): inicio_val = inicio_val.date()
            tempo = _tempo_estudo(str(inicio_val), str(hoje)) if inicio_val else ""
            row[9].value  = "Cancelado"
            row[10].value = hoje
            row[11].value = tempo
            salvar_e_formatar(wb)
            return jsonify({"mensagem": f"Aluno cancelado. Tempo de estudo: {tempo}"})
    return jsonify({"erro": "Aluno não encontrado."}), 404

@app.route("/alunos/<nome>/reativar", methods=["POST"])
def reativar_aluno(nome):
    """Reativa o aluno com novos dados (recadastro obrigatório)."""
    data = request.json
    garantir_planilha()
    if data.get("teacher") and data["teacher"] not in ler_teachers():
        return jsonify({"erro": f"Teacher '{data['teacher']}' não cadastrado."}), 422
    if data.get("empresa") and data["empresa"] not in [e["nome"] for e in ler_empresas()]:
        return jsonify({"erro": f"Empresa '{data['empresa']}' não cadastrada."}), 422
    wb = load_workbook(PLANILHA)
    ws = wb[ABA_ALUNOS]
    for row in ws.iter_rows(min_row=2):
        if row[0].value and row[0].value.lower() == nome.lower():
            inicio = datetime.strptime(data["inicio"], "%Y-%m-%d").date() if data.get("inicio") else date.today()
            dias   = json.dumps(data.get("dias", []), ensure_ascii=False)
            row[1].value  = inicio
            row[2].value  = data.get("empresa", row[2].value)
            row[3].value  = data.get("teacher", row[3].value)
            row[4].value  = float(data.get("valor", row[4].value or 0))
            row[5].value  = dias
            row[6].value  = data.get("horario", "")
            row[7].value  = int(data.get("duracao", 0))
            row[8].value  = len(data.get("dias", []))
            row[9].value  = "Ativo"
            row[10].value = None   # limpa data cancelamento
            # tempo_estudo (col 12) permanece — histórico preservado
            salvar_e_formatar(wb)
            return jsonify({"mensagem": "Aluno reativado com sucesso!"})
    return jsonify({"erro": "Aluno não encontrado."}), 404

@app.route("/alunos/<nome>", methods=["DELETE"])
def deletar_aluno(nome):
    garantir_planilha()
    wb = load_workbook(PLANILHA)
    ws = wb[ABA_ALUNOS]
    for i, row in enumerate(ws.iter_rows(min_row=2), start=2):
        if row[0].value and row[0].value.lower() == nome.lower():
            ws.delete_rows(i)
            salvar_e_formatar(wb)
            return jsonify({"mensagem": "Aluno removido com sucesso!"})
    return jsonify({"erro": "Aluno não encontrado."}), 404

# ── Teachers ──────────────────────────────────────────────────────────────

@app.route("/teachers", methods=["GET"])
def get_teachers():
    return jsonify(ler_teachers())

@app.route("/teachers/relatorio", methods=["GET"])
def relatorio_teachers():
    ano = request.args.get("ano", type=int)
    mes = request.args.get("mes", type=int)
    return jsonify(calcular_horas_mes(ler_alunos(), ano, mes))

@app.route("/teachers", methods=["POST"])
def criar_teacher():
    nome = request.json.get("nome", "").strip()
    if not nome: return jsonify({"erro": "Nome obrigatório."}), 400
    garantir_planilha()
    if nome.lower() in [t.lower() for t in ler_teachers()]:
        return jsonify({"erro": "Teacher já cadastrado."}), 409
    wb = load_workbook(PLANILHA)
    wb[ABA_TEACHERS].append([nome])
    wb.save(PLANILHA)
    return jsonify({"mensagem": "Teacher cadastrado com sucesso!"}), 201

@app.route("/teachers/<nome>", methods=["DELETE"])
def deletar_teacher(nome):
    garantir_planilha()
    vinculados = [a["nome"] for a in ler_alunos() if a["teacher"].lower() == nome.lower() and a["status"] == "Ativo"]
    if vinculados:
        return jsonify({"erro": f"Alunos ativos vinculados: {', '.join(vinculados)}."}), 409
    wb = load_workbook(PLANILHA)
    ws = wb[ABA_TEACHERS]
    for i, row in enumerate(ws.iter_rows(min_row=2), start=2):
        if row[0].value and row[0].value.lower() == nome.lower():
            ws.delete_rows(i)
            wb.save(PLANILHA)
            return jsonify({"mensagem": "Teacher removido com sucesso!"})
    return jsonify({"erro": "Teacher não encontrado."}), 404

# ── Empresas ──────────────────────────────────────────────────────────────

@app.route("/empresas", methods=["GET"])
def get_empresas():
    emps   = ler_empresas()
    alunos = ler_alunos()
    for e in emps:
        e["alunos"] = [a for a in alunos if a["empresa"] == e["nome"] and a["status"] == "Ativo"]
        e["total"]  = len(e["alunos"])
    return jsonify(emps)

@app.route("/empresas", methods=["POST"])
def criar_empresa():
    data = request.json
    nome = data.get("nome","").strip()
    if not nome: return jsonify({"erro": "Nome obrigatório."}), 400
    garantir_planilha()
    if nome.lower() in [e["nome"].lower() for e in ler_empresas()]:
        return jsonify({"erro": "Empresa já cadastrada."}), 409
    cor_bg    = data.get("cor_bg", DEFAULT_EMPRESA_BG).lstrip("#")
    cor_fonte = data.get("cor_fonte","FFFFFF").lstrip("#")
    wb = load_workbook(PLANILHA)
    wb[ABA_EMPRESAS].append([nome, cor_bg, cor_fonte])
    wb.save(PLANILHA)
    return jsonify({"mensagem": "Empresa cadastrada com sucesso!"}), 201

@app.route("/empresas/<nome>", methods=["DELETE"])
def deletar_empresa(nome):
    garantir_planilha()
    vinculados = [a["nome"] for a in ler_alunos() if a["empresa"].lower() == nome.lower() and a["status"] == "Ativo"]
    if vinculados:
        return jsonify({"erro": f"Não é possível remover. {len(vinculados)} aluno(s) ativo(s) vinculado(s)."}), 409
    wb = load_workbook(PLANILHA)
    ws = wb[ABA_EMPRESAS]
    for i, row in enumerate(ws.iter_rows(min_row=2), start=2):
        if row[0].value and row[0].value.lower() == nome.lower():
            ws.delete_rows(i)
            wb.save(PLANILHA)
            return jsonify({"mensagem": "Empresa removida com sucesso!"})
    return jsonify({"erro": "Empresa não encontrada."}), 404

if __name__ == "__main__":
    garantir_planilha()
    app.run(debug=True, port=5000)
