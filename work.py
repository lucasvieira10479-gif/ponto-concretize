import calendar
import io
from collections import defaultdict
from datetime import date, datetime, time

import openpyxl
from PIL import Image
from pydantic import BaseModel, Field
from google import genai
from google.genai import types
from openpyxl.styles import Alignment, Border, Font, PatternFill, Side
import streamlit as st

# ==========================================
# CONFIGURAÇÃO DA PÁGINA
# ==========================================
st.set_page_config(page_title="Gerador de Ponto - Concretize", page_icon="⏱️", layout="centered")
# ==========================================
# CONTROLE DE ACESSO
# ==========================================
if "autenticado" not in st.session_state:
    st.session_state["autenticado"] = False

if not st.session_state["autenticado"]:
    st.title("🔒 Acesso Restrito")
    codigo = st.text_input("Digite seu código de acesso:", type="password")
    if st.button("Entrar"):
        codigos_validos = st.secrets.get("CODIGOS_ACESSO", [])
        if codigo in codigos_validos:
            st.session_state["autenticado"] = True
            st.rerun()
        else:
            st.error("Código de acesso inválido.")
    st.stop()

# ==========================================
# ESTRUTURA DE DADOS PARA O PONTO MANUAL
# ==========================================
class RegistroDia(BaseModel):
    dia: int = Field(description="Número do dia do mês (1 a 31)")
    manha_entrada: str = Field(default="", description="Horário de entrada da manhã (HH:MM) ou vazio")
    manha_saida: str = Field(default="", description="Horário de saída da manhã (HH:MM) ou vazio")
    tarde_entrada: str = Field(default="", description="Horário de entrada da tarde (HH:MM) ou vazio")
    tarde_saida: str = Field(default="", description="Horário de saída da tarde (HH:MM) ou vazio")
    observacao: str = Field(default="", description="Motivo ou status caso não haja batida (ex: Domingo, Feriado, Sábado, Falta, Banco de Horas, Atestado)")

# Barra lateral para configurações rápidas (útil se vender para outras empresas depois)
with st.sidebar:
    st.header("Configurações")
    empresa = st.text_input("Nome da Empresa", value="CONCRETIZE")
    funcao_padrao = st.text_input("Função Padrão", value="PROJETISTA")
    cidade_assinatura = st.text_input("Cidade (Assinatura)", value="Ibiá")

class CartaoPonto(BaseModel):
    funcionario: str = Field(description="Nome do empregado escrito no cartão")
    funcao: str = Field(default="", description="Função ou cargo escrito no cartão (ex: Pedreiro, Servente)")
    mes_ano: str = Field(description="Mês e ano do cartão (ex: Novembro/2026)")
    registros: list[RegistroDia] = Field(description="Lista com todos os dias lidos nas imagens, em ordem crescente")

# ==========================================
# FUNÇÕES DE CÁLCULO E FORMATAÇÃO
# ==========================================
FERIADOS_FIXOS = {
    (1, 1), (21, 4), (1, 5), (7, 9), (12, 10),
    (2, 11), (15, 11), (20, 11), (25, 12),
}

MESES_PT = {
    1: "janeiro", 2: "fevereiro", 3: "março", 4: "abril",
    5: "maio", 6: "junho", 7: "julho", 8: "agosto",
    9: "setembro", 10: "outubro", 11: "novembro", 12: "dezembro"
}

DIAS_SEMANA_PT = {
    0: "Segunda-feira", 1: "Terça-feira", 2: "Quarta-feira",
    3: "Quinta-feira", 4: "Sexta-feira", 5: "Sábado", 6: "Domingo"
}

def minutos(hora_str: str) -> int:
    h, m = map(int, hora_str.split(":"))
    return h * 60 + m

def para_time(hora_str):
    if not hora_str:
        return None
    h, m = map(int, hora_str.split(":"))
    return time(h, m)

def alocar_batidas(batidas):
    batidas = sorted(batidas)
    if len(batidas) == 6:
        return [para_time(b) for b in batidas]

    e1 = s1 = e2 = ida_cafe = volta_cafe = s2 = None

    manha = [b for b in batidas if minutos(b) < minutos("10:30")]
    almoco = [b for b in batidas if minutos("10:30") <= minutos(b) < minutos("14:30")]
    tarde = [b for b in batidas if minutos(b) >= minutos("14:30")]

    if manha:
        e1 = manha[0]

    if len(almoco) >= 2:
        s1, e2 = almoco[0], almoco[1]
    elif len(almoco) == 1:
        if minutos(almoco[0]) < minutos("12:15"):
            s1 = almoco[0]
        else:
            e2 = almoco[0]

    if len(tarde) >= 3:
        ida_cafe, volta_cafe, s2 = tarde[0], tarde[1], tarde[-1]
    elif len(tarde) == 2:
        if (minutos(tarde[1]) - minutos(tarde[0])) <= 35:
            ida_cafe, volta_cafe = tarde[0], tarde[1]
        else:
            ida_cafe, s2 = tarde[0], tarde[1]
    elif len(tarde) == 1:
        s2 = tarde[0]

    return [para_time(x) for x in (e1, s1, e2, ida_cafe, volta_cafe, s2)]

def quinto_dia_util_proximo_mes(ano: int, mes: int) -> date:
    ano_seg, mes_seg = (ano + 1, 1) if mes == 12 else (ano, mes + 1)
    uteis = 0
    dia = 1
    while True:
        dt = date(ano_seg, mes_seg, dia)
        if dt.weekday() < 5 and (dt.day, dt.month) not in FERIADOS_FIXOS:
            uteis += 1
            if uteis == 5:
                return dt
        dia += 1

def gerar_excel(conteudo_texto: str, nome_empresa: str, funcao: str, cidade: str) -> tuple[io.BytesIO, str]:
    dados = defaultdict(lambda: defaultdict(list))
    datas_encontradas = []

    for linha in conteudo_texto.splitlines()[1:]:
        linha = linha.strip()
        if not linha:
            continue
        partes = linha.split("\t")
        if len(partes) < 4:
            continue

        nome = partes[1].strip()
        data_str, hora_str = partes[3].strip().split()
        dt = datetime.strptime(data_str, "%Y-%m-%d").date()
        datas_encontradas.append(dt)
        dados[nome][dt].append(hora_str[:5])

    if not datas_encontradas:
        raise ValueError("Nenhuma batida válida encontrada no arquivo.")

    ano_ref, mes_ref = datas_encontradas[0].year, datas_encontradas[0].month
    _, num_dias_mes = calendar.monthrange(ano_ref, mes_ref)
    data_assinatura = quinto_dia_util_proximo_mes(ano_ref, mes_ref)

    dias_uteis = sabados = dom_feriados = 0
    for d in range(1, num_dias_mes + 1):
        dt = date(ano_ref, mes_ref, d)
        if (dt.day, dt.month) in FERIADOS_FIXOS or dt.weekday() == 6:
            dom_feriados += 1
        elif dt.weekday() == 5:
            sabados += 1
        else:
            dias_uteis += 1

    wb = openpyxl.Workbook()
    wb.remove(wb.active)

    fonte_titulo = Font(name="Calibri", size=14, bold=True, color="FFFFFF")
    fonte_sub = Font(name="Calibri", size=11, bold=True)
    fonte_cab = Font(name="Calibri", size=10, bold=True, color="FFFFFF")
    fonte_padrao = Font(name="Calibri", size=10)
    fonte_negrito = Font(name="Calibri", size=10, bold=True)

    fill_azul = PatternFill(start_color="1F4E78", end_color="1F4E78", fill_type="solid")
    fill_amarelo = PatternFill(start_color="FFF2CC", end_color="FFF2CC", fill_type="solid")

    borda_fina = Side(border_style="thin", color="BFBFBF")
    borda = Border(left=borda_fina, right=borda_fina, top=borda_fina, bottom=borda_fina)
    centro = Alignment(horizontal="center", vertical="center")
    esquerda = Alignment(horizontal="left", vertical="center")

    colunas = [
        "Data", "Dia da semana", "Entrada¹", "Saída¹",
        "Entrada²", "Ida café", "Volta café", "Saída²",
        "Total de horas trabalhadas", "Jornada de trabalho"
    ]

    for nome, batidas_por_dia in dados.items():
        ws = wb.create_sheet(title=nome[:31])

        ws.merge_cells("B1:K1")
        ws["B1"] = f"HORAS TRABALHADAS - {nome_empresa.upper()}"
        ws["B1"].font = fonte_titulo
        ws["B1"].fill = fill_azul
        ws["B1"].alignment = centro

        ws["B2"] = f"Mês - {MESES_PT[mes_ref].capitalize()}"
        ws["B2"].font = fonte_sub

        ws["L1"], ws["M1"] = "EMPREGADO:", nome.upper()
        ws["L1"].font, ws["M1"].font = fonte_negrito, fonte_negrito

        ws["L2"], ws["M2"] = "FUNÇÃO:", funcao.upper()
        ws["L2"].font, ws["M2"].font = fonte_negrito, fonte_negrito

        for col_idx, titulo in enumerate(colunas, start=2):
            c = ws.cell(row=3, column=col_idx, value=titulo)
            c.font = fonte_cab
            c.fill = fill_azul
            c.alignment = Alignment(horizontal="center", vertical="center", wrap_text=True)
            c.border = borda
        ws.row_dimensions[3].height = 28

        ws["L3"] = "SALÁRIO:"
        ws["L3"].font = fonte_negrito

        ws["L6"], ws["M6"] = "DIAS ÚTEIS:", dias_uteis
        ws["L7"], ws["M7"] = "SÁBADO:", sabados
        ws["L8"], ws["M8"] = "DOM/FERIADOS:", dom_feriados
        for r in (6, 7, 8):
            ws.cell(r, 12).font = fonte_negrito
            ws.cell(r, 13).alignment = centro

        ws["L9"], ws["M9"] = "ENTRADA", "SAÍDA"
        ws["L9"].font, ws["M9"].font = fonte_negrito, fonte_negrito
        ws["L9"].alignment, ws["M9"].alignment = centro, centro

        ws["L10"], ws["M10"] = time(7, 0), time(17, 0)
        ws["L10"].number_format, ws["M10"].number_format = "hh:mm", "hh:mm"
        ws["L10"].alignment, ws["M10"].alignment = centro, centro

        ws["L12"] = "OBSERVAÇÕES:"
        ws["L12"].font = fonte_negrito

        ultima_linha = 3 + num_dias_mes
        for dia in range(1, num_dias_mes + 1):
            row = 3 + dia
            dt = date(ano_ref, mes_ref, dia)
            eh_fds_ou_feriado = (dt.weekday() >= 5) or ((dt.day, dt.month) in FERIADOS_FIXOS)

            e1, s1, e2, ida_cafe, volta_cafe, s2 = alocar_batidas(batidas_por_dia.get(dt, []))

            ws.cell(row, 2, dt).number_format = "dd/mm/yyyy"
            ws.cell(row, 3, DIAS_SEMANA_PT[dt.weekday()])
            ws.cell(row, 4, e1).number_format = "hh:mm"
            ws.cell(row, 5, s1).number_format = "hh:mm"
            ws.cell(row, 6, e2).number_format = "hh:mm"
            ws.cell(row, 7, ida_cafe).number_format = "hh:mm"
            ws.cell(row, 8, volta_cafe).number_format = "hh:mm"
            ws.cell(row, 9, s2).number_format = "hh:mm"

            formula_total = (
                f'=IF(AND(D{row}<>"",E{row}<>""),E{row}-D{row},0)'
                f'+IF(AND(F{row}<>"",I{row}<>""),I{row}-F{row},0)'
                f'-IF(AND(G{row}<>"",H{row}<>""),IF((H{row}-G{row})>TIME(0,20,0),(H{row}-G{row})-TIME(0,15,0),0),0)'
            )
            ws.cell(row, 10, formula_total).number_format = "[h]:mm"

            if eh_fds_ou_feriado:
                jornada = None
            elif dt.weekday() == 4:
                jornada = time(8, 0)
            else:
                jornada = time(9, 0)
            ws.cell(row, 11, jornada).number_format = "hh:mm"

            for col_idx in range(2, 12):
                cel = ws.cell(row, col_idx)
                cel.font = fonte_padrao
                cel.border = borda
                cel.alignment = esquerda if col_idx == 3 else centro
                if eh_fds_ou_feriado:
                    cel.fill = fill_amarelo

        ws["L28"] = f"{cidade}, {data_assinatura.day:02d} de {MESES_PT[data_assinatura.month]} de {data_assinatura.year}."
        ws["L28"].font = fonte_padrao
        ws["L30"] = "Assinatura do colaborador: ______________________________________"
        ws["L30"].font = fonte_padrao

        row_rodape = ultima_linha + 2
        ws.cell(row_rodape, 2, "Amarelo = Feriado ou finais de Semana").fill = fill_amarelo
        ws.cell(row_rodape, 2).font = fonte_padrao

        ws.cell(row_rodape, 9, "Total trabalhado").font = fonte_negrito
        c_tot = ws.cell(row_rodape, 10, f"=SUM(J4:J{ultima_linha})")
        c_tot.font = fonte_negrito
        c_tot.number_format = "[h]:mm"
        c_tot.alignment = centro

        ws.cell(row_rodape + 1, 9, "Banco de horas").font = fonte_negrito
        c_bh = ws.cell(row_rodape + 1, 10, time(0, 0))
        c_bh.number_format = "[h]:mm"
        c_bh.alignment = centro

        larguras = {
            "A": 3, "B": 12, "C": 15, "D": 10, "E": 10, "F": 10,
            "G": 10, "H": 10, "I": 10, "J": 18, "K": 16,
            "L": 16, "M": 22
        }
        for col_letra, larg in larguras.items():
            ws.column_dimensions[col_letra].width = larg

        ws.freeze_panes = "B4"

    # Salva na memória (BytesIO) em vez de salvar no disco
    buffer = io.BytesIO()
    wb.save(buffer)
    buffer.seek(0)
    nome_arquivo = f"HORAS_TRABALHADAS_{MESES_PT[mes_ref].upper()}_{ano_ref}.xlsx"
    return buffer, nome_arquivo
def interpretar_mes_ano(mes_ano_str: str) -> tuple[int, int]:
    texto = (mes_ano_str or "").lower()
    ano = datetime.now().year
    for parte in texto.replace("/", " ").replace("-", " ").split():
        if parte.isdigit() and len(parte) == 4:
            ano = int(parte)
            break

    mes = datetime.now().month
    for num, nome_mes in MESES_PT.items():
        if nome_mes in texto:
            mes = num
            break
    else:
        for parte in texto.replace("/", " ").replace("-", " ").split():
            if parte.isdigit() and 1 <= int(parte) <= 12:
                mes = int(parte)
                break
    return ano, mes

def para_time_seguro(hora_str):
    if not hora_str or ":" not in str(hora_str):
        return None
    try:
        h, m = map(int, str(hora_str).strip().split(":")[:2])
        return time(h, m)
    except Exception:
        return None

def gerar_excel_manual(dados: dict, registros_editados: list, nome_empresa: str, funcao_padrao: str, cidade: str) -> tuple[io.BytesIO, str]:
    nome = (dados.get("funcionario") or "FUNCIONARIO").strip()
    funcao = (dados.get("funcao") or funcao_padrao).strip()
    ano_ref, mes_ref = interpretar_mes_ano(dados.get("mes_ano", ""))

    _, num_dias_mes = calendar.monthrange(ano_ref, mes_ref)
    data_assinatura = quinto_dia_util_proximo_mes(ano_ref, mes_ref)

    dias_uteis = sabados = dom_feriados = 0
    for d in range(1, num_dias_mes + 1):
        dt = date(ano_ref, mes_ref, d)
        if (dt.day, dt.month) in FERIADOS_FIXOS or dt.weekday() == 6:
            dom_feriados += 1
        elif dt.weekday() == 5:
            sabados += 1
        else:
            dias_uteis += 1

    registros_por_dia = {}
    for reg in registros_editados:
        try:
            d_int = int(reg.get("dia", 0))
            if 1 <= d_int <= 31:
                registros_por_dia[d_int] = reg
        except Exception:
            continue

    wb = openpyxl.Workbook()
    ws = wb.active
    ws.title = nome[:31]

    fonte_titulo = Font(name="Calibri", size=14, bold=True, color="FFFFFF")
    fonte_sub = Font(name="Calibri", size=11, bold=True)
    fonte_cab = Font(name="Calibri", size=10, bold=True, color="FFFFFF")
    fonte_padrao = Font(name="Calibri", size=10)
    fonte_negrito = Font(name="Calibri", size=10, bold=True)

    fill_azul = PatternFill(start_color="1F4E78", end_color="1F4E78", fill_type="solid")
    fill_amarelo = PatternFill(start_color="FFF2CC", end_color="FFF2CC", fill_type="solid")

    borda_fina = Side(border_style="thin", color="BFBFBF")
    borda = Border(left=borda_fina, right=borda_fina, top=borda_fina, bottom=borda_fina)
    centro = Alignment(horizontal="center", vertical="center")
    esquerda = Alignment(horizontal="left", vertical="center")

    colunas = [
        "Data", "Dia da semana", "Entrada¹", "Saída¹",
        "Entrada²", "Ida café", "Volta café", "Saída²",
        "Total de horas trabalhadas", "Jornada de trabalho"
    ]

    ws.merge_cells("B1:K1")
    ws["B1"] = f"HORAS TRABALHADAS - {nome_empresa.upper()}"
    ws["B1"].font = fonte_titulo
    ws["B1"].fill = fill_azul
    ws["B1"].alignment = centro

    ws["B2"] = f"Mês - {MESES_PT[mes_ref].capitalize()}"
    ws["B2"].font = fonte_sub

    ws["L1"], ws["M1"] = "EMPREGADO:", nome.upper()
    ws["L1"].font, ws["M1"].font = fonte_negrito, fonte_negrito

    ws["L2"], ws["M2"] = "FUNÇÃO:", funcao.upper()
    ws["L2"].font, ws["M2"].font = fonte_negrito, fonte_negrito

    for col_idx, titulo in enumerate(colunas, start=2):
        c = ws.cell(row=3, column=col_idx, value=titulo)
        c.font = fonte_cab
        c.fill = fill_azul
        c.alignment = Alignment(horizontal="center", vertical="center", wrap_text=True)
        c.border = borda
    ws.row_dimensions[3].height = 28

    ws["L3"] = "SALÁRIO:"
    ws["L3"].font = fonte_negrito

    ws["L6"], ws["M6"] = "DIAS ÚTEIS:", dias_uteis
    ws["L7"], ws["M7"] = "SÁBADO:", sabados
    ws["L8"], ws["M8"] = "DOM/FERIADOS:", dom_feriados
    for r in (6, 7, 8):
        ws.cell(r, 12).font = fonte_negrito
        ws.cell(r, 13).alignment = centro

    ws["L9"], ws["M9"] = "ENTRADA", "SAÍDA"
    ws["L9"].font, ws["M9"].font = fonte_negrito, fonte_negrito
    ws["L9"].alignment, ws["M9"].alignment = centro, centro

    ws["L10"], ws["M10"] = time(7, 0), time(17, 0)
    ws["L10"].number_format, ws["M10"].number_format = "hh:mm", "hh:mm"
    ws["L10"].alignment, ws["M10"].alignment = centro, centro

    ws["L12"] = "OBSERVAÇÕES:"
    ws["L12"].font = fonte_negrito

    observacoes_lista = []
    ultima_linha = 3 + num_dias_mes
    for dia in range(1, num_dias_mes + 1):
        row = 3 + dia
        dt = date(ano_ref, mes_ref, dia)
        eh_fds_ou_feriado = (dt.weekday() >= 5) or ((dt.day, dt.month) in FERIADOS_FIXOS)

        reg = registros_por_dia.get(dia, {})
        e1 = para_time_seguro(reg.get("manha_entrada", ""))
        s1 = para_time_seguro(reg.get("manha_saida", ""))
        e2 = para_time_seguro(reg.get("tarde_entrada", ""))
        s2 = para_time_seguro(reg.get("tarde_saida", ""))
        obs = (reg.get("observacao") or "").strip()
        if obs and not eh_fds_ou_feriado:
            observacoes_lista.append(f"Dia {dia:02d}: {obs}")

        ws.cell(row, 2, dt).number_format = "dd/mm/yyyy"
        ws.cell(row, 3, DIAS_SEMANA_PT[dt.weekday()])
        ws.cell(row, 4, e1).number_format = "hh:mm"
        ws.cell(row, 5, s1).number_format = "hh:mm"
        ws.cell(row, 6, e2).number_format = "hh:mm"
        ws.cell(row, 7, None).number_format = "hh:mm"
        ws.cell(row, 8, None).number_format = "hh:mm"
        ws.cell(row, 9, s2).number_format = "hh:mm"

        formula_total = (
            f'=IF(AND(D{row}<>"",E{row}<>""),E{row}-D{row},0)'
            f'+IF(AND(F{row}<>"",I{row}<>""),I{row}-F{row},0)'
            f'-IF(AND(G{row}<>"",H{row}<>""),IF((H{row}-G{row})>TIME(0,20,0),(H{row}-G{row})-TIME(0,15,0),0),0)'
        )
        ws.cell(row, 10, formula_total).number_format = "[h]:mm"

        if eh_fds_ou_feriado:
            jornada = None
        elif dt.weekday() == 4:
            jornada = time(8, 0)
        else:
            jornada = time(9, 0)
        ws.cell(row, 11, jornada).number_format = "hh:mm"

        for col_idx in range(2, 12):
            cel = ws.cell(row, col_idx)
            cel.font = fonte_padrao
            cel.border = borda
            cel.alignment = esquerda if col_idx == 3 else centro
            if eh_fds_ou_feriado:
                cel.fill = fill_amarelo

    for idx, texto_obs in enumerate(observacoes_lista[:14]):
        ws.cell(13 + idx, 12, texto_obs).font = fonte_padrao

    ws["L28"] = f"{cidade}, {data_assinatura.day:02d} de {MESES_PT[data_assinatura.month]} de {data_assinatura.year}."
    ws["L28"].font = fonte_padrao
    ws["L30"] = "Assinatura do colaborador: ______________________________________"
    ws["L30"].font = fonte_padrao

    row_rodape = ultima_linha + 2
    ws.cell(row_rodape, 2, "Amarelo = Feriado ou finais de Semana").fill = fill_amarelo
    ws.cell(row_rodape, 2).font = fonte_padrao

    ws.cell(row_rodape, 9, "Total trabalhado").font = fonte_negrito
    c_tot = ws.cell(row_rodape, 10, f"=SUM(J4:J{ultima_linha})")
    c_tot.font = fonte_negrito
    c_tot.number_format = "[h]:mm"
    c_tot.alignment = centro

    ws.cell(row_rodape + 1, 9, "Banco de horas").font = fonte_negrito
    c_bh = ws.cell(row_rodape + 1, 10, time(0, 0))
    c_bh.number_format = "[h]:mm"
    c_bh.alignment = centro

    larguras = {
        "A": 3, "B": 12, "C": 15, "D": 10, "E": 10, "F": 10,
        "G": 10, "H": 10, "I": 10, "J": 18, "K": 16,
        "L": 16, "M": 22
    }
    for col_letra, larg in larguras.items():
        ws.column_dimensions[col_letra].width = larg

    ws.freeze_panes = "B4"

    buffer = io.BytesIO()
    wb.save(buffer)
    buffer.seek(0)
    nome_arquivo = f"ponto_{nome.replace(' ', '_')}_{MESES_PT[mes_ref].upper()}_{ano_ref}.xlsx"
    return buffer, nome_arquivo

# ==========================================
# INTERFACE PRINCIPAL (DUAS ABAS)
# ==========================================
st.title("⏱️ Conversor de Ponto - Concretize")

aba_txt, aba_foto = st.tabs(["📄 Arquivo do Relógio (.txt)", "📸 Foto do Ponto Manual"])

# ------------------------------------------
# ABA 1: ARQUIVO DO RELÓGIO (.TXT)
# ------------------------------------------
with aba_txt:
    st.write("Suba o arquivo `.txt` extraído do relógio de ponto para gerar a planilha formatada no padrão da empresa.")
    arquivo_upado = st.file_uploader("Selecione o arquivo .txt do ponto eletrônico", type=["txt"])

    if arquivo_upado is not None:
        try:
            conteudo = arquivo_upado.read().decode("utf-8", errors="replace")
            excel_bytes, nome_saida = gerar_excel(conteudo, empresa, funcao_padrao, cidade_assinatura)

            st.success("✅ Planilha gerada com sucesso!")
            st.download_button(
                label="📥 Baixar Planilha Pronta (.xlsx)",
                data=excel_bytes,
                file_name=nome_saida,
                mime="application/vnd.openxmlformats-officedocument.spreadsheetml.sheet"
            )
        except Exception as e:
            st.error(f"Erro ao processar o arquivo: {e}")

# ------------------------------------------
# ABA 2: FOTO DO PONTO MANUAL (IA)
# ------------------------------------------
with aba_foto:
    st.subheader("Leitura de Cartão de Ponto Manual")
    fotos = st.file_uploader(
        "Envie 1 ou 2 fotos do cartão (frente e verso)",
        type=["jpg", "jpeg", "png"],
        accept_multiple_files=True
    )

    if fotos:
        if len(fotos) > 2:
            st.warning("Envie no máximo 2 fotos por funcionário (1ª e 2ª quinzena).")
        else:
            if st.button("🔍 Ler horários com IA"):
                with st.spinner("Lendo cartão de ponto..."):
                    try:
                        imagens_pil = [Image.open(f) for f in fotos]
                        client = genai.Client(api_key=st.secrets["GEMINI_API_KEY"])

                        prompt = """
                        Analise as imagens deste cartão de ponto manual (frente e/ou verso).
                        Extraia o nome do funcionário, a função, o mês/ano e os registros de todos os dias (1 a 31).
                        Regras importantes:
1. Formate os horários sempre como HH:MM (ex: 07:02, 11:04, 12:01, 17:00).
2. Se o dia tiver uma palavra ou motivo escrito nas colunas (como Domingo, Feriado, Sábado, Falta, Banco de Horas, Atestado), deixe os horários vazios e coloque o texto exatamente no campo 'observacao'.
3. IGNORE completamente as colunas 'EXTRA' e 'Horas Extras' (onde costumam anotar nomes de obras como Casa Branca, Heloísa, CB, H). Não extraia nada dessas colunas.
                        """

                        resposta = client.models.generate_content(
                            model="gemini-3.5-flash-lite",
                            contents=[prompt, *imagens_pil],
                            config=types.GenerateContentConfig(
                                temperature=0.0,
                                response_mime_type="application/json",
                                response_schema=CartaoPonto,
                            ),
                        )
                        st.session_state["dados_cartao"] = resposta.parsed.model_dump()
                    except Exception as e:
                        st.error(f"Erro ao comunicar com a IA. Tente novamente em alguns segundos. Detalhe: {e}")

    if "dados_cartao" in st.session_state:
        dados = st.session_state["dados_cartao"]
        st.success(f"**Funcionário:** {dados['funcionario']} | **Função:** {dados.get('funcao', '')} | **Período:** {dados['mes_ano']}")
        st.caption("Confira os horários abaixo. Se a IA leu algum número errado, clique na célula para corrigir:")

        registros_editados = st.data_editor(
            dados["registros"],
            use_container_width=True,
            num_rows="dynamic",
            column_config={
                "dia": "Dia",
                "manha_entrada": "Manhã Ent.",
                "manha_saida": "Manhã Saída",
                "tarde_entrada": "Tarde Ent.",
                "tarde_saida": "Tarde Saída",
                "observacao": "Observação / Motivo",
            }
        )

        buffer, nome_arquivo = gerar_excel_manual(
            dados, registros_editados, empresa, funcao_padrao, cidade_assinatura
        )
        st.download_button(
            label="📥 Baixar Planilha Formatada (.xlsx)",
            data=buffer,
            file_name=nome_arquivo,
            mime="application/vnd.openxmlformats-officedocument.spreadsheetml.sheet"
        )