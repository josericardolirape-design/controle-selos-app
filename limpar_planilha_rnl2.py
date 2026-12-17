"""Padroniza e analisa a planilha RNL2, gerando planejamento e simulacoes."""

import argparse
import re
import sys
import unicodedata
from datetime import date, datetime
from pathlib import Path

try:
    import openpyxl
    from openpyxl.styles import Alignment, Font, PatternFill
    from openpyxl.utils import get_column_letter
    from openpyxl.worksheet.properties import PageSetupProperties
except ImportError:
    print("Dependencia ausente: instale openpyxl com 'python -m pip install openpyxl'.", file=sys.stderr)
    raise SystemExit(1)


ROTULOS = (
    "LOTE", "SETOR", "POLIGONAL", "COMUNIDADE", "SELO", "CONSTRUTORA",
    "STATUS", "DATA", "INICIO", "FIM", "CONCLUSAO", "PRAZO",
)


def normalizar_rotulo(valor):
    if valor is None:
        return ""
    texto = str(valor).strip().upper()
    return unicodedata.normalize("NFKD", texto).encode("ASCII", "ignore").decode("ascii")


def normalizar_chave(valor):
    return re.sub(r"[^A-Z0-9]+", " ", normalizar_rotulo(valor)).strip()


def parse_data(valor):
    if isinstance(valor, datetime):
        return valor.date()
    if isinstance(valor, date):
        return valor
    if valor is None:
        return None
    texto = str(valor).strip()
    for formato in ("%Y-%m-%d", "%d/%m/%Y", "%d/%m/%y", "%d-%m-%Y"):
        try:
            return datetime.strptime(texto[:10], formato).date()
        except ValueError:
            continue
    return None


def parse_valor(valor):
    """Converte valores numericos; celulas vazias ou invalidas equivalem a zero."""
    if valor is None or (isinstance(valor, str) and not valor.strip()):
        return 0.0
    if isinstance(valor, (int, float)):
        return float(valor)
    texto = str(valor).strip().replace(" ", "")
    if "," in texto:
        texto = texto.replace(".", "").replace(",", ".")
    try:
        return float(texto)
    except ValueError:
        return 0.0


def numero_aba(nome):
    encontrado = re.search(r"(?:LOTE|SETOR)\s*(\d+)", normalizar_rotulo(nome))
    return int(encontrado.group(1)) if encontrado else 999


def eh_aba_rnl2(nome):
    texto = normalizar_rotulo(nome)
    return bool(re.match(r"^(?:(?:RNL2|R2)\s*)?(?:LOTE|SETOR)\s*[1-6]$", texto))


def detectar_linha_rotulos(ws, max_scan=20):
    melhor_linha, melhor_pontos = 1, 0
    for linha in range(1, min(max_scan, ws.max_row) + 1):
        pontos = sum(
            1
            for celula in ws[linha]
            if (texto := normalizar_rotulo(celula.value))
            and len(texto) <= 60
            and any(rotulo in texto for rotulo in ROTULOS)
        )
        if pontos > melhor_pontos:
            melhor_linha, melhor_pontos = linha, pontos
    return melhor_linha


def mapear_colunas_lote(ws, linha_rotulos):
    colunas = {
        "poligonal": None,
        "construtora": None,
        "comunidade": None,
        "selo": None,
        "data_inicio": None,
        "data_fim": None,
        "status": None,
    }
    for coluna in range(1, ws.max_column + 1):
        texto = normalizar_rotulo(ws.cell(linha_rotulos, coluna).value)
        if not texto:
            continue
        if colunas["poligonal"] is None and texto.startswith("POLIGONAL"):
            colunas["poligonal"] = coluna
        elif colunas["construtora"] is None and texto.startswith("CONSTRUTORA"):
            colunas["construtora"] = coluna
        elif colunas["comunidade"] is None and texto.startswith("COMUNIDADE"):
            colunas["comunidade"] = coluna
        elif colunas["selo"] is None and texto.startswith("SELO"):
            colunas["selo"] = coluna
        elif colunas["data_inicio"] is None and (
            texto.startswith("DATA DE INICIO") or texto in ("INICIO", "DATA INICIO")
        ):
            colunas["data_inicio"] = coluna
        elif colunas["data_fim"] is None and (
            texto.startswith("DATA DE FIM")
            or texto.startswith("DATA DE CONCLUSAO")
            or texto in ("FIM", "DATA FIM")
        ):
            colunas["data_fim"] = coluna
        elif colunas["status"] is None and texto.startswith("STATUS") and "CADASTR" not in texto:
            colunas["status"] = coluna
    if colunas["poligonal"] is None:
        colunas["poligonal"] = 5
    return colunas


def estilizar_cabecalho(ws, linha, max_coluna, cor="065F46"):
    preenchimento = PatternFill(start_color=cor, end_color=cor, fill_type="solid")
    fonte = Font(name="Calibri", size=10, bold=True, color="FFFFFF")
    alinhamento = Alignment(horizontal="center", vertical="center", wrap_text=True)
    for coluna in range(1, max_coluna + 1):
        celula = ws.cell(linha, coluna)
        celula.fill = preenchimento
        celula.font = fonte
        celula.alignment = alinhamento


def centralizar_colunas(ws):
    alinhamento = Alignment(horizontal="center", vertical="center", wrap_text=True)
    for linha in ws.iter_rows():
        for celula in linha:
            celula.alignment = alinhamento


def configurar_impressao(ws, intervalo):
    ws.auto_filter.ref = intervalo
    ws.page_setup.orientation = "landscape"
    ws.page_setup.paperSize = ws.PAPERSIZE_A4
    ws.page_setup.fitToWidth = 1
    ws.page_setup.fitToHeight = 0
    ws.sheet_properties.pageSetUpPr = PageSetupProperties(fitToPage=True)


def nome_aba_unico(wb, nome):
    base = re.sub(r"[\\/?*\[\]:]", "", nome).strip()[:31] or "ABA"
    candidato = base
    indice = 2
    while candidato in wb.sheetnames:
        sufixo = f" ({indice})"
        candidato = f"{base[:31 - len(sufixo)]}{sufixo}"
        indice += 1
    return candidato


def ler_efetivo(wb):
    nome_aba = next((nome for nome in wb.sheetnames if "EFETIVO" in normalizar_rotulo(nome)), None)
    registros, datas = [], []
    if not nome_aba:
        return registros, datas

    ws = wb[nome_aba]
    linha = detectar_linha_rotulos(ws)
    for coluna in range(1, ws.max_column + 1):
        data_coluna = parse_data(ws.cell(linha, coluna).value)
        if data_coluna:
            datas.append((coluna, data_coluna))

    primeira_data = min((coluna for coluna, _ in datas), default=ws.max_column + 1)
    col_poligonal = col_comunidade = col_equipe = None
    for coluna in range(1, primeira_data):
        rotulo = normalizar_rotulo(ws.cell(linha, coluna).value)
        if col_poligonal is None and any(chave in rotulo for chave in ("POLIGONAL", "LOTE", "SETOR")):
            col_poligonal = coluna
        elif col_comunidade is None and "COMUNIDADE" in rotulo:
            col_comunidade = coluna
        elif col_equipe is None and any(chave in rotulo for chave in ("EQUIPE", "FUNCAO")):
            col_equipe = coluna

    col_poligonal = col_poligonal or 1
    col_comunidade = col_comunidade or (2 if primeira_data > 2 else col_poligonal)
    col_equipe = col_equipe or (3 if primeira_data > 3 else None)

    for linha_dados in range(linha + 1, ws.max_row + 1):
        poligonal = str(ws.cell(linha_dados, col_poligonal).value or "").strip()
        comunidade = str(ws.cell(linha_dados, col_comunidade).value or "").strip()
        equipe = str(ws.cell(linha_dados, col_equipe).value or "").strip() if col_equipe else ""
        if not (poligonal or comunidade or equipe):
            continue
        if "TOTAL" in normalizar_rotulo(f"{poligonal} {comunidade} {equipe}"):
            continue

        valores = {}
        for coluna, data_coluna in datas:
            valores[data_coluna] = max(0, int(round(parse_valor(ws.cell(linha_dados, coluna).value))))
        positivos = [valor for valor in valores.values() if valor > 0]
        registros.append({
            "poligonal": poligonal or "Não informada",
            "comunidade": comunidade or poligonal or "Não informada",
            "equipe": equipe or "Equipe não informada",
            "valores": valores,
            "media": round(sum(positivos) / len(positivos), 1) if positivos else 0.0,
            "pico": max(valores.values(), default=0),
        })
    return registros, datas


def classificar_status(status):
    texto = normalizar_rotulo(status)
    if any(chave in texto for chave in ("CONCLUID", "FINALIZ", "ENTREG")):
        return "concluido"
    if any(chave in texto for chave in ("EXECU", "ANDAMENT")):
        return "execucao"
    return "pendente"


def processar(caminho_entrada, caminho_saida=None):
    entrada = Path(caminho_entrada)
    if not entrada.is_file():
        raise FileNotFoundError(f"Arquivo de entrada não encontrado: {entrada}")
    if not caminho_saida:
        caminho_saida = entrada.with_name(f"{entrada.stem}_ANALISE_RNL2.xlsx")
    saida = Path(caminho_saida)

    print(f"Lendo {entrada.name}...")
    wb_origem = openpyxl.load_workbook(entrada, data_only=True)
    wb_saida = openpyxl.Workbook()
    wb_saida.remove(wb_saida.active)

    abas_lote = sorted(
        (numero_aba(nome), nome)
        for nome in wb_origem.sheetnames
        if eh_aba_rnl2(nome)
    )
    if not abas_lote:
        raise ValueError("Nenhuma aba de lote/setor RNL2 (1 a 6) foi encontrada.")

    itens_lotes = []
    for numero, nome_origem in abas_lote:
        ws_origem = wb_origem[nome_origem]
        linha_rotulos = detectar_linha_rotulos(ws_origem)
        colunas = mapear_colunas_lote(ws_origem, linha_rotulos)
        nome_saida = nome_aba_unico(wb_saida, f"RNL2 LOTE {numero}")
        ws_saida = wb_saida.create_sheet(nome_saida)
        ws_saida.append([
            "POLIGONAL", "CONSTRUTORA", "COMUNIDADE", "SELO",
            "DATA DE INÍCIO", "DATA DE FIM", "PRAZO", "STATUS",
        ])

        linha_saida = 2
        for linha_origem in range(linha_rotulos + 1, ws_origem.max_row + 1):
            def valor_campo(chave):
                coluna = colunas[chave]
                return ws_origem.cell(linha_origem, coluna).value if coluna else None

            poligonal = str(valor_campo("poligonal") or "").strip()
            construtora = str(valor_campo("construtora") or "").strip()
            comunidade = str(valor_campo("comunidade") or "").strip()
            selo = str(valor_campo("selo") or "").strip()
            if not any((poligonal, construtora, comunidade, selo)):
                continue
            if "TOTAL" in normalizar_rotulo(f"{poligonal} {construtora} {comunidade}"):
                continue

            inicio = parse_data(valor_campo("data_inicio"))
            fim = parse_data(valor_campo("data_fim"))
            status = str(valor_campo("status") or "EM EXECUÇÃO").strip()
            poligonal = poligonal.replace("#REF!", "").strip() or "Não informada"
            construtora = construtora.replace("#REF!", "").strip() or "NÃO INFORMADA"
            comunidade = comunidade.replace("#REF!", "").strip() or "Não informada"
            selo = selo.replace("#REF!", "").strip() or "-"
            status = status.replace("#REF!", "").strip() or "EM EXECUÇÃO"

            ws_saida.cell(linha_saida, 1, poligonal)
            ws_saida.cell(linha_saida, 2, construtora)
            ws_saida.cell(linha_saida, 3, comunidade)
            ws_saida.cell(linha_saida, 4, selo)
            if inicio:
                ws_saida.cell(linha_saida, 5, inicio).number_format = "dd/mm/yyyy"
            if fim:
                ws_saida.cell(linha_saida, 6, fim).number_format = "dd/mm/yyyy"
            ws_saida.cell(
                linha_saida, 7,
                f'=IF(AND(ISNUMBER(E{linha_saida}),ISNUMBER(F{linha_saida})),F{linha_saida}-E{linha_saida},"")',
            )
            ws_saida.cell(linha_saida, 8, status)
            item = {
                "poligonal": poligonal,
                "construtora": construtora,
                "comunidade": comunidade,
                "selo": selo,
                "inicio": inicio,
                "fim": fim,
                "status": status,
            }
            itens_lotes.append(item)
            linha_saida += 1

        for coluna, largura in enumerate((22, 20, 36, 16, 16, 16, 12, 22), start=1):
            ws_saida.column_dimensions[get_column_letter(coluna)].width = largura
        centralizar_colunas(ws_saida)
        estilizar_cabecalho(ws_saida, 1, 8)
        ws_saida.freeze_panes = "A2"
        configurar_impressao(ws_saida, f"A1:H{max(1, linha_saida - 1)}")

    efetivo_registros, datas_efetivo = ler_efetivo(wb_origem)
    ws_efetivo = wb_saida.create_sheet(nome_aba_unico(wb_saida, "Efetivo"))
    numero_datas = len(datas_efetivo)
    ultima_coluna_ef = get_column_letter(6 + numero_datas)
    linha_inicio_ef = 3
    linha_fim_ef = linha_inicio_ef + max(0, len(efetivo_registros) - 1)
    ws_efetivo.cell(1, 1, "TOTAL GERAL EFETIVO")
    ws_efetivo.cell(1, 3, f"{len(efetivo_registros)} frentes")
    ws_efetivo.cell(1, 4, f"=SUM(D{linha_inicio_ef}:D{linha_fim_ef})")
    ws_efetivo.cell(1, 5, f"=ROUND(SUM(E{linha_inicio_ef}:E{linha_fim_ef}),1)")
    ws_efetivo.cell(1, 6, f"=SUM(F{linha_inicio_ef}:F{linha_fim_ef})")
    cabecalhos_ef = [
        "POLIGONAL", "COMUNIDADE / FRENTE", "EQUIPE / FUNÇÃO",
        "DIAS ATIVOS", "MÉDIA DIÁRIA", "PICO EFETIVO",
    ]
    for coluna, cabecalho in enumerate(cabecalhos_ef, start=1):
        ws_efetivo.cell(2, coluna, cabecalho)

    hoje = date.today()
    for indice, (_, data_coluna) in enumerate(datas_efetivo):
        coluna_saida = 7 + indice
        ws_efetivo.cell(1, coluna_saida, f"=SUM({get_column_letter(coluna_saida)}{linha_inicio_ef}:{get_column_letter(coluna_saida)}{linha_fim_ef})")
        cabecalho = ws_efetivo.cell(2, coluna_saida, data_coluna)
        cabecalho.number_format = "dd/mm"
        ws_efetivo.column_dimensions[get_column_letter(coluna_saida)].width = 9
        if data_coluna.weekday() >= 5 or data_coluna < hoje:
            ws_efetivo.column_dimensions[get_column_letter(coluna_saida)].hidden = True

    for indice, registro in enumerate(efetivo_registros):
        linha = linha_inicio_ef + indice
        ws_efetivo.cell(linha, 1, registro["poligonal"])
        ws_efetivo.cell(linha, 2, registro["comunidade"])
        ws_efetivo.cell(linha, 3, registro["equipe"])
        faixa = f"G{linha}:{ultima_coluna_ef}{linha}" if numero_datas else "G{0}:G{0}".format(linha)
        ws_efetivo.cell(linha, 4, f'=COUNTIF({faixa},">0")')
        ws_efetivo.cell(linha, 5, f'=IFERROR(ROUND(AVERAGEIF({faixa},">0"),1),0)')
        ws_efetivo.cell(linha, 6, f"=MAX({faixa})")
        for indice_data, (_, data_coluna) in enumerate(datas_efetivo):
            ws_efetivo.cell(linha, 7 + indice_data, registro["valores"].get(data_coluna, 0))
    for coluna, largura in enumerate((22, 32, 26, 13, 14, 14), start=1):
        ws_efetivo.column_dimensions[get_column_letter(coluna)].width = largura
    centralizar_colunas(ws_efetivo)
    estilizar_cabecalho(ws_efetivo, 2, 6 + numero_datas, "92400E")
    ws_efetivo.freeze_panes = "D3"
    configurar_impressao(ws_efetivo, f"A2:{ultima_coluna_ef}{max(2, linha_fim_ef)}")

    por_construtora = {}
    for item in itens_lotes:
        por_construtora.setdefault(item["construtora"], []).append(item)
    preenchimento_entrada = PatternFill(start_color="FEF3C7", end_color="FEF3C7", fill_type="solid")
    preenchimento_formula = PatternFill(start_color="E0F2FE", end_color="E0F2FE", fill_type="solid")
    simulacoes = []

    for construtora, itens in sorted(por_construtora.items(), key=lambda par: (-len(par[1]), par[0])):
        nome_base = re.sub(r"[\\/?*\[\]:]", "", construtora).strip() or "SEM NOME"
        nome_plan = nome_aba_unico(wb_saida, f"PLAN - {nome_base}")
        nome_sim = nome_aba_unico(wb_saida, f"SIM - {nome_base}")
        referencia_sim = "'" + nome_sim.replace("'", "''") + "'"
        ws_plan = wb_saida.create_sheet(nome_plan)
        ws_sim = wb_saida.create_sheet(nome_sim)
        ws_plan.cell(1, 1, f"PLANEJAMENTO — CONSTRUTORA {construtora}")
        ws_plan.cell(1, 1).font = Font(name="Calibri", size=12, bold=True, color="1E3A8A")

        grupos = {}
        for item in itens:
            grupos.setdefault((item["poligonal"], item["comunidade"]), []).append(item)
        inicio_dados = 5
        fim_dados = inicio_dados + max(0, len(grupos) - 1)
        inicio_sim = 10
        ws_plan.cell(2, 1, "Prazo Médio (Dias):")
        ws_plan.cell(2, 2, f"=IFERROR(ROUND(AVERAGE(F{inicio_dados}:F{fim_dados}),1),0)")
        ws_plan.cell(2, 3, "Total de Selos:")
        ws_plan.cell(2, 4, f"=SUM(C{inicio_dados}:C{fim_dados})")
        ws_plan.cell(2, 5, "Efetivo Médio Atual:")
        ws_plan.cell(2, 6, f"=ROUND(SUM(I{inicio_dados}:I{fim_dados}),1)")
        ws_plan.cell(2, 7, "Efetivo Ideal Total:")
        ws_plan.cell(2, 8, f"=SUM(K{inicio_dados}:K{fim_dados})")
        ws_plan.cell(2, 9, "Prazo Base p/ Selo:")
        ws_plan.cell(2, 10, f"={referencia_sim}!$B$5")
        cabecalhos_plan = [
            "POLIGONAL", "COMUNIDADE", "QTD SELOS", "DATA DE INÍCIO", "DATA DE FIM",
            "PRAZO (DIAS)", "DIAS RESTANTES", "STATUS PREDOMINANTE",
            "EFETIVO MÉDIO", "PICO EFETIVO", "EFETIVO IDEAL", "SELOS / EFETIVO",
            "DIAGNÓSTICO PLANEJAMENTO", "DATA FINALIZAÇÃO (EFETIVO ENVIADO)",
        ]
        for coluna, cabecalho in enumerate(cabecalhos_plan, start=1):
            ws_plan.cell(4, coluna, cabecalho)

        linhas_sim = []
        for indice, ((poligonal, comunidade), grupo) in enumerate(grupos.items()):
            linha = inicio_dados + indice
            linha_sim = inicio_sim + indice
            inicios = [item["inicio"] for item in grupo if item["inicio"]]
            fins = [item["fim"] for item in grupo if item["fim"]]
            inicio = min(inicios) if inicios else None
            fim = max(fins) if fins else None
            status_contagem = {}
            for item in grupo:
                categoria = classificar_status(item["status"])
                status_contagem[categoria] = status_contagem.get(categoria, 0) + 1
            categoria_predominante = max(status_contagem, key=status_contagem.get)
            status_predominante = {
                "concluido": "CONCLUÍDO",
                "execucao": "EM EXECUÇÃO",
                "pendente": "PENDENTE",
            }[categoria_predominante]

            chave_poligonal = normalizar_chave(poligonal)
            chave_comunidade = normalizar_chave(comunidade)
            correspondencias = [
                registro for registro in efetivo_registros
                if normalizar_chave(registro["poligonal"]) == chave_poligonal
                and (
                    not chave_comunidade
                    or normalizar_chave(registro["comunidade"]) == chave_comunidade
                    or normalizar_chave(registro["comunidade"]) == chave_poligonal
                )
            ]
            efetivo_medio = round(sum(registro["media"] for registro in correspondencias), 1)
            pico_efetivo = sum(registro["pico"] for registro in correspondencias)
            ws_plan.cell(linha, 1, poligonal)
            ws_plan.cell(linha, 2, comunidade)
            ws_plan.cell(linha, 3, len(grupo))
            if inicio:
                ws_plan.cell(linha, 4, inicio).number_format = "dd/mm/yyyy"
            if fim:
                ws_plan.cell(linha, 5, fim).number_format = "dd/mm/yyyy"
            ws_plan.cell(linha, 6, f'=IF(AND(ISNUMBER(D{linha}),ISNUMBER(E{linha})),E{linha}-D{linha},"")')
            ws_plan.cell(linha, 7, f'=IF(ISNUMBER(E{linha}),E{linha}-TODAY(),"")')
            ws_plan.cell(linha, 8, status_predominante)
            ws_plan.cell(linha, 9, efetivo_medio)
            ws_plan.cell(linha, 10, pico_efetivo)
            ws_plan.cell(linha, 11, f'=ROUNDUP(({referencia_sim}!G{linha_sim}*20)/MAX(1,$B$2*(5/7)),0)')
            ws_plan.cell(linha, 12, f'=IF(I{linha}>0,ROUND(C{linha}/I{linha},1),0)')
            ws_plan.cell(linha, 13, f'=IF({referencia_sim}!G{linha_sim}<=0,"Capacidade Adequada",IF(I{linha}=0,"Alocar Efetivo",IF(I{linha}<K{linha},"Reforçar Efetivo",IF(G{linha}<0,"Prazo Crítico","Capacidade Adequada"))))')
            finalizacao = ws_plan.cell(linha, 14, f'=IF({referencia_sim}!G{linha_sim}<=0,"Concluída",IF(I{linha}>0,TODAY()+ROUNDUP(({referencia_sim}!G{linha_sim}*{referencia_sim}!$B$5)/I{linha},0),"Sem Efetivo"))')
            finalizacao.number_format = "dd/mm/yyyy"
            contagens = {"concluido": 0, "execucao": 0, "pendente": 0}
            for item in grupo:
                contagens[classificar_status(item["status"])] += 1
            linhas_sim.append((poligonal, comunidade, len(grupo), contagens["concluido"], contagens["execucao"], contagens["pendente"]))

        for coluna, largura in enumerate((24, 34, 13, 16, 16, 14, 16, 22, 15, 14, 15, 16, 28, 32), start=1):
            ws_plan.column_dimensions[get_column_letter(coluna)].width = largura
        centralizar_colunas(ws_plan)
        estilizar_cabecalho(ws_plan, 4, 14, "1E3A8A")
        ws_plan.freeze_panes = "A5"
        configurar_impressao(ws_plan, f"A4:N{max(4, inicio_dados + len(grupos) - 1)}")
        simulacoes.append((construtora, ws_sim, linhas_sim))

    for construtora, ws_sim, linhas_sim in simulacoes:
        ws_sim.cell(1, 1, f"SIMULAÇÃO DE SALDO E FRENTES — CONSTRUTORA {construtora}")
        ws_sim.cell(1, 1).font = Font(name="Calibri", size=12, bold=True, color="0E7490")
        ws_sim.cell(2, 1, "Ajuste os parâmetros amarelos. Células numéricas vazias da origem são consideradas zero.")
        inicio_sim = 10
        fim_sim = inicio_sim + max(0, len(linhas_sim) - 1)
        ws_sim.cell(4, 1, "Efetivo Total Disponível (Pessoas):")
        ws_sim.cell(4, 2, 15).fill = preenchimento_entrada
        ws_sim.cell(4, 4, "Saldo Total a Executar (Selos Eq.):")
        ws_sim.cell(4, 5, f"=ROUND(SUM(G{inicio_sim}:G{fim_sim}),1)").fill = preenchimento_formula
        ws_sim.cell(5, 1, "Prazo de Execução por Selo (Dias):")
        ws_sim.cell(5, 2, 5).fill = preenchimento_entrada
        ws_sim.cell(5, 4, "Efetivo Médio por Frente Ativa:")
        ws_sim.cell(5, 5, "=ROUND(B4/MAX(1,B6),1)").fill = preenchimento_formula
        ws_sim.cell(6, 1, "Áreas Simultâneas (Frentes Abertas):")
        ws_sim.cell(6, 2, 2).fill = preenchimento_entrada
        ws_sim.cell(6, 4, "Prazo Total da Carteira (Dias):")
        ws_sim.cell(6, 5, f"=IFERROR(MAX(J{inicio_sim}:J{fim_sim})-TODAY(),0)").fill = preenchimento_formula
        ws_sim.cell(7, 1, '% Executado nos "Em Execução":')
        ws_sim.cell(7, 2, 0.5).fill = preenchimento_entrada
        ws_sim.cell(7, 2).number_format = "0%"
        ws_sim.cell(7, 4, "Data Possível Finalização Geral:")
        ws_sim.cell(7, 5, f"=IFERROR(MAX(J{inicio_sim}:J{fim_sim}),TODAY())").fill = preenchimento_formula
        ws_sim.cell(7, 5).number_format = "dd/mm/yyyy"

        cabecalhos_sim = [
            "POLIGONAL", "COMUNIDADE / ÁREA", "TOTAL SELOS", "CONCLUÍDOS (DESC.)",
            "EM EXECUÇÃO", "A INICIAR / PEND.", "SALDO A EXECUTAR (EQ.)",
            "TEMPO DA ÁREA (DIAS)", "INÍCIO NA FILA", "DATA POSSÍVEL FINALIZAÇÃO",
        ]
        for coluna, cabecalho in enumerate(cabecalhos_sim, start=1):
            ws_sim.cell(9, coluna, cabecalho)
        for indice, (poligonal, comunidade, total, concluidos, execucao, pendentes) in enumerate(linhas_sim):
            linha = inicio_sim + indice
            ws_sim.cell(linha, 1, poligonal)
            ws_sim.cell(linha, 2, comunidade)
            for coluna, valor in ((3, total), (4, concluidos), (5, execucao), (6, pendentes)):
                ws_sim.cell(linha, coluna, valor)
            ws_sim.cell(linha, 7, f"=ROUND(F{linha}+(E{linha}*(1-$B$7)),1)")
            ws_sim.cell(linha, 8, f"=IF(G{linha}<=0,0,ROUNDUP((G{linha}*$B$5)/MAX(1,$B$4/MAX(1,$B$6)),0))")
            if indice == 0:
                formula_inicio = f'=IF(G{linha}<=0,"Concluída",TODAY())'
            else:
                formula_inicio = (
                    f'=IF(G{linha}<=0,"Concluída",IF(COUNTIF($G${inicio_sim}:G{linha - 1},">0")<$B$6,'
                    f'TODAY(),SMALL($J${inicio_sim}:J{linha - 1},'
                    f'COUNTIF($G${inicio_sim}:G{linha - 1},">0")-$B$6+1)))'
                )
            ws_sim.cell(linha, 9, formula_inicio).number_format = "dd/mm/yyyy"
            ws_sim.cell(linha, 10, f'=IF(G{linha}<=0,"Concluída",I{linha}+H{linha})').number_format = "dd/mm/yyyy"
        for coluna, largura in enumerate((24, 34, 13, 22, 16, 18, 24, 22, 18, 28), start=1):
            ws_sim.column_dimensions[get_column_letter(coluna)].width = largura
        centralizar_colunas(ws_sim)
        estilizar_cabecalho(ws_sim, 9, 10, "0E7490")
        ws_sim.freeze_panes = "A10"
        configurar_impressao(ws_sim, f"A9:J{max(9, fim_sim)}")

    ws_guia = wb_saida.create_sheet(nome_aba_unico(wb_saida, "RESUMO - GUIA SIMULAÇÃO"))
    ws_guia.cell(1, 1, "RNL2 — GUIA DO MODELO DE PLANEJAMENTO E SIMULAÇÃO")
    ws_guia.cell(1, 1).font = Font(name="Calibri", size=12, bold=True, color="312E81")
    ws_guia.cell(2, 1, "A coluna POLIGONAL reúne os identificadores de lote/setor; valores numéricos vazios são tratados como zero.")
    cabecalhos_guia = ["ABA / SEÇÃO", "COLUNA / CÉLULA", "TÍTULO EXIBIDO", "FÓRMULA / REGRA", "SIGNIFICADO"]
    for coluna, cabecalho in enumerate(cabecalhos_guia, start=1):
        ws_guia.cell(4, coluna, cabecalho)
    linhas_guia = [
        ("ENTRADAS DA SIMULAÇÃO", "B4", "Efetivo total disponível", "Editável (padrão 15)", "Pessoas disponíveis para as frentes."),
        ("ENTRADAS DA SIMULAÇÃO", "B5", "Prazo de execução por selo", "Editável (padrão 5 dias)", "Tempo médio para executar um selo."),
        ("ENTRADAS DA SIMULAÇÃO", "B6", "Áreas simultâneas", "Editável (padrão 2)", "Quantidade de áreas atendidas ao mesmo tempo."),
        ("ENTRADAS DA SIMULAÇÃO", "B7", "Avanço dos itens em execução", "Editável (padrão 50%)", "Apenas o saldo não executado entra no cálculo."),
        ("SALDO", "Coluna G (SIM)", "Saldo a executar", "=F + E * (1 - B7)", "Concluídos são descontados; itens em execução recebem apenas o saldo restante."),
        ("FILA", "Colunas H a J (SIM)", "Duração e datas", "Distribuição por frentes simultâneas", "Estima o início e a conclusão de cada área."),
        ("PLANEJAMENTO", "Coluna A", "POLIGONAL", "Origem: lote/setor", "Identificador usado para relacionar a planilha de efetivo."),
        ("VALORES VAZIOS", "Células numéricas", "Valor ausente", "Considerado 0", "Campos de efetivo sem valor não interrompem a análise."),
    ]
    for linha, registro in enumerate(linhas_guia, start=5):
        for coluna, valor in enumerate(registro, start=1):
            ws_guia.cell(linha, coluna, valor)
    for coluna, largura in enumerate((26, 24, 38, 42, 66), start=1):
        ws_guia.column_dimensions[get_column_letter(coluna)].width = largura
    centralizar_colunas(ws_guia)
    estilizar_cabecalho(ws_guia, 4, 5, "312E81")
    ws_guia.freeze_panes = "A5"
    configurar_impressao(ws_guia, f"A4:E{4 + len(linhas_guia)}")

    saida.parent.mkdir(parents=True, exist_ok=True)
    wb_saida.save(saida)
    print(f"Concluído. Arquivo salvo em: {saida.resolve()}")
    return str(saida)


def main():
    parser = argparse.ArgumentParser(
        description="Padroniza e analisa uma planilha RNL2. A planilha de entrada deve ser informada no comando."
    )
    parser.add_argument("arquivo", help="Caminho do arquivo Excel de entrada (.xlsx ou .xlsm)")
    parser.add_argument("-o", "--saida", help="Caminho opcional do arquivo Excel de saída")
    argumentos = parser.parse_args()
    try:
        processar(argumentos.arquivo, argumentos.saida)
    except (OSError, ValueError, openpyxl.utils.exceptions.InvalidFileException) as erro:
        parser.exit(1, f"Erro ao processar a planilha: {erro}\n")


if __name__ == "__main__":
    main()
