from pathlib import Path
from datetime import date, datetime
import os
import time
from openpyxl import load_workbook, Workbook
from openpyxl.styles import Font
from openpyxl.utils import get_column_letter
import win32com.client as win32
import shutil

FORMATO_CONTABIL = '_-"R$"* #,##0.00_-;_-"R$"* (#,##0.00)_-;_-"R$"* "-"??_-;_-@_-'


def valor_positivo(valor):
    if valor is None or valor == "":
        return None
    if isinstance(valor, str):
        valor = valor.strip().replace("R$", "").replace(" ", "")
        if "," in valor:
            valor = valor.replace(".", "").replace(",", ".")
    return abs(float(valor))


FONTE_PLANILHA = Font(
    name="Aptos Narrow",
    size=11
)


# ============================================================
# CONFIGURAÇÃO DE PASTA
# ============================================================

PASTA_RAIZ = Path(os.environ["AUTOMACAO_PASTA_RAIZ"])
EMPRESAS = {
    empresa.strip()
    for empresa in os.environ.get(
        "AUTOMACAO_EMPRESAS",
        "1010,1013"
    ).split(",")
    if empresa.strip()
}

MESES = [
    "01 - JANEIRO",
    "02 - FEVEREIRO",
    "03 - MARÇO",
    "04 - ABRIL",
    "05 - MAIO",
    "06 - JUNHO",
    "07 - JULHO",
    "08 - AGOSTO",
    "09 - SETEMBRO",
    "10 - OUTUBRO",
    "11 - NOVEMBRO",
    "12 - DEZEMBRO"
]


# ============================================================
# DATA DA PASTA
# ============================================================

# DATA DA PASTA
data_atual = date.fromisoformat(os.environ["AUTOMACAO_DATA_PASTA"])

pasta_mes = MESES[data_atual.month - 1]
data_formatada = data_atual.strftime("%d.%m.%Y")

pasta_manha = (
    PASTA_RAIZ
    / str(data_atual.year)
    / pasta_mes
    / data_formatada
    / "MANHÃ"
)


# ============================================================
# HORÁRIO DA EXTRAÇÃO
# ============================================================

inicio_execucao = datetime.fromisoformat(
    os.environ.get(
        "AUTOMACAO_INICIO_EXECUCAO",
        datetime.now().isoformat()
    )
)
inicio_execucao_timestamp = inicio_execucao.timestamp()

if inicio_execucao.hour < 11:
    HORARIO_RELATORIO = "8H"
else:
    HORARIO_RELATORIO = "11H"

REMESSA_EXTRA = (
    os.environ.get("AUTOMACAO_REMESSA_EXTRA", "0") == "1"
)


def montar_caminho_relatorio(prefixo, horario, pasta):

    if REMESSA_EXTRA:
        numero = 1

        while True:
            sufixo = (
                "REMESSA EXTRA"
                if numero == 1
                else f"REMESSA EXTRA {numero}"
            )
            caminho = pasta / f"{prefixo} {sufixo}.xlsx"

            if not caminho.exists():
                return caminho

            numero += 1

    caminho_base = pasta / f"{prefixo} {horario}.xlsx"

    if not caminho_base.exists():
        return caminho_base

    numero = 1

    while True:
        caminho = pasta / f"{prefixo} {horario} {numero}.xlsx"

        if not caminho.exists():
            return caminho

        numero += 1


# ============================================================
# IDENTIFICAÇÃO DO CABEÇALHO DOS EXCELS
# ============================================================

def normalizar_titulo(titulo):
    return " ".join(str(titulo).strip().split()).casefold().replace("º", "°")


def localizar_cabecalho_export(planilha):
    for numero_linha in range(1, min(planilha.max_row, 25) + 1):
        titulos = {
            normalizar_titulo(celula.value): celula.column
            for celula in planilha[numero_linha]
            if celula.value is not None
        }

        if normalizar_titulo("Empresa") in titulos:
            return numero_linha, {
                titulo: coluna
                for titulo, coluna in titulos.items()
            }

    raise RuntimeError(
        "O export não contém o cabeçalho 'Empresa' nas primeiras 25 linhas."
    )


def obter_empresa_export(planilha):
    linha_cabecalho, mapa = localizar_cabecalho_export(planilha)
    coluna_empresa = mapa[normalizar_titulo("Empresa")]

    for numero_linha in range(linha_cabecalho + 1, planilha.max_row + 1):
        valor = planilha.cell(numero_linha, coluna_empresa).value
        if valor is not None:
            return str(valor).strip()

    return ""


def obter_mapa_colunas_planilha(planilha):
    linha_cabecalho, mapa = localizar_cabecalho_export(planilha)
    return linha_cabecalho, {
        titulo: coluna
        for titulo, coluna in mapa.items()
    }


# ============================================================
# IDENTIFICAÇÃO DOS EXCELS NA PASTA MANHÃ
# ============================================================

arquivos_excel = [
    arquivo
    for arquivo in pasta_manha.glob("EXPORT_*.xlsx")
]

print("Pasta analisada:")
print(pasta_manha)
print()

print("Arquivos encontrados:")

for arquivo in arquivos_excel:
    print(arquivo.name)


exports_por_empresa = {
    "1010": [],
    "1013": [],
}


for arquivo in arquivos_excel:

    try:
        modificacao = arquivo.stat().st_mtime
    except FileNotFoundError:
        continue

    if modificacao < inicio_execucao_timestamp - 2:
        print(
            f"Ignorando export de execução anterior: {arquivo.name}"
        )
        continue

    workbook = None
    try:
        workbook = load_workbook(
            arquivo,
            read_only=True,
            data_only=True
        )

        empresa = obter_empresa_export(workbook.active)

        print(f"{arquivo.name} -> Empresa: {empresa}")

        if empresa in EMPRESAS and empresa in exports_por_empresa:
            exports_por_empresa[empresa].append(arquivo)
    except Exception as erro:
        raise RuntimeError(
            f"Não foi possível identificar a empresa no export "
            f"'{arquivo.name}'. O processamento foi interrompido para "
            "evitar selecionar dados incorretos."
        ) from erro
    finally:
        if workbook is not None:
            workbook.close()


def selecionar_export_mais_recente(empresa):
    candidatos = exports_por_empresa[empresa]
    if not candidatos:
        return None

    arquivo = max(
        candidatos,
        key=lambda item: item.stat().st_mtime_ns
    )
    if len(candidatos) > 1:
        print(
            f"Há {len(candidatos)} exports da empresa {empresa}; "
            f"será processado o mais recente: {arquivo.name}"
        )
    return arquivo


arquivo_1010 = selecionar_export_mais_recente("1010")
arquivo_1013 = selecionar_export_mais_recente("1013")


print()

print(
    "Arquivo 1010:",
    arquivo_1010.name if arquivo_1010 else "Não encontrado"
)

print(
    "Arquivo 1013:",
    arquivo_1013.name if arquivo_1013 else "Não encontrado"
)

print()


excel_compartilhado = None


def obter_excel():
    global excel_compartilhado
    if excel_compartilhado is None:
        inicio = time.perf_counter()
        excel_compartilhado = win32.DispatchEx("Excel.Application")
        excel_compartilhado.Visible = False
        excel_compartilhado.ScreenUpdating = False
        excel_compartilhado.DisplayAlerts = False
        excel_compartilhado.EnableEvents = False
        print(f"Excel inicializado em {time.perf_counter()-inicio:.2f}s", flush=True)
    return excel_compartilhado


def criar_tabela_dinamica(
    caminho_arquivo,
    nome_tabela,
    nome_aba="TABELA DINAMICA",
    incluir_tipo_documento=False
):

    inicio = time.perf_counter()
    arquivo_excel = None

    try:

        excel = obter_excel()

        arquivo_excel = excel.Workbooks.Open(
            str(caminho_arquivo)
        )

        planilha_excel = arquivo_excel.Worksheets(1)
        nome_aba_dados = planilha_excel.Name

        ultima_linha = planilha_excel.UsedRange.Rows.Count
        ultima_coluna = planilha_excel.UsedRange.Columns.Count

        if ultima_linha < 2:
            print(
                f"[SEM DADOS] {caminho_arquivo}: "
                "tabela dinâmica não será criada."
            )
            return

        cabecalhos = planilha_excel.Range(planilha_excel.Cells(1, 1), planilha_excel.Cells(1, ultima_coluna)).Value2[0]
        # Normaliza os valores na própria planilha, antes de criar o cache.
        coluna_valor = next(
            i for i in range(1, ultima_coluna + 1)
            if normalizar_titulo(cabecalhos[i-1]) == "valor"
        )
        intervalo_valor = planilha_excel.Range(
            planilha_excel.Cells(2, coluna_valor),
            planilha_excel.Cells(ultima_linha, coluna_valor)
        )
        valores = intervalo_valor.Value2
        if ultima_linha == 2:
            intervalo_valor.Value2 = valor_positivo(valores)
        else:
            intervalo_valor.Value2 = tuple(
                (valor_positivo(linha[0]),) for linha in valores
            )
        intervalo_valor.NumberFormat = FORMATO_CONTABIL
        intervalo_valor.EntireColumn.AutoFit()

        planilha_dinamica = (
            arquivo_excel.Worksheets.Add()
        )

        planilha_dinamica.Name = nome_aba

        linha_dinamica = 2

        titulo = planilha_dinamica.Cells(
            linha_dinamica,
            1
        )

        titulo.Value = "RELATÓRIO SAP"
        titulo.Font.Bold = True
        titulo.Font.Color = 255

        origem = (
            f"'{nome_aba_dados}'!R1C1:R{ultima_linha}C{ultima_coluna}"
        )

        cache = arquivo_excel.PivotCaches().Create(
            SourceType=1,
            SourceData=origem
        )

        destino = planilha_dinamica.Cells(
            linha_dinamica + 1,
            1
        )

        tabela_dinamica = (
            cache.CreatePivotTable(
                TableDestination=destino,
                TableName=nome_tabela
            )
        )

        # CAMPO LOTE

        campo_lote = (
            tabela_dinamica.PivotFields(
                next(str(cabecalhos[i-1]) for i in range(1, ultima_coluna + 1) if normalizar_titulo(cabecalhos[i-1]) == normalizar_titulo("N° Lote de Pagamento"))
            )
        )

        campo_lote.Orientation = 1


        if incluir_tipo_documento:
            campo_tipo_documento = (
                tabela_dinamica.PivotFields(
                    "Tipo de Documento"
                )
            )
            campo_tipo_documento.Orientation = 1
            campo_tipo_documento.Position = 1
            campo_lote.Position = 2


        # CAMPO VALOR

        campo_valor = (
            tabela_dinamica.PivotFields(
                "Valor"
            )
        )

        campo_valor.Orientation = 4
        campo_valor.Function = -4157
        campo_valor.NumberFormat = FORMATO_CONTABIL
        # Aplica a máscara local diretamente às células de valores da dinâmica.
        tabela_dinamica.PreserveFormatting = True


        # CAMPO DOCUMENTO

        campo_documento = (
            tabela_dinamica.PivotFields(
                "Documento"
            )
        )

        campo_documento.Orientation = 4
        campo_documento.Function = -4112


        # NumberFormat usa a sintaxe invariável do Excel (não a local).
        intervalo_valor.NumberFormat = FORMATO_CONTABIL
        campo_valor.DataRange.NumberFormat = FORMATO_CONTABIL
        planilha_dinamica.UsedRange.Columns.AutoFit()
        arquivo_excel.Save()

        print(
            f"Tabela dinâmica criada: "
            f"{caminho_arquivo}"
        )

    finally:

        if arquivo_excel is not None:

            arquivo_excel.Close(
                SaveChanges=False
            )

        print(f"Tempo da dinâmica {Path(caminho_arquivo).name}: {time.perf_counter()-inicio:.2f}s", flush=True)


LIMITE_CAMINHO = 240


def montar_nomes_com_lotes(
    lotes,
    pasta_tipo,
    descricao
):

    lotes_visiveis = []

    for lote in lotes:

        candidato_lotes = " ".join(
            lotes_visiveis + [lote]
        )

        nome_pasta = (
            f"LOTE {candidato_lotes} - {descricao}"
        )

        nome_arquivo = (
            f"LOTE {candidato_lotes} - {descricao}.xlsx"
        )

        caminho_candidato = (
            pasta_tipo
            / nome_pasta
            / nome_arquivo
        )

        if len(str(caminho_candidato)) > LIMITE_CAMINHO:
            break

        lotes_visiveis.append(lote)

    if len(lotes_visiveis) < len(lotes):

        lotes_nome = (
            " ".join(lotes_visiveis)
            + "..."
        )

    else:

        lotes_nome = " ".join(
            lotes_visiveis
        )

    nome_pasta = (
        f"LOTE {lotes_nome} - {descricao}"
    )

    nome_arquivo = (
        f"LOTE {lotes_nome} - {descricao}.xlsx"
    )

    return nome_pasta, nome_arquivo


def coluna_obrigatoria(mapa, titulo):
    coluna = mapa.get(normalizar_titulo(titulo))
    if coluna is None:
        raise RuntimeError(f"Coluna obrigatória ausente: {titulo}")
    return coluna


def texto(valor):
    return str(valor).strip() if valor is not None else ""


def obter_lotes_ja_extraidos(descricao):
    pasta = pasta_manha / descricao
    arquivos = list(pasta.rglob("*.xlsx")) if pasta.exists() else []
    lotes = set()
    for caminho in arquivos:
        if caminho.name.startswith("~$") or caminho.name == "__PROCESSANDO__.xlsx":
            continue
        wb = None
        try:
            wb = load_workbook(caminho, read_only=True, data_only=True)
            for aba in wb.worksheets:
                if aba.title.upper().startswith("TABELA DIN"):
                    continue
                try:
                    cab, mapa = localizar_cabecalho_export(aba)
                except RuntimeError:
                    continue
                lote_col = coluna_obrigatoria(mapa, "N° Lote de Pagamento")
                tipo_col = coluna_obrigatoria(mapa, "Tipo de Documento")
                origem_col = mapa.get(normalizar_titulo("Origem"))
                for linha in aba.iter_rows(min_row=cab+1, values_only=True):
                    lote = texto(linha[lote_col-1])
                    tipo = texto(linha[tipo_col-1])
                    origem = texto(linha[origem_col-1]).upper() if origem_col else ""
                    if descricao == "DEVOLUÇÃO IS" and not (tipo == "65" or (tipo == "79" and origem == "PGBL")):
                        continue
                    if lote:
                        lotes.add(lote)
        finally:
            if wb is not None:
                wb.close()
    return lotes


def processar_empresa(empresa, caminho):
    if not caminho:
        print(f"[SEM DADOS] Empresa {empresa}: arquivo de extração não encontrado.")
        return
    sufixo = "IS" if empresa == "1010" else "RG"
    prefixo = "RELATORIO SEG" if empresa == "1010" else "RELATORIO RG"
    destino = montar_caminho_relatorio(prefixo, HORARIO_RELATORIO, pasta_manha)
    grupos = {f"{nome} {sufixo}": [] for nome in ("PORTABILIDADE", "RESGATE", "RENDA", "DEVOLUÇÃO")}
    wb = load_workbook(caminho, read_only=True, data_only=True)
    try:
        aba = wb.active
        cab, mapa = localizar_cabecalho_export(aba)
        if cab != 1:
            raise RuntimeError(f"Cabeçalho esperado na linha 1: {caminho.name}")
        tipo_col = coluna_obrigatoria(mapa, "Tipo de Documento")
        lote_col = coluna_obrigatoria(mapa, "N° Lote de Pagamento")
        origem_col = coluna_obrigatoria(mapa, "Origem")
        valor_col = coluna_obrigatoria(mapa, "Valor")
        empresa_col = coluna_obrigatoria(mapa, "Empresa")
        coluna_obrigatoria(mapa, "Documento")
        cabecalho = list(next(aba.iter_rows(min_row=1, max_row=1, values_only=True)))
        while cabecalho and cabecalho[-1] is None:
            cabecalho.pop()
        if any(v is None for v in cabecalho):
            raise RuntimeError(f"Cabeçalho contém coluna sem título: {caminho.name}")
        tipos = {"56":"PORTABILIDADE", "62":"RESGATE", "63":"RENDA", "65":"DEVOLUÇÃO"}
        for linha in aba.iter_rows(min_row=2, max_col=len(cabecalho), values_only=True):
            if not any(v is not None for v in linha):
                continue
            if texto(linha[empresa_col-1]) != empresa:
                raise RuntimeError(f"Empresa divergente em {caminho.name}")
            tipo = texto(linha[tipo_col-1])
            nome = tipos.get(tipo)
            if tipo == "79" and empresa == "1010" and texto(linha[origem_col-1]).upper() == "PGBL":
                nome = "DEVOLUÇÃO"
            if nome:
                if not texto(linha[lote_col-1]):
                    raise RuntimeError(f"Documento sem lote em {caminho.name}")
                grupos[f"{nome} {sufixo}"].append(linha)
    finally:
        wb.close()
    for descricao, linhas in grupos.items():
        if not linhas:
            print(f"Nenhum lote novo encontrado para: {descricao} (sem documentos na extração)")
            continue
        inicio_historico = time.perf_counter()
        historico = obter_lotes_ja_extraidos(descricao)
        print(f"Histórico {descricao}: {time.perf_counter()-inicio_historico:.2f}s", flush=True)
        novas = [linha for linha in linhas if texto(linha[lote_col-1]) not in historico]
        if not novas:
            print(f"Nenhum lote novo encontrado para: {descricao}")
            continue
        lotes = list(dict.fromkeys(texto(linha[lote_col-1]) for linha in novas))
        pasta_tipo = pasta_manha / descricao
        nome_pasta, nome_arquivo = montar_nomes_com_lotes(lotes, pasta_tipo, descricao)
        pasta = pasta_tipo / nome_pasta
        pasta.mkdir(parents=True, exist_ok=True)
        individual = pasta / nome_arquivo
        if individual.exists():
            raise FileExistsError(f"Relatório individual já existe: {individual}")
        wb_ind = Workbook()
        aba_ind = wb_ind.active
        aba_ind.title = "RESUMO"
        aba_ind.append(cabecalho)
        for linha in novas:
            valores = list(linha)
            valor = valores[valor_col-1]
            try:
                valores[valor_col-1] = valor_positivo(valor)
            except (TypeError, ValueError):
                raise RuntimeError(f"Valor inválido em {descricao}: {valor!r}")
            aba_ind.append(valores)
        for linha in aba_ind.iter_rows():
            for celula in linha:
                celula.font = FONTE_PLANILHA
                if celula.row > 1 and celula.column == valor_col:
                    celula.number_format = FORMATO_CONTABIL
        aba_ind.auto_filter.ref = aba_ind.dimensions
        for coluna in range(3, 9):
            aba_ind.column_dimensions[get_column_letter(coluna)].width = 18
        for letra, largura in {"H":30,"K":11,"L":11,"M":11}.items():
            aba_ind.column_dimensions[letra].width = largura
        aba_ind.column_dimensions[get_column_letter(valor_col)].width = 18
        temporario = pasta / "__PROCESSANDO__.xlsx"
        try:
            wb_ind.save(temporario)
            wb_ind.close()
            criar_tabela_dinamica(temporario, "TabelaDinamicaIndividual")
            temporario.rename(individual)
        finally:
            wb_ind.close()
            if temporario.exists():
                temporario.unlink()
        print(f"Arquivo criado: {individual} | Documentos: {len(novas)}")
    # Renomeia o export e acrescenta a tabela dinâmica geral.
    caminho.rename(destino)
    print(f"Export renomeado: {destino}")
    criar_tabela_dinamica(
        destino,
        f"TabelaDinamica{empresa}",
        "TABELA DINAMICA GERAL",
        incluir_tipo_documento=True
    )


inicio_processamento = time.perf_counter()
try:
    for empresa, caminho in (("1010", arquivo_1010), ("1013", arquivo_1013)):
        if empresa in EMPRESAS:
            inicio_empresa = time.perf_counter()
            processar_empresa(empresa, caminho)
            print(f"Tempo empresa {empresa}: {time.perf_counter()-inicio_empresa:.2f}s", flush=True)
finally:
    if excel_compartilhado is not None:
        try:
            excel_compartilhado.Quit()
        finally:
            excel_compartilhado = None
    print(f"Tempo total do processamento Excel: {time.perf_counter()-inicio_processamento:.2f}s", flush=True)

print("PROCESSO DE CONFIGURAÇÃO DO EXCEL FINALIZADO.")
