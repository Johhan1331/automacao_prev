from pathlib import Path
from datetime import date, datetime
import os
from openpyxl import load_workbook, Workbook
from openpyxl.styles import Font
from openpyxl.utils import get_column_letter
import win32com.client as win32
import shutil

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
    return " ".join(str(titulo).strip().split()).casefold()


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


# ============================================================
# ABRIR EXCEL 1010 E 1013
# ============================================================

if arquivo_1010:
    workbook_1010 = load_workbook(
        arquivo_1010,
        read_only=True,
        data_only=True
    )
else:
    print("[SEM DADOS] Empresa 1010: arquivo de extração não encontrado.")
    workbook_1010 = Workbook()

planilha_1010 = workbook_1010.active


if arquivo_1013:
    workbook_1013 = load_workbook(
        arquivo_1013,
        read_only=True,
        data_only=True
    )
else:
    print("[SEM DADOS] Empresa 1013: arquivo de extração não encontrado.")
    workbook_1013 = Workbook()

planilha_1013 = workbook_1013.active


print("Estrutura do arquivo 1010:")
print(f"Linhas: {planilha_1010.max_row}")
print(f"Colunas: {planilha_1010.max_column}")

print()

print("Estrutura do arquivo 1013:")
print(f"Linhas: {planilha_1013.max_row}")
print(f"Colunas: {planilha_1013.max_column}")


# ============================================================
# CONFIGURAÇÃO DO EXCEL FINAL
# ============================================================

COLUNAS_FINAIS = [
    "Status",
    "Empresa",
    "Parceiro de Negócios",
    "Conta Contrato",
    "Objeto de Seguros",
    "Documento",
    "CPF-CNPJ",
    "Nome",
    "Tipo de Documento",
    "Origem",
    "Data do Documento",
    "Data de Lançamento",
    "Data de Vencimento",
    "Forma de Pagamento",
    "N° Lote de Pagamento",
    "Valor",
    "Banco de Pagamento",
    "Usuário Criação",
    "Objeto de bloqueio",
    "Categoria de bloqueio",
    "Processo de bloqueio",
    "Motivo do bloqueio",
    "Número do Voucher",
    "Banco Empresa",
    "Mensagem"
]


def linhas_export_canonicas(planilha):
    linha_cabecalho, mapa_export = localizar_cabecalho_export(planilha)

    for numero_linha in range(linha_cabecalho + 1, planilha.max_row + 1):
        linha_canonica = []
        alguma_celula = False

        for titulo in COLUNAS_FINAIS:
            coluna_export = mapa_export.get(normalizar_titulo(titulo))
            valor = None

            if coluna_export is not None:
                valor = planilha.cell(numero_linha, coluna_export).value

            if valor is not None:
                alguma_celula = True

            linha_canonica.append(valor)

        if alguma_celula:
            yield linha_canonica


# ============================================================
# FUNÇÕES AUXILIARES
# ============================================================

LOTES_HISTORICOS_CACHE = {}


def registro_1010_deve_ser_incluido(linha):
    tipo_documento = str(linha[8]).strip()
    origem = str(linha[9]).strip().upper()
    return not (
        tipo_documento == "79"
        and origem != "PGBL"
    )


def obter_lotes_historicos(descricao):
    if descricao in LOTES_HISTORICOS_CACHE:
        return LOTES_HISTORICOS_CACHE[descricao]

    lotes = set()
    pasta_tipo = pasta_manha / descricao
    arquivos_historicos = []

    if descricao == "DEVOLUÇÃO IS":
        arquivos_historicos.extend(
            arquivo
            for arquivo in pasta_manha.glob("RELATORIO SEG *.xlsx")
            if not arquivo.name.startswith("~$")
        )

    if pasta_tipo.exists():
        arquivos_historicos.extend(
            arquivo
            for arquivo in pasta_tipo.rglob("*.xlsx")
            if not arquivo.name.startswith("~$")
        )

    for arquivo in arquivos_historicos:
        workbook = None
        try:
            workbook = load_workbook(
                arquivo,
                read_only=True,
                data_only=True
            )
            for planilha in workbook.worksheets:
                if descricao == "DEVOLUÇÃO IS":
                    for linha in planilha.iter_rows(
                        min_row=2,
                        min_col=9,
                        max_col=15,
                        values_only=True
                    ):
                        tipo_documento = str(linha[0]).strip()
                        origem = str(linha[1]).strip().upper()
                        lote = str(linha[6]).strip()
                        if lote and (
                            tipo_documento != "79"
                            or origem == "PGBL"
                        ):
                            lotes.add(lote)
                else:
                    for linha in planilha.iter_rows(
                        min_row=2,
                        min_col=15,
                        max_col=15,
                        values_only=True
                    ):
                        if linha[0] is not None:
                            lote = str(linha[0]).strip()
                            if lote:
                                lotes.add(lote)
        except Exception as erro:
            print(
                f"Histórico ignorado: {arquivo.name} "
                f"({type(erro).__name__})."
            )
        finally:
            if workbook is not None:
                workbook.close()

    LOTES_HISTORICOS_CACHE[descricao] = lotes
    return lotes


def lote_eh_novo(lote, tipo_documento, empresa):
    tipo_documento = str(tipo_documento).strip()
    lote = str(lote).strip()

    if empresa == "1010":
        descricoes = {
            "56": "PORTABILIDADE IS",
            "62": "RESGATE IS",
            "63": "RENDA IS",
            "65": "DEVOLUÇÃO IS",
            "79": "DEVOLUÇÃO IS",
        }
    else:
        descricoes = {
            "56": "PORTABILIDADE RG",
            "62": "RESGATE RG",
            "63": "RENDA RG",
            "65": "DEVOLUÇÃO RG",
        }

    descricao = descricoes.get(tipo_documento)
    if descricao is None:
        return True

    return lote not in obter_lotes_historicos(descricao)


# ============================================================
# CRIA RELATORIO SEG
# ============================================================

ARQUIVO_DESTINO = montar_caminho_relatorio(
    "RELATORIO SEG",
    HORARIO_RELATORIO,
    pasta_manha
)

if "1010" in EMPRESAS and arquivo_1010:
    shutil.copy2(arquivo_1010, ARQUIVO_DESTINO)
    print()
    print("Arquivo 1010 criado:")
    print(ARQUIVO_DESTINO)

novo_arquivo = load_workbook(ARQUIVO_DESTINO) if ARQUIVO_DESTINO.exists() else Workbook()
nova_planilha = novo_arquivo.active


# CABEÇALHO

for coluna, titulo in enumerate(
    COLUNAS_FINAIS,
    start=1
):

    nova_planilha.cell(
        row=1,
        column=coluna,
        value=titulo
    )


# COPIAR DADOS DO EXCEL BRUTO

linha_destino = 2

for linha in linhas_export_canonicas(planilha_1010):

    if not registro_1010_deve_ser_incluido(linha):
        continue

    if not lote_eh_novo(
        linha[14],
        linha[8],
        "1010"
    ):
        continue

    for coluna_destino, valor in enumerate(
        linha,
        start=1
    ):

        coluna_origem = coluna_destino + 1

        # TIRA O NEGATIVO DA COLUNA VALOR
        if coluna_origem == 17:

            if isinstance(valor, str):
                valor = valor.replace(".", "").replace(",", ".")

            try:
                valor = abs(float(valor))
            except (TypeError, ValueError):
                valor = 0

        # REMOVE ESPAÇOS COLUNA EMPRESA
        if coluna_origem == 25 and isinstance(valor, str):
            valor = valor.strip()

        nova_planilha.cell(
            row=linha_destino,
            column=coluna_destino,
            value=valor
        )

    linha_destino += 1


# FORMATAR COLUNA VALOR COMO CONTÁBIL

for linha in range(
    2,
    linha_destino
):

    nova_planilha.cell(
        row=linha,
        column=16
    ).number_format = (
        '_-[$R$-pt-BR]* #,##0.00_-;'
        '_-[$R$-pt-BR]* -#,##0.00_-;'
        '_-[$R$-pt-BR]* "-"??_-;'
        '_-@_-'
    )


# ATIVAÇÃO DE FILTROS

nova_planilha.auto_filter.ref = (
    f"A1:Y{linha_destino - 1}"
)


# AJUSTAR FONTE

for linha in nova_planilha.iter_rows():

    for celula in linha:

        if celula.value is not None:
            celula.font = FONTE_PLANILHA


# AJUSTAR COLUNAS

for coluna in range(3, 9):

    nova_planilha.column_dimensions[
        get_column_letter(coluna)
    ].width = 18

nova_planilha.column_dimensions["H"].width = 30
nova_planilha.column_dimensions["K"].width = 11
nova_planilha.column_dimensions["L"].width = 11
nova_planilha.column_dimensions["M"].width = 11
nova_planilha.column_dimensions["P"].width = 18


# ============================================================
# CRIA RELATORIO RG
# ============================================================

ARQUIVO_DESTINO_1013 = montar_caminho_relatorio(
    "RELATORIO RG",
    HORARIO_RELATORIO,
    pasta_manha
)

if "1013" in EMPRESAS and arquivo_1013:
    shutil.copy2(arquivo_1013, ARQUIVO_DESTINO_1013)
    print()
    print("Arquivo 1013 criado:")
    print(ARQUIVO_DESTINO_1013)
else:
    if "1013" in EMPRESAS:
        print("RELATORIO RG não será criado: não houve EXPORT 1013 válido.")

novo_arquivo_1013 = load_workbook(ARQUIVO_DESTINO_1013) if ARQUIVO_DESTINO_1013.exists() else Workbook()
nova_planilha_1013 = novo_arquivo_1013.active


# ============================================================
# TABELA DINAMICA
# ============================================================

def criar_tabela_dinamica(
    caminho_arquivo,
    nome_tabela,
    nome_aba="TABELA DINAMICA",
    incluir_tipo_documento=False
):

    excel = None
    arquivo_excel = None

    try:

        excel = win32.DispatchEx(
            "Excel.Application"
        )

        excel.Visible = False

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
                "N° Lote de Pagamento"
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


        # CAMPO VALOR

        campo_valor = (
            tabela_dinamica.PivotFields(
                "Valor"
            )
        )

        campo_valor.Orientation = 4
        campo_valor.Function = -4157


        # CAMPO DOCUMENTO

        campo_documento = (
            tabela_dinamica.PivotFields(
                "Documento"
            )
        )

        campo_documento.Orientation = 4
        campo_documento.Function = -4112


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

        if excel is not None:
            excel.Quit()


# ============================================================
# CHAMADA DA TABELA DINAMICA 1010
# ============================================================

if "1010" in EMPRESAS and arquivo_1010:
    criar_tabela_dinamica(
        ARQUIVO_DESTINO,
        "TabelaDinamica1010",
        "TABELA DINAMICA GERAL",
        incluir_tipo_documento=True
    )


# ============================================================
# SEPARA POR TIPO 1010
# ============================================================

planilha_separacao = nova_planilha
linha_cabecalho_1010, mapa_1010 = obter_mapa_colunas_planilha(planilha_separacao)
coluna_tipo_1010 = mapa_1010.get(normalizar_titulo("Tipo de Documento"))
coluna_origem_1010 = mapa_1010.get(normalizar_titulo("Origem"))
coluna_lote_1010 = mapa_1010.get(normalizar_titulo("N° Lote de Pagamento"))

tipo_56 = []
tipo_62 = []
tipo_63 = []
tipo_65_79 = []


for linha in range(
    2,
    planilha_separacao.max_row + 1
):

    tipo_documento = str(
        planilha_separacao.cell(
            row=linha,
            column=coluna_tipo_1010
        ).value
    ).strip()

    if tipo_documento == "56":
        tipo_56.append(linha)

    elif tipo_documento == "62":
        tipo_62.append(linha)

    elif tipo_documento == "63":
        tipo_63.append(linha)

    elif tipo_documento == "65":
        tipo_65_79.append(linha)

    elif tipo_documento == "79":
        origem = str(
            planilha_separacao.cell(
                row=linha,
                column=coluna_origem_1010
            ).value
        ).strip().upper()

        if origem == "PGBL":
            tipo_65_79.append(linha)


print()
print("SEPARAÇÃO 1010 POR TIPO DE DOCUMENTO")
print(f"Tipo 56: {len(tipo_56)} linhas")
print(f"Tipo 62: {len(tipo_62)} linhas")
print(f"Tipo 63: {len(tipo_63)} linhas")
print(f"Tipo 65 + 79: {len(tipo_65_79)} linhas")


# ============================================================
# CRIA EXCEL DOS TIPOS 1010
# ============================================================

def obter_lotes_ja_extraidos(descricao):

    lotes = set()

    pasta_tipo = pasta_manha / descricao

    if not pasta_tipo.exists():
        return lotes

    for arquivo in pasta_tipo.rglob("*.xlsx"):

        if arquivo.name.startswith("~$"):
            continue

        workbook = None

        try:

            workbook = load_workbook(
                arquivo,
                read_only=True,
                data_only=True
            )

            for planilha in workbook.worksheets:

                if descricao == "DEVOLUÇÃO IS":
                    linhas = planilha.iter_rows(
                        min_row=2,
                        min_col=9,
                        max_col=15,
                        values_only=True
                    )

                    for linha in linhas:
                        tipo_documento = str(linha[0]).strip()
                        origem = str(linha[1]).strip().upper()
                        lote = str(linha[6]).strip()

                        if (
                            lote
                            and (
                                tipo_documento != "79"
                                or origem == "PGBL"
                            )
                        ):
                            lotes.add(lote)
                else:
                    for linha in planilha.iter_rows(
                        min_row=2,
                        min_col=15,
                        max_col=15,
                        values_only=True
                    ):

                        lote = linha[0]

                        if lote is not None:

                            lote = str(lote).strip()

                            if lote:
                                lotes.add(lote)

        except Exception as erro:
            print(
                f"Histórico ignorado: {arquivo.name} "
                f"({type(erro).__name__})."
            )

        finally:

            if workbook is not None:
                workbook.close()

    return lotes


# ============================================================
# LIMITAR NOME DOS LOTES
# ============================================================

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


def criar_arquivo_tipo(
    planilha_origem,
    linhas,
    descricao
):

    if not linhas:

        print(
            f"Nenhum registro encontrado para: "
            f"{descricao}"
        )

        return None


    # VERIFICAR LOTES JÁ EXTRAÍDOS

    lotes_ja_extraidos = (
        obter_lotes_ja_extraidos(
            descricao
        )
    )

    linhas_novas = []
    lotes = []


    for linha in linhas:

        lote = planilha_origem.cell(
            row=linha,
            column=coluna_lote_1010
        ).value

        lote = str(lote).strip()

        if lote in lotes_ja_extraidos:
            continue

        linhas_novas.append(linha)

        if lote not in lotes:
            lotes.append(lote)


    if not linhas_novas:

        print(
            f"Nenhum lote novo encontrado para: "
            f"{descricao}"
        )

        return None


    # CRIAR PASTA DO TIPO

    pasta_tipo = (
        pasta_manha
        / descricao
    )

    pasta_tipo.mkdir(
        parents=True,
        exist_ok=True
    )


    # MONTAR NOMES DA PASTA E DO ARQUIVO

    nome_pasta, nome_arquivo = (
        montar_nomes_com_lotes(
            lotes,
            pasta_tipo,
            descricao
        )
    )


    # CRIAR PASTA DO RESULTADO

    pasta_resultado = (
        pasta_tipo
        / nome_pasta
    )

    pasta_resultado.mkdir(
        parents=True,
        exist_ok=True
    )


    # CAMINHO DO ARQUIVO

    caminho_arquivo = (
        pasta_resultado
        / nome_arquivo
    )


    # CRIAR EXCEL

    arquivo = Workbook()

    planilha = arquivo.active
    planilha.title = "RESUMO"


    # COPIAR CABEÇALHO

    for coluna in range(
        1,
        planilha_origem.max_column + 1
    ):

        planilha.cell(
            row=1,
            column=coluna,
            value=planilha_origem.cell(
                row=1,
                column=coluna
            ).value
        )


    # COPIAR DOCUMENTOS NOVOS

    linha_destino = 2

    for linha_origem in linhas_novas:

        for coluna in range(
            1,
            planilha_origem.max_column + 1
        ):

            planilha.cell(
                row=linha_destino,
                column=coluna,
                value=planilha_origem.cell(
                    row=linha_origem,
                    column=coluna
                ).value
            )

        linha_destino += 1


    # FORMATAR COLUNA VALOR COMO CONTÁBIL

    for linha in range(
        2,
        linha_destino
    ):

        planilha.cell(
            row=linha,
            column=16
        ).number_format = (
            '_-[$R$-pt-BR]* #,##0.00_-;'
            '_-[$R$-pt-BR]* -#,##0.00_-;'
            '_-[$R$-pt-BR]* "-"??_-;'
            '_-@_-'
        )


    # ATIVAÇÃO DE FILTROS

    planilha.auto_filter.ref = (
        f"A1:Y{linha_destino - 1}"
    )


    # AJUSTAR FONTE

    for linha in planilha.iter_rows():

        for celula in linha:

            if celula.value is not None:
                celula.font = FONTE_PLANILHA


    # AJUSTAR COLUNAS

    for coluna in range(3, 9):

        planilha.column_dimensions[
            get_column_letter(coluna)
        ].width = 18

    planilha.column_dimensions["H"].width = 30
    planilha.column_dimensions["K"].width = 11
    planilha.column_dimensions["L"].width = 11
    planilha.column_dimensions["M"].width = 11
    planilha.column_dimensions["P"].width = 18


    # SALVAR E FECHAR

    arquivo.save(caminho_arquivo)
    arquivo.close()


    print()
    print(descricao)

    print(
        f"Lotes encontrados: "
        f"{' '.join(lotes)}"
    )

    print(
        f"Documentos: {len(linhas_novas)}"
    )

    print("Arquivo criado:")
    print(caminho_arquivo)

    return caminho_arquivo


# ============================================================
# TABELA DINAMICA DOS TIPOS 1010
# ============================================================

arquivo_portabilidade_is = criar_arquivo_tipo(
    planilha_separacao,
    tipo_56,
    "PORTABILIDADE IS"
)

if arquivo_portabilidade_is:

    criar_tabela_dinamica(
        arquivo_portabilidade_is,
        "TabelaDinamicaPortabilidadeIS"
    )


arquivo_resgate_is = criar_arquivo_tipo(
    planilha_separacao,
    tipo_62,
    "RESGATE IS"
)

if arquivo_resgate_is:

    criar_tabela_dinamica(
        arquivo_resgate_is,
        "TabelaDinamicaResgateIS"
    )


arquivo_renda_is = criar_arquivo_tipo(
    planilha_separacao,
    tipo_63,
    "RENDA IS"
)

if arquivo_renda_is:

    criar_tabela_dinamica(
        arquivo_renda_is,
        "TabelaDinamicaRendaIS"
    )


arquivo_devolucao_is = criar_arquivo_tipo(
    planilha_separacao,
    tipo_65_79,
    "DEVOLUÇÃO IS"
)

if arquivo_devolucao_is:

    criar_tabela_dinamica(
        arquivo_devolucao_is,
        "TabelaDinamicaDevolucaoIS"
    )
    
# ============================================================
# ENCERRAR SE NÃO HOUVER EXPORT 1013
# ============================================================

if not arquivo_1013:

    print()
    print("[SEM DADOS] Empresa 1013 não possui export.")
    print("Empresa 1010 processada normalmente.")
    print("Configuração do Excel será encerrada.")

    # FECHAR ARQUIVOS ABERTOS
    try:
        workbook_1010.close()
    except Exception:
        pass

    try:
        workbook_1013.close()
    except Exception:
        pass

    try:
        novo_arquivo.close()
    except Exception:
        pass

    try:
        novo_arquivo_1013.close()
    except Exception:
        pass

    print()
    print("PROCESSO DE CONFIGURAÇÃO DO EXCEL FINALIZADO.")

    raise SystemExit(0)

# ============================================================
# TABELA DINAMICA 1013
# ============================================================

if arquivo_1013:
    criar_tabela_dinamica(
        ARQUIVO_DESTINO_1013,
        "TabelaDinamica1013",
        "TABELA DINAMICA GERAL",
        incluir_tipo_documento=True
    )
else:
    print("Sem arquivo 1013: tabela dinâmica RG não será criada.")


# ============================================================
# SEPARA POR TIPO 1013
# ============================================================

planilha_separacao_1013 = nova_planilha_1013
linha_cabecalho_1013, mapa_1013 = obter_mapa_colunas_planilha(planilha_separacao_1013)
coluna_tipo_1013 = mapa_1013.get(normalizar_titulo("Tipo de Documento"))
coluna_lote_1013 = mapa_1013.get(normalizar_titulo("N° Lote de Pagamento"))

tipo_56_1013 = []
tipo_62_1013 = []
tipo_63_1013 = []
tipo_65_1013 = []


for linha in range(
    2,
    planilha_separacao_1013.max_row + 1
):

    tipo_documento = str(
        planilha_separacao_1013.cell(
            row=linha,
            column=coluna_tipo_1013
        ).value
    ).strip()

    lote = str(
        planilha_separacao_1013.cell(
            row=linha,
            column=coluna_lote_1013
        ).value
    ).strip()

    if not lote_eh_novo(lote, tipo_documento, "1013"):
        continue

    if tipo_documento == "56":
        tipo_56_1013.append(linha)

    elif tipo_documento == "62":
        tipo_62_1013.append(linha)

    elif tipo_documento == "63":
        tipo_63_1013.append(linha)

    elif tipo_documento == "65":
        tipo_65_1013.append(linha)


print()
print("SEPARAÇÃO 1013 POR TIPO DE DOCUMENTO")

print(
    f"Tipo 56: {len(tipo_56_1013)} linhas"
)

print(
    f"Tipo 62: {len(tipo_62_1013)} linhas"
)

print(
    f"Tipo 63: {len(tipo_63_1013)} linhas"
)

print(
    f"Tipo 65: {len(tipo_65_1013)} linhas"
)


# ============================================================
# CRIA EXCEL DOS TIPOS 1013
# ============================================================

def criar_arquivo_tipo_1013(
    planilha_origem,
    linhas,
    descricao
):

    if not linhas:

        print(
            f"Nenhum registro encontrado para: "
            f"{descricao}"
        )

        return None


    # VERIFICAR LOTES JÁ EXTRAÍDOS

    lotes_ja_extraidos = (
        obter_lotes_ja_extraidos(
            descricao
        )
    )

    linhas_novas = []
    lotes = []


    for linha in linhas:

        lote = planilha_origem.cell(
            row=linha,
            column=coluna_lote_1013
        ).value

        lote = str(lote).strip()

        if lote in lotes_ja_extraidos:
            continue

        linhas_novas.append(linha)

        if lote not in lotes:
            lotes.append(lote)


    if not linhas_novas:

        print(
            f"Nenhum lote novo encontrado para: "
            f"{descricao}"
        )

        return None


    # CRIAR PASTA DO TIPO

    pasta_tipo = (
        pasta_manha
        / descricao
    )

    pasta_tipo.mkdir(
        parents=True,
        exist_ok=True
    )


    # MONTAR NOMES DA PASTA E DO ARQUIVO

    nome_pasta, nome_arquivo = (
        montar_nomes_com_lotes(
            lotes,
            pasta_tipo,
            descricao
        )
    )


    # CRIAR PASTA DO RESULTADO

    pasta_resultado = (
        pasta_tipo
        / nome_pasta
    )

    pasta_resultado.mkdir(
        parents=True,
        exist_ok=True
    )


    # CAMINHO DO ARQUIVO

    caminho_arquivo = (
        pasta_resultado
        / nome_arquivo
    )


    # CRIAR EXCEL

    arquivo = Workbook()

    planilha = arquivo.active
    planilha.title = "RESUMO"


    # COPIAR CABEÇALHO

    for coluna in range(
        1,
        planilha_origem.max_column + 1
    ):

        planilha.cell(
            row=1,
            column=coluna,
            value=planilha_origem.cell(
                row=1,
                column=coluna
            ).value
        )


    # COPIAR DOCUMENTOS NOVOS

    linha_destino = 2

    for linha_origem in linhas_novas:

        for coluna in range(
            1,
            planilha_origem.max_column + 1
        ):

            planilha.cell(
                row=linha_destino,
                column=coluna,
                value=planilha_origem.cell(
                    row=linha_origem,
                    column=coluna
                ).value
            )

        linha_destino += 1


    # FORMATAR COLUNA VALOR COMO CONTÁBIL

    for linha in range(
        2,
        linha_destino
    ):

        planilha.cell(
            row=linha,
            column=16
        ).number_format = (
            '_-[$R$-pt-BR]* #,##0.00_-;'
            '_-[$R$-pt-BR]* -#,##0.00_-;'
            '_-[$R$-pt-BR]* "-"??_-;'
            '_-@_-'
        )


    # ATIVAÇÃO DE FILTROS

    planilha.auto_filter.ref = (
        f"A1:Y{linha_destino - 1}"
    )


    # AJUSTAR FONTE

    for linha in planilha.iter_rows():

        for celula in linha:

            if celula.value is not None:
                celula.font = FONTE_PLANILHA


    # AJUSTAR COLUNAS

    for coluna in range(3, 9):

        planilha.column_dimensions[
            get_column_letter(coluna)
        ].width = 18

    planilha.column_dimensions["H"].width = 30
    planilha.column_dimensions["K"].width = 11
    planilha.column_dimensions["L"].width = 11
    planilha.column_dimensions["M"].width = 11
    planilha.column_dimensions["P"].width = 18


    # SALVAR E FECHAR

    arquivo.save(caminho_arquivo)
    arquivo.close()


    print()
    print(descricao)

    print(
        f"Lotes encontrados: "
        f"{' '.join(lotes)}"
    )

    print(
        f"Documentos: {len(linhas_novas)}"
    )

    print("Arquivo criado:")
    print(caminho_arquivo)

    return caminho_arquivo

# ============================================================
# TABELA DINAMICA DOS TIPOS 1013
# ============================================================

arquivo_portabilidade_rg = criar_arquivo_tipo_1013(
    planilha_separacao_1013,
    tipo_56_1013,
    "PORTABILIDADE RG"
)

if arquivo_portabilidade_rg:

    criar_tabela_dinamica(
        arquivo_portabilidade_rg,
        "TabelaDinamicaPortabilidadeRG"
    )


arquivo_resgate_rg = criar_arquivo_tipo_1013(
    planilha_separacao_1013,
    tipo_62_1013,
    "RESGATE RG"
)

if arquivo_resgate_rg:

    criar_tabela_dinamica(
        arquivo_resgate_rg,
        "TabelaDinamicaResgateRG"
    )


arquivo_renda_rg = criar_arquivo_tipo_1013(
    planilha_separacao_1013,
    tipo_63_1013,
    "RENDA RG"
)

if arquivo_renda_rg:

    criar_tabela_dinamica(
        arquivo_renda_rg,
        "TabelaDinamicaRendaRG"
    )


arquivo_devolucao_rg = criar_arquivo_tipo_1013(
    planilha_separacao_1013,
    tipo_65_1013,
    "DEVOLUÇÃO RG"
)

if arquivo_devolucao_rg:

    criar_tabela_dinamica(
        arquivo_devolucao_rg,
        "TabelaDinamicaDevolucaoRG"
    )


# ============================================================
# FECHAR ARQUIVOS DE LEITURA
# ============================================================

workbook_1010.close()
workbook_1013.close()


# ============================================================
# FECHAR ARQUIVOS CRIADOS
# ============================================================

novo_arquivo.close()
novo_arquivo_1013.close()

print()
print("PROCESSO DE CONFIGURAÇÃO DO EXCEL FINALIZADO.")