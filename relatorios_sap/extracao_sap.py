import atexit
from selenium import webdriver
from selenium.webdriver.common.by import By
from selenium.webdriver.support.ui import WebDriverWait
from selenium.webdriver.support import expected_conditions as EC
from selenium.common.exceptions import (
    WebDriverException,
    ElementClickInterceptedException,
    ElementNotInteractableException,
    StaleElementReferenceException,
    TimeoutException,
)
import time
import os
from pathlib import Path
from datetime import date, datetime
from selenium.webdriver.common.action_chains import ActionChains
from selenium.common.exceptions import TimeoutException


# ============================================================
# CONFIGURAÇÕES
# ============================================================

PASTA_RAIZ = Path(os.environ["AUTOMACAO_PASTA_RAIZ"])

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
# INFORMAÇÕES RECEBIDAS PELA APLICAÇÃO PRINCIPAL
# ============================================================

email = os.environ["AUTOMACAO_EMAIL"]
senha = os.environ["AUTOMACAO_SENHA"]
DATA_INICIAL = os.environ["AUTOMACAO_DATA_INICIAL"]
DATA_FINAL = os.environ["AUTOMACAO_DATA_FINAL"]
EMPRESAS = {
    empresa.strip()
    for empresa in os.environ.get(
        "AUTOMACAO_EMPRESAS",
        "1010,1013"
    ).split(",")
    if empresa.strip()
}
EMPRESA = "1013" if EMPRESAS == {"1013"} else "1010"


# ============================================================
# CONFIGURAÇÃO DO CHROME
# ============================================================

options = webdriver.ChromeOptions()

prefs = {
    "download.default_directory": str(pasta_manha),
    "download.prompt_for_download": False,
    "download.directory_upgrade": True,
    "safebrowsing.enabled": True,
}

options.add_experimental_option("prefs", prefs)


def capturar_estado_exports():
    estado = {}
    for arquivo in pasta_manha.glob("EXPORT_*.xlsx"):
        try:
            metadados = arquivo.stat()
            estado[arquivo.name] = (
                metadados.st_size,
                metadados.st_mtime_ns
            )
        except FileNotFoundError:
            continue
    return estado


def aguardar_download_exportacao(arquivos_anteriores, empresa, timeout=300):
    prazo = time.monotonic() + timeout
    nome_estavel = None
    assinatura_anterior = None
    leituras_estaveis = 0
    proximo_aviso = time.monotonic() + 10

    print(
        f"Aguardando download da empresa {empresa}; "
        f"limite de espera: {timeout} segundos."
    )

    while time.monotonic() < prazo:
        downloads_parciais = list(
            pasta_manha.glob("EXPORT*.crdownload")
        )
        arquivos_atualizados = []

        for arquivo in pasta_manha.glob("EXPORT_*.xlsx"):
            try:
                metadados = arquivo.stat()
            except FileNotFoundError:
                continue

            assinatura = (metadados.st_size, metadados.st_mtime_ns)
            if arquivos_anteriores.get(arquivo.name) != assinatura:
                arquivos_atualizados.append((arquivo, assinatura))

        if arquivos_atualizados and not downloads_parciais:
            arquivo, assinatura_atual = max(
                arquivos_atualizados,
                key=lambda item: item[0].stat().st_mtime_ns
            )
            if (
                arquivo.name == nome_estavel
                and assinatura_atual == assinatura_anterior
            ):
                leituras_estaveis += 1
                if leituras_estaveis >= 2:
                    return arquivo
            else:
                nome_estavel = arquivo.name
                assinatura_anterior = assinatura_atual
                leituras_estaveis = 0
        else:
            nome_estavel = None
            assinatura_anterior = None
            leituras_estaveis = 0

        if time.monotonic() >= proximo_aviso:
            decorrido = timeout - max(0, int(prazo - time.monotonic()))
            print(
                f"Download da empresa {empresa} ainda não concluiu "
                f"({decorrido}s decorridos)."
            )
            proximo_aviso = time.monotonic() + 10

        time.sleep(1)

    raise TimeoutException(
        f"Download do arquivo da empresa {empresa} não foi concluído "
        f"em {timeout} segundos. Arquivos parciais: "
        f"{[arquivo.name for arquivo in downloads_parciais]}"
    )


driver = webdriver.Chrome(options=options)
wait = WebDriverWait(driver, 20)


def fechar_driver_ao_encerrar():
    try:
        driver.quit()
    except Exception:
        pass


atexit.register(fechar_driver_ao_encerrar)


def reforcar_foco_sap():
    # Não trocar de janela: isso perderia o contexto do iframe do SAP.
    try:
        driver.execute_cdp_cmd("Page.bringToFront", {})
    except WebDriverException as erro:
        print(f"Aviso: não foi possível ativar a aba SAP: {erro.msg}", flush=True)
    try:
        driver.execute_script("window.focus();")
    except WebDriverException as erro:
        print(f"Aviso: não foi possível solicitar foco SAP: {erro.msg}", flush=True)


def transferir_tipos_documento(empresa):
    seletor = (By.CSS_SELECTOR, '[role="button"][aria-label="Transferir (F8)"], [role="button"][title="Transferir (F8)"]')
    campo_janela = (By.ID, "M1:46:1:2B256:1[2,2]_c")

    def janela_fechada(navegador):
        try:
            return not any(
                elemento.is_displayed()
                for locator in (seletor, campo_janela)
                for elemento in navegador.find_elements(*locator)
            )
        except StaleElementReferenceException:
            return False

    for tentativa in range(1, 4):
        print(f"{empresa}: Transferindo tipos de documento (tentativa {tentativa}/3)...", flush=True)
        reforcar_foco_sap()
        try:
            if tentativa > 1 and janela_fechada(driver):
                break
            clicar_sap(seletor, f"{empresa}: transferir tipos de documento", timeout=15, via_javascript=(tentativa == 2), registrar=True, via_acoes=(tentativa == 3))
            WebDriverWait(driver, 12, poll_frequency=0.5).until(janela_fechada)
            break
        except TimeoutException:
            if tentativa == 3:
                raise TimeoutException("A janela de seleção múltipla não confirmou a transferência após 3 tentativas.")
            print("Transferência ainda não confirmada; tentando novamente.", flush=True)
    print(f"{empresa}: Tipos de documento transferidos! Janela fechada.", flush=True)


def clicar_sap(locator, descricao, timeout=30, via_javascript=False, registrar=False, via_acoes=False):
    reforcar_foco_sap()
    locators = locator if isinstance(locator, list) else [locator]
    prazo = time.monotonic() + timeout
    ultimo_erro = None

    while time.monotonic() < prazo:
        try:
            elementos = []
            for seletor in locators:
                try:
                    elementos.extend(driver.find_elements(*seletor))
                except StaleElementReferenceException:
                    continue

            botao = next(
                (
                    elemento for elemento in elementos
                    if elemento.is_displayed()
                    and elemento.is_enabled()
                    and elemento.get_attribute("aria-disabled") != "true"
                ),
                None
            )

            if botao is None:
                raise TimeoutException(
                    f"Elemento '{descricao}' ainda não está disponível."
                )

            driver.execute_script(
                "arguments[0].scrollIntoView({block: 'center'});",
                botao
            )
            reforcar_foco_sap()
            if registrar:
                print(f"{descricao}: botão identificado; id={botao.get_attribute('id')}; foco DOM={driver.execute_script('return document.hasFocus()')}", flush=True)
            try:
                if via_acoes:
                    ActionChains(driver).move_to_element(botao).click().perform()
                elif via_javascript:
                    driver.execute_script("arguments[0].click();", botao)
                else:
                    botao.click()
            except (
                ElementClickInterceptedException,
                ElementNotInteractableException,
            ):
                driver.execute_script("arguments[0].click();", botao)

            if registrar:
                print(f"{descricao}: clique enviado; aguardando confirmação.", flush=True)
            return
        except (
            ElementClickInterceptedException,
            ElementNotInteractableException,
            StaleElementReferenceException,
            TimeoutException,
        ) as erro:
            ultimo_erro = erro
            time.sleep(0.5)

    raise TimeoutException(
        f"Não foi possível clicar em '{descricao}' no SAP após "
        f"{timeout} segundos."
    ) from ultimo_erro


def enviar_valor(valor, campo_id):
    for tentativa in range(3):
        try:
            campo = wait.until(
                EC.element_to_be_clickable((By.ID, campo_id))
            )
            driver.execute_script(
                "arguments[0].scrollIntoView({block: 'center'});",
                campo
            )
            try:
                campo.click()
            except ElementClickInterceptedException:
                driver.execute_script(
                    "arguments[0].click();",
                    campo
                )
            campo.send_keys(valor)
            return
        except (
            ElementClickInterceptedException,
            ElementNotInteractableException,
            StaleElementReferenceException,
            TimeoutException,
        ):
            if tentativa < 2:
                time.sleep(0.5)
                continue
            raise


def clicar_quando_sap_pronto(locator):
    for tentativa in range(3):
        try:
            try:
                WebDriverWait(driver, 90, poll_frequency=0.5).until(
                    EC.invisibility_of_element_located(
                        (By.ID, "urPopupWindowBlockLayer")
                    )
                )
            except TimeoutException as erro:
                caminho_captura = pasta_manha / (
                    f"ERRO_SAP_BLOQUEADO_{datetime.now():%Y%m%d_%H%M%S}.png"
                )
                try:
                    driver.save_screenshot(str(caminho_captura))
                    print(
                        "Captura do SAP bloqueado salva em: "
                        f"{caminho_captura}"
                    )
                    textos_dialogo = driver.execute_script(
                        "return Array.from(document.querySelectorAll("
                        "'[role=dialog], .urPopupWindow'"
                        ")).filter(elemento => elemento.getClientRects().length)"
                        ".map(elemento => elemento.innerText.trim())"
                        ".filter(Boolean).join('\\n---\\n').slice(0, 2000);"
                    )
                    if textos_dialogo:
                        print(f"Texto do diálogo SAP: {textos_dialogo}")
                except Exception as erro_captura:
                    print(
                        "Não foi possível registrar a tela do SAP: "
                        f"{erro_captura}"
                    )
                raise TimeoutException(
                    "O SAP manteve a camada de bloqueio ativa por 90 segundos. "
                    "Consulte a captura de tela e o texto de diálogo registrados."
                ) from erro

            clicar_sap(locator, "comando SAP após desbloqueio", timeout=20)
            return
        except (
            ElementClickInterceptedException,
            StaleElementReferenceException,
        ):
            if tentativa == 2:
                raise
            time.sleep(0.5)


def marcar_bloqueio_compensacao():
    locator = (
        By.CSS_SELECTOR,
        'span[role="radio"][aria-label="Bloqueio de Compensação"]'
    )

    try:
        WebDriverWait(driver, 30, poll_frequency=0.5).until(
            EC.invisibility_of_element_located(
                (By.ID, "urPopupWindowBlockLayer")
            )
        )
    except TimeoutException:
        time.sleep(2)

    for tentativa in range(5):
        try:
            radio = wait.until(
                EC.visibility_of_element_located(locator)
            )
            if radio.get_attribute("aria-checked") == "true":
                print("Bloqueio de Compensação confirmado como marcado.")
                return

            driver.execute_script("arguments[0].click();", radio)
            WebDriverWait(driver, 30, poll_frequency=0.25).until(
                lambda driver_atual: driver_atual.find_element(
                    *locator
                ).get_attribute("aria-checked") == "true"
            )
            print("Bloqueio de Compensação confirmado como marcado.")
            return
        except StaleElementReferenceException:
            if tentativa == 4:
                raise
            time.sleep(0.5)
        except TimeoutException as erro:
            estado = "não confirmado"
            try:
                radio = driver.find_element(*locator)
                estado = str(radio.get_attribute("aria-checked"))
            except Exception:
                pass
            raise RuntimeError(
                "Não foi possível confirmar a seleção de Bloqueio de "
                f"Compensação no SAP (aria-checked={estado}). "
                "A consulta foi interrompida para evitar um relatório "
                "com filtro incorreto."
            ) from erro


def aguardar_campo_sap(locator, descricao):
    locators = locator if isinstance(locator, list) else [locator]

    def localizar_campo(driver_atual):
        for seletor in locators:
            try:
                for elemento in driver_atual.find_elements(*seletor):
                    if elemento.is_displayed() and elemento.is_enabled():
                        return elemento
            except StaleElementReferenceException:
                continue
        return False

    try:
        return WebDriverWait(
            driver,
            60,
            poll_frequency=0.5
        ).until(localizar_campo)
    except TimeoutException as erro:
        caminho_captura = pasta_manha / (
            f"ERRO_CAMPO_SAP_{datetime.now():%Y%m%d_%H%M%S}.png"
        )
        try:
            driver.save_screenshot(str(caminho_captura))
            texto_tela = driver.execute_script(
                "return document.body.innerText.slice(0, 2000);"
            )
            controles_visiveis = driver.execute_script(
                "return Array.from(document.querySelectorAll("
                "\"input, textarea, [role='textbox']\""
                ")).filter(elemento => elemento.getClientRects().length)"
                ".map(elemento => elemento.outerHTML.slice(0, 500))"
                ".slice(0, 30).join('\\n');"
            )
            print(f"Campo SAP não localizado: {descricao}")
            print(f"URL atual: {driver.current_url}")
            print(f"Captura da tela salva em: {caminho_captura}")
            if texto_tela:
                print(f"Texto visível na tela SAP: {texto_tela}")
            if controles_visiveis:
                print(f"Controles visíveis SAP: {controles_visiveis}")
        except Exception as erro_captura:
            print(f"Não foi possível registrar a tela do SAP: {erro_captura}")
        raise TimeoutException(
            f"O campo '{descricao}' não apareceu no SAP em 60 segundos. "
            "Consulte a captura e o texto da tela registrados."
        ) from erro


def preencher_campo_sap(locator, valor, descricao, timeout=30):
    locators = locator if isinstance(locator, list) else [locator]

    def localizar_campo(driver_atual):
        for seletor in locators:
            try:
                for elemento in driver_atual.find_elements(*seletor):
                    if elemento.is_displayed() and elemento.is_enabled():
                        return elemento
            except StaleElementReferenceException:
                continue
        return False

    ultimo_erro = None

    for tentativa in range(3):
        try:
            campo = WebDriverWait(
                driver,
                timeout,
                poll_frequency=0.25
            ).until(localizar_campo)
            driver.execute_script(
                "arguments[0].scrollIntoView({block: 'center'});",
                campo
            )
            campo.click()
            campo.clear()
            campo.send_keys(valor)
            WebDriverWait(driver, 5, poll_frequency=0.25).until(
                lambda driver_atual: (
                    (campo_atual := localizar_campo(driver_atual))
                    and campo_atual.get_attribute("value") == str(valor)
                )
            )
            print(f"Campo {descricao} preenchido e conferido.")
            return
        except (
            ElementClickInterceptedException,
            ElementNotInteractableException,
            StaleElementReferenceException,
            TimeoutException,
        ) as erro:
            ultimo_erro = erro
            if tentativa < 2:
                time.sleep(0.5)

    raise TimeoutException(
        f"Não foi possível preencher e confirmar o campo '{descricao}'."
    ) from ultimo_erro


def aguardar_resultado_sap(empresa, timeout=60):
    locator_visualizacao = (
        By.CSS_SELECTOR,
        'div[role="button"][title="Visualização (Ctrl+Shift+F10)"]'
    )
    frases_sem_dados = (
        "documentos não encontrados para o critério de seleção informado",
        "documentos nao encontrados para o criterio de selecao informado",
        "nenhum dado",
        "nenhum registro",
        "nenhum resultado",
        "não existem dados",
        "nao existem dados",
        "não foram encontrados dados",
        "nao foram encontrados dados",
        "não foram encontrados registros",
        "nao foram encontrados registros",
    )
    prazo = time.monotonic() + timeout

    while time.monotonic() < prazo:
        try:
            botoes = driver.find_elements(*locator_visualizacao)
            if any(botao.is_displayed() and botao.is_enabled() for botao in botoes):
                return True
        except StaleElementReferenceException:
            pass

        texto = driver.execute_script(
            "return document.body.innerText.toLocaleLowerCase();"
        )
        if any(frase in texto for frase in frases_sem_dados):
            print(
                f"Ausência de documentos confirmada pelo SAP para a empresa {empresa}."
            )
            caminho_evidencia = pasta_manha / (
                f"DOCUMENTOS_NAO_ENCONTRADOS_SAP_{empresa}_"
                f"{datetime.now():%Y%m%d_%H%M%S}.png"
            )
            try:
                if driver.save_screenshot(str(caminho_evidencia)):
                    print(f"Evidência salva em: {caminho_evidencia}")
                else:
                    print("Não foi possível salvar a evidência do SAP.")
            except Exception as erro_captura:
                print(f"Não foi possível salvar a evidência: {erro_captura}")
            return False

        time.sleep(0.25)

    caminho_captura = pasta_manha / (
    f"ERRO_RESULTADO_SAP_{empresa}_"
        f"{datetime.now():%Y%m%d_%H%M%S}.png"
    )
    try:
        driver.save_screenshot(str(caminho_captura))
        print(f"Captura da tela SAP salva em: {caminho_captura}")
        print(f"URL atual do SAP: {driver.current_url}")
    except Exception as erro_captura:
        print(f"Não foi possível registrar a tela do SAP: {erro_captura}")

    raise TimeoutException(
        f"O SAP não apresentou a tela de resultados nem uma mensagem "
        f"explícita de ausência de dados para a empresa {empresa} "
        f"em {timeout} segundos."
    )


driver.maximize_window()

driver.get(
    "https://sapprd.hec.icatuseguros.com.br/sap/bc/ui2/flp#Shell-home"
)

driver.execute_script("document.body.style.zoom='60%'")


# ============================================================
# LOGIN SAP
# ============================================================
clicar_sap(
    (By.CLASS_NAME, "urBtnCnt"),
    "avançar na tela inicial"
)

try:
    estado_login = WebDriverWait(driver, 30).until(
        EC.any_of(
            EC.element_to_be_clickable((By.ID, "i0116")),
            EC.element_to_be_clickable((By.ID, "i0118")),
            EC.element_to_be_clickable((
                By.CSS_SELECTOR,
                'a[href*="sap-ui2-tcode=ZCD011"]'
            ))
        )
    )
except TimeoutException as erro:
    print(
        "Não foi possível identificar a tela de autenticação do SAP. "
        f"Título: {driver.title!r}; URL: {driver.current_url}"
    )
    caminho_captura = pasta_manha / (
        f"ERRO_LOGIN_{datetime.now():%Y%m%d_%H%M%S}.png"
    )
    try:
        driver.save_screenshot(str(caminho_captura))
        print(f"Captura da tela salva em: {caminho_captura}")
    except Exception as erro_captura:
        print(f"Não foi possível salvar a captura: {erro_captura}")
    raise RuntimeError(
        "O portal não apresentou o campo de e-mail, o campo de senha "
        "nem a página inicial do SAP. Consulte o título, a URL e a captura "
        "registrados acima."
    ) from erro

if estado_login.get_attribute("id") == "i0116":
    input_email = estado_login
    input_email.send_keys(email)

    clicar_sap(
        (By.ID, "idSIButton9"),
        "avançar após informar o e-mail"
    )

    estado_login = wait.until(
        EC.element_to_be_clickable((By.ID, "i0118"))
    )

if estado_login.get_attribute("id") == "i0118":
    input_senha = estado_login
    input_senha.send_keys(senha)

    clicar_sap(
        (By.ID, "idSIButton9"),
        "avançar após informar a senha"
    )

    try:
        wait.until(
            EC.invisibility_of_element_located((By.ID, "i0118"))
        )
    except TimeoutException as erro:
        raise RuntimeError("Senha recusada pelo SAP.") from erro

    clicar_sap(
        (By.ID, "idSIButton9"),
        "confirmar sessão autenticada"
    )
else:
    print("Sessão SAP já autenticada; seguindo sem novo login.")


# ============================================================
# ABRIR ZCD011 - EMPRESA 1010
# ============================================================

inicio_empresa_sap = time.perf_counter()

clicar_sap(
    (
        By.CSS_SELECTOR,
        'a[href*="sap-ui2-tcode=ZCD011"]'
    ),
    "abrir transação ZCD011"
)

wait.until(
    EC.frame_to_be_available_and_switch_to_it(
        (By.ID, "application-Shell-startGUI-iframe")
    )
)

driver.execute_script(
    "document.body.style.zoom='60%'"
)


# ============================================================
# PREENCHER PARÂMETROS
# ============================================================
preencher_campo_sap(
    [
        (By.CSS_SELECTOR, 'input[title="Empresa"]'),
        (By.CSS_SELECTOR, 'input[aria-label*="Empresa"]'),
        (
            By.XPATH,
            "//*[self::label or self::span][normalize-space(.)='Empresa:' "
            "or normalize-space(.)='Empresa:*' or normalize-space(.)='Empresa']"
            "/following::*[self::input or @role='textbox'][1]"
        ),
    ],
    EMPRESA,
    f"Empresa {EMPRESA}"
)

preencher_campo_sap(
    [
        (By.CSS_SELECTOR, 'input[title="Tipo de documento"]'),
        (By.CSS_SELECTOR, 'input[aria-label*="Tipo de Documento"]'),
        (
            By.XPATH,
            "//*[self::label or self::span][normalize-space(.)='Tipo de Documento:' "
            "or normalize-space(.)='Tipo de Documento:*' "
            "or normalize-space(.)='Tipo de documento:']"
            "/following::*[self::input or @role='textbox'][1]"
        ),
    ],
    "56",
    "Tipo de Documento"
)


preencher_campo_sap(
    (By.CSS_SELECTOR, 'input[lsdata*="S_BUDAT-LOW"]'),
    DATA_INICIAL,
    "Data inicial"
)


preencher_campo_sap(
    (By.CSS_SELECTOR, 'input[lsdata*="S_BUDAT-HIGH"]'),
    DATA_FINAL,
    "Data final"
)


preencher_campo_sap(
    (By.CSS_SELECTOR, 'input[lsdata*="S_FAEDN-LOW"]'),
    DATA_INICIAL,
    "Vencimento inicial"
)


preencher_campo_sap(
    (By.CSS_SELECTOR, 'input[lsdata*="S_FAEDN-HIGH"]'),
    DATA_FINAL,
    "Vencimento final"
)


# ============================================================
# SELEÇÃO MÚLTIPLA
# ============================================================
clicar_sap(
    (By.ID, "M0:46:::19:78"),
    "abrir seleção múltipla de tipos de documento"
)

tipos_documento = (
    ["62", "65", "79", "63"]
    if EMPRESA == "1010"
    else ["62", "65", "63"]
)


for i, valor in enumerate(tipos_documento):

    campo_id = (
        f"M1:46:1:2B256:1[{i + 2},2]_c"
    )

    enviar_valor(valor, campo_id)

    print(
        f"Tipo {valor} preenchido!"
    )


# TRANSFERIR

transferir_tipos_documento(EMPRESA)


# ============================================================
# BLOQUEIO DE COMPENSAÇÃO
# ============================================================

marcar_bloqueio_compensacao()


# ============================================================
# EXECUTAR RELATÓRIO
# ============================================================
clicar_quando_sap_pronto(
    (
        By.CSS_SELECTOR,
        'div[role="button"][title=" (F8)"]'
    )
)


print("Relatório executado!")

# ============================================================
# EXPORTAR EXCEL - EMPRESA 1010
# ============================================================

def exportar_pelo_menu(empresa):
    lista = (By.CSS_SELECTOR, '[role="button"][title="Lista"]')
    exportar = (By.CSS_SELECTOR, '[role="menuitem"][aria-label="Exportar"]')
    planilha = (By.CSS_SELECTOR, '[role="menuitem"][aria-label="Planilha eletrônica..."]')
    exportar_para = (By.CSS_SELECTOR, '[role="button"][title="Exportar dados (Shift+F8)"]')
    ok = (By.ID, "UpDownDialogChoose")

    def disponivel(locator):
        def localizar(navegador):
            for elemento in navegador.find_elements(*locator):
                try:
                    if (elemento.is_displayed() and elemento.is_enabled()
                            and elemento.get_attribute("aria-disabled") != "true"):
                        return elemento
                except StaleElementReferenceException:
                    continue
            return False
        return localizar

    def aguardar(locator, descricao, timeout=15):
        return WebDriverWait(driver, timeout, poll_frequency=0.25).until(
            disponivel(locator), message=f"SAP: {descricao} não disponível")

    def clicar_e_confirmar(origem, destino, descricao):
        for tentativa in range(1, 4):
            if disponivel(destino)(driver):
                return
            print(f"{empresa}: {descricao} (tentativa {tentativa}/3)...", flush=True)
            try:
                clicar_sap(origem, descricao, timeout=10,
                           via_javascript=(tentativa == 2))
                aguardar(destino, f"confirmação de {descricao}", timeout=10)
                return
            except TimeoutException:
                if tentativa == 3:
                    raise
        
    arquivos_anteriores = capturar_estado_exports()
    try:
        clicar_e_confirmar(lista, exportar, "Abrir Lista")
        for tentativa in range(1, 4):
            if disponivel(planilha)(driver):
                break
            print(f"{empresa}: Abrir submenu Exportar (tentativa {tentativa}/3)...", flush=True)
            try:
                if not disponivel(exportar)(driver):
                    clicar_e_confirmar(lista, exportar, "Reabrir Lista")
                elemento = aguardar(exportar, "Exportar")
                ActionChains(driver).move_to_element(elemento).perform()
                aguardar(planilha, "Planilha eletrônica", timeout=8)
                break
            except (TimeoutException, StaleElementReferenceException):
                if tentativa == 3:
                    raise
        clicar_e_confirmar(planilha, exportar_para, "Selecionar Planilha eletrônica")
        clicar_e_confirmar(exportar_para, ok, "Exportar para...")
        print(f"{empresa}: Confirmar OK para download...", flush=True)
        # Não repetir a confirmação final automaticamente: pode duplicar o download.
        clicar_sap(ok, "OK para baixar", timeout=20)
        return aguardar_download_exportacao(arquivos_anteriores, empresa)
    except Exception:
        try:
            caminho = pasta_manha / f"ERRO_MENU_EXPORTACAO_{empresa}_{datetime.now():%Y%m%d_%H%M%S}.png"
            driver.save_screenshot(str(caminho))
            print(f"Evidência de falha na exportação: {caminho}", flush=True)
        except Exception:
            pass
        raise


def exportar_relatorio_1010():

    resultado = aguardar_resultado_sap(EMPRESA, timeout=60)

    if not resultado:
        print(f"NÃO HÁ DOCUMENTOS NA EMPRESA {EMPRESA}")
        print("Aguardando 5 segundos...")
        time.sleep(5)
        return None

    arquivo_exportado = exportar_pelo_menu(EMPRESA)
    print(f"Download concluído: {arquivo_exportado.name}")
    return arquivo_exportado


arquivo_exportado_1010 = exportar_relatorio_1010()
print(f"Tempo SAP empresa {EMPRESA}: {time.perf_counter()-inicio_empresa_sap:.2f}s", flush=True)

if len(EMPRESAS) == 1:
    print(
        f"Execução somente da empresa {EMPRESA}; "
        "segunda consulta SAP não será executada."
    )
    if arquivo_exportado_1010 is None:
        print("Nenhum documento disponível para pagamento nas empresas selecionadas.")
    driver.quit()
    print("Navegador fechado.")
    raise SystemExit(0)

# ============================================================
# VOLTAR PARA HOME
# ============================================================

inicio_empresa_sap = time.perf_counter()
print("Iniciando retorno à ZCD011 para a empresa 1013...")
ultimo_erro = None
for tentativa in range(1, 4):
    try:
        driver.switch_to.default_content()
        driver.get("https://sapprd.hec.icatuseguros.com.br/sap/bc/ui2/flp#Shell-home")
        driver.refresh()
        clicar_sap((By.CSS_SELECTOR, 'a[href*="sap-ui2-tcode=ZCD011"]'),
                   "reabrir transação ZCD011", timeout=60)
        WebDriverWait(driver, 60).until(
            EC.frame_to_be_available_and_switch_to_it(
                (By.ID, "application-Shell-startGUI-iframe")
            )
        )
        print("Iframe da ZCD011 localizado.", flush=True)
        driver.execute_script("document.body.style.zoom='60%'")
        print("Zoom ajustado para 60%. Iniciando preenchimento da empresa 1013.", flush=True)
        print("ZCD011 aberto novamente!")
        break
    except Exception as erro:
        ultimo_erro = erro
        print(f"Falha ao reabrir ZCD011 (tentativa {tentativa}/3): {erro}")
        time.sleep(2)
else:
    driver.switch_to.default_content()
    driver.save_screenshot(str(pasta_manha / "ERRO_REABRIR_ZCD011.png"))
    raise RuntimeError("Não foi possível reabrir ZCD011 para 1013.") from ultimo_erro

# ============================================================
# PREENCHER PARÂMETROS - EMPRESA 1013
# ============================================================

preencher_campo_sap(
    [
        (By.CSS_SELECTOR, 'input[title="Empresa"]'),
        (By.CSS_SELECTOR, 'input[aria-label*="Empresa"]'),
        (
            By.XPATH,
            "//*[self::label or self::span][normalize-space(.)='Empresa:' "
            "or normalize-space(.)='Empresa:*' or normalize-space(.)='Empresa']"
            "/following::*[self::input or @role='textbox'][1]"
        ),
    ],
    "1013",
    "Empresa 1013"
)


preencher_campo_sap(
    [
        (By.CSS_SELECTOR, 'input[title="Tipo de documento"]'),
        (By.CSS_SELECTOR, 'input[aria-label*="Tipo de Documento"]'),
        (
            By.XPATH,
            "//*[self::label or self::span][normalize-space(.)='Tipo de Documento:' "
            "or normalize-space(.)='Tipo de Documento:*' "
            "or normalize-space(.)='Tipo de documento:']"
            "/following::*[self::input or @role='textbox'][1]"
        ),
    ],
    "56",
    "Tipo de Documento"
)


preencher_campo_sap(
    (By.CSS_SELECTOR, 'input[lsdata*="S_BUDAT-LOW"]'),
    DATA_INICIAL,
    "Data inicial 1013"
)


preencher_campo_sap(
    (By.CSS_SELECTOR, 'input[lsdata*="S_BUDAT-HIGH"]'),
    DATA_FINAL,
    "Data final 1013"
)


preencher_campo_sap(
    (By.CSS_SELECTOR, 'input[lsdata*="S_FAEDN-LOW"]'),
    DATA_INICIAL,
    "Vencimento inicial 1013"
)


preencher_campo_sap(
    (By.CSS_SELECTOR, 'input[lsdata*="S_FAEDN-HIGH"]'),
    DATA_FINAL,
    "Vencimento final 1013"
)


# ============================================================
# SELEÇÃO MÚLTIPLA
# ============================================================

clicar_sap(
    (By.ID, "M0:46:::19:78"),
    "abrir seleção múltipla de tipos de documento"
)


tipos_documento = [
    "62",
    "65",
    "63"
]


for i, valor in enumerate(tipos_documento):

    campo_id = (
        f"M1:46:1:2B256:1[{i + 2},2]_c"
    )

    enviar_valor(valor, campo_id)

    print(
        f"Tipo {valor} preenchido!"
    )


# TRANSFERIR

transferir_tipos_documento("1013")

# ============================================================
# BLOQUEIO DE COMPENSAÇÃO
# ============================================================

marcar_bloqueio_compensacao()


# ============================================================
# EXECUTAR RELATÓRIO
# ============================================================

clicar_quando_sap_pronto(
    (
        By.CSS_SELECTOR,
        'div[role="button"][title=" (F8)"]'
    )
)


print("Relatório 1013 executado!")

# ============================================================
# EXPORTAR EXCEL - EMPRESA 1013
# ============================================================

def exportar_relatorio_1013():
    resultado = aguardar_resultado_sap("1013", timeout=60)

    if not resultado:
        print("NÃO HÁ DOCUMENTOS NA EMPRESA 1013")
        print("Aguardando 5 segundos...")
        time.sleep(5)
        return None

    arquivo_exportado = exportar_pelo_menu("1013")
    print(f"Excel da empresa 1013 exportado: {arquivo_exportado.name}")
    return arquivo_exportado


arquivo_exportado_1013 = exportar_relatorio_1013()
print(f"Tempo SAP empresa 1013: {time.perf_counter()-inicio_empresa_sap:.2f}s", flush=True)

if arquivo_exportado_1010 is None and arquivo_exportado_1013 is None:
    print("Nenhum documento disponível para pagamento nas empresas selecionadas.")

# ============================================================
# FINALIZAR
# ============================================================

print("Consultas SAP concluídas. Fechando o navegador automaticamente...")
driver.quit()
print("Navegador fechado.")