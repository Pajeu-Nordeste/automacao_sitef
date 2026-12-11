# Lê o modo do relatório informado na linha de comando.
import argparse
# Lê credenciais SiTef e caminhos das variáveis de ambiente.
import os
# Interpreta avisos do portal e rótulos do diálogo NPS.
import re
# Move relatórios baixados para a pasta compartilhada.
import shutil
# Registra erros para o pipeline.
import sys
# Controla esperas pelo carregamento do portal e seus controles.
import time
# Normaliza acentos dos botões do diálogo NPS.
import unicodedata
# Calcula o período do relatório de ontem.
from datetime import date, timedelta
# Monta caminhos dos perfis e arquivos do relatório.
from pathlib import Path
# Tipa o aviso de expiração, que pode não ser encontrado.
from typing import Optional

# Carrega URL do portal, contas e demais configurações do projeto.
from dotenv import load_dotenv
# Envia alertas de expiração de senha ao chat do projeto.
from .telegram_notifier import enviar_mensagem
# Fornece controles de navegador para automatizar o portal SiTef.
from playwright.sync_api import (
    # Identifica falhas de navegação antes das tentativas limitadas.
    Error as PlaywrightError,
    # Tipa localizadores de controles do portal.
    Locator,
    # Tipa a página SiTef controlada pela automação.
    Page,
    # Identifica esperas expiradas por elementos do portal.
    TimeoutError as PlaywrightTimeoutError,
    # Inicia o Chromium usado para acessar as contas SiTef.
    sync_playwright,
    # Confirma datas e abas selecionadas no formulário.
    expect,
)


PASTA_PROJETO = Path(__file__).resolve().parents[1]
load_dotenv(PASTA_PROJETO / ".env")

URL_SITEF = os.getenv(
    "URL_SITEF", "https://sitefexpress1.softwareexpress.com.br/sitefweb"
).strip()
CAMINHO_CHROME = os.getenv("CAMINHO_CHROME", "").strip()


CAMINHO_PERFIL = Path(
    os.getenv("CAMINHO_PERFIL")
    or os.path.join(
        os.getenv("LOCALAPPDATA", os.path.expanduser("~")),
        "AutomacaoSiTef",
        "chrome_perfil",
    )
)
DIRETORIO_DOWNLOADS = Path(
    os.getenv("DIRETORIO_DOWNLOADS") or os.path.join(os.path.expanduser("~"), "Downloads")
)
PASTA_DESTINO = Path(
    os.getenv("PASTA_DESTINO") or r"\\10.1.10.100\arquivos\registrossitef"
)
TENTATIVAS_NAVEGACAO = 3
TENTATIVAS_LOCALIZAR_LOGIN = 2
ESPERA_RETRY_MS = 2_000

CONTAS = ("USU_PJEU", "USU_ACM")
ROTULOS_CONTA = {"USU_PJEU": "PJEU", "USU_ACM": "ACM"}
# O portal pode incluir IDs dinâmicos da tabela e a ordem das linhas pode mudar.
# O sufixo identifica o botão de download em qualquer linha da tabela.
SELETOR_BOTAO_DOWNLOAD = "[id$='btnDownloadArquivo']"
SELETOR_ABA_DETALHES = (
    "#idFormularioRelatorioTransacoesResult\\:tabResult\\:tabDetalhes_header"
)
SELETOR_BOTAO_GERAR_ARQUIVO = (
    "#idFormularioRelatorioTransacoesResult\\:tabResult\\:listaTela\\:listaTela\\:salvar"
)
SELETOR_XLSX = (
    "button[title*='xls' i], a[title*='xls' i], input[title*='xls' i], "
    "[role='button'][title*='xls' i], button[aria-label*='xls' i], "
    "a[aria-label*='xls' i], img[alt*='xls' i], input[value*='xls' i], "
    "img[src*='xls' i], button[title*='excel' i], a[title*='excel' i], "
    "input[title*='excel' i], [role='button'][title*='excel' i], "
    "button[aria-label*='excel' i], a[aria-label*='excel' i], "
    "img[alt*='excel' i], img[src*='excel' i]"
)

def aguardar_locator(page: Page, seletor: str, descricao: str, timeout: int = 30) -> Locator:
    """Localiza controles visíveis e habilitados, inclusive em iframes."""
    limite = time.monotonic() + timeout
    while time.monotonic() < limite:
        for frame in page.frames:
            localizadores = frame.locator(seletor)
            for indice in range(localizadores.count()):
                elemento = localizadores.nth(indice)
                if elemento.is_visible() and elemento.is_enabled():
                    return elemento
        page.wait_for_timeout(250)
    raise PlaywrightTimeoutError(
        f"Não encontrei um elemento visível e habilitado para {descricao} "
        f"após {timeout} segundos (seletor: {seletor})."
    )

def localizar_campos_login(page: Page, timeout: int = 45) -> tuple[Locator, Locator]:
    """Encontra usuário e senha no mesmo frame do formulário OAuth do SiTef."""
    limite = time.monotonic() + timeout
    while time.monotonic() < limite:
        for frame in page.frames:
            senhas = frame.locator("input[type='password']")
            campos = frame.locator("input:not([type='hidden'])")
            for indice_senha in range(senhas.count()):
                senha = senhas.nth(indice_senha)
                if not senha.is_visible() or not senha.is_enabled():
                    continue
                for indice_campo in range(campos.count()):
                    usuario = campos.nth(indice_campo)
                    tipo = usuario.get_attribute("type")
                    if (
                        tipo not in ("submit", "button", "checkbox", "password")
                        and usuario.is_visible()
                        and usuario.is_enabled()
                    ):
                        return usuario, senha
        page.wait_for_timeout(250)
    raise PlaywrightTimeoutError(
        "Não encontrei campos de usuário e senha na página nem nos iframes."
    )


def navegar_para_sitef(page: Page) -> None:
    """Abre o portal e repete somente a navegação em caso de falha transitória."""
    for tentativa in range(1, TENTATIVAS_NAVEGACAO + 1):
        try:
            page.goto(URL_SITEF, wait_until="domcontentloaded", timeout=60_000)
            return
        except PlaywrightError:
            if tentativa == TENTATIVAS_NAVEGACAO:
                raise
            print(
                f"Falha ao abrir o portal; nova tentativa "
                f"{tentativa + 1}/{TENTATIVAS_NAVEGACAO}."
            )
            page.wait_for_timeout(ESPERA_RETRY_MS * tentativa)


def menu_principal_visivel(page: Page, timeout: int = 3) -> bool:
    """Indica se a sessão atual já chegou ao menu autenticado do SiTef."""
    try:
        aguardar_locator(page, 'img[alt="grafico"]', "menu principal", timeout)
    except PlaywrightTimeoutError:
        return False
    return True


def autenticar(page: Page, usuario_env: str) -> None:
    """Reutiliza a sessão da conta ou autentica com as credenciais do .env."""
    if menu_principal_visivel(page, timeout=10):
        print("Sessão SiTef já autenticada.")
        return

    sufixo = "ACM" if usuario_env == "USU_ACM" else "PJEU"
    usuario = os.getenv(usuario_env, "").strip()
    senha = os.getenv(f"PASS_{sufixo}") or os.getenv("PASS")
    if not usuario or not senha:
        raise RuntimeError(
            f"Configure {usuario_env} e PASS_{sufixo} (ou PASS) no arquivo .env."
        )

    for tentativa in range(1, TENTATIVAS_LOCALIZAR_LOGIN + 1):
        try:
            campo_usuario, campo_senha = localizar_campos_login(page)
            break
        except PlaywrightTimeoutError:
            if menu_principal_visivel(page):
                print("Sessão SiTef já autenticada.")
                return
            if tentativa == TENTATIVAS_LOCALIZAR_LOGIN:
                raise
            # Recarregar evita repetir credenciais ou ações do relatório.
            print(
                "Campos de login não apareceram; recarregando o portal "
                "antes de tentar novamente."
            )
            page.wait_for_timeout(ESPERA_RETRY_MS)
            navegar_para_sitef(page)
            if menu_principal_visivel(page, timeout=10):
                print("Sessão SiTef já autenticada.")
                return

    campo_usuario.fill(usuario)
    campo_senha.fill(senha)
    campo_senha.press("Enter")
    aguardar_locator(
        page,
        'img[alt="grafico"]',
        "menu principal após o login",
        timeout=60,
    )
    print("Login concluído.")

def ler_dias_para_expirar(
    page: Page, timeout: int = 10
) -> Optional[int]:
    """Extrai dos avisos do portal quantos dias faltam para a senha expirar."""
    padroes = (
        re.compile(
            r"\bsenha\b.{0,100}?\b(?:expir\w*|venc\w*)\b"
            r".{0,60}?(\d+)\s*dias?\b",
            re.IGNORECASE | re.DOTALL,
        ),
        re.compile(
            r"(\d+)\s*dias?\b.{0,100}?\b(?:para|até)\b"
            r".{0,40}?\bsenha\b.{0,40}?\b(?:expir\w*|venc\w*)\b",
            re.IGNORECASE | re.DOTALL,
        ),
    )
    limite = time.monotonic() + timeout

    while time.monotonic() < limite:
        for frame in page.frames:
            corpo = frame.locator("body")
            if not corpo.count():
                continue
            try:
                texto = corpo.inner_text(timeout=500)
            except PlaywrightTimeoutError:
                continue

            for padrao in padroes:
                resultado = padrao.search(texto)
                if resultado:
                    return int(resultado.group(1))

        page.wait_for_timeout(250)

    print(
        "Aviso: não encontrei um contador de expiração da senha "
        "que pudesse interpretar."
    )
    return None

def abrir_pagina_downloads(page: Page) -> Locator:
    """Dispensa um NPS opcional e abre a lista de arquivos para download."""
    fechar_dialogo_nps(page)
    icone_download = aguardar_locator(page, 'img[alt="download"]', "ícone Downloads")
    icone_download.hover()
    aguardar_locator(
        page, "text=Download de Arquivos", "submenu Download de Arquivos"
    ).click()
    return aguardar_locator(
        page,
        SELETOR_BOTAO_DOWNLOAD,
        "botão de download de um arquivo disponível",
        timeout=60,
    )

def fechar_dialogo_nps(page: Page) -> None:
    """Fecha o NPS se existir; prioriza adiá-lo e nunca envia uma avaliação."""
    rotulos_adiar = (
        "lembrar depois",
        "remind me later",
    )
    rotulos_dispensa = (
        "fechar",
        "close",
        "cancelar",
        "cancel",
        "agora nao",
        "not now",
        "mais tarde",
        "nao obrigado",
        "no thanks",
        "nao quero avaliar",
        "nao desejo responder",
        "pular",
        "skip",
        *rotulos_adiar,
    )

    def normalizar_rotulo(rotulo: str) -> str:
        """Padroniza o texto dos botões do NPS antes de compará-los."""
        rotulo = unicodedata.normalize("NFKD", rotulo)
        rotulo = "".join(
            caractere
            for caractere in rotulo
            if not unicodedata.combining(caractere)
        )
        return re.sub(r"\s+", " ", rotulo).strip().casefold()

    for frame in page.frames:
        mascara = frame.locator("#dialogNps_modal")
        if not mascara.count() or not mascara.is_visible():
            continue

        dialogo = frame.locator("#dialogNps")
        botao_adiar = None
        botao_dispensa = None
        controles = dialogo.locator(
            "button:visible, a:visible, "
            "input[type='button']:visible, input[type='submit']:visible"
        )
        for indice in range(controles.count()):
            candidato = controles.nth(indice)
            if not candidato.is_enabled():
                continue
            rotulo = normalizar_rotulo(
                candidato.get_attribute("aria-label")
                or candidato.get_attribute("title")
                or candidato.get_attribute("value")
                or candidato.inner_text(timeout=500)
            )
            if any(
                rotulo == permitido
                or rotulo.startswith(f"{permitido} ")
                for permitido in rotulos_adiar
            ):
                botao_adiar = candidato
                break
            if botao_dispensa is None and any(
                rotulo == permitido
                or rotulo.startswith(f"{permitido} ")
                for permitido in rotulos_dispensa
            ):
                botao_dispensa = candidato

        botao_titulo = dialogo.locator(".ui-dialog-titlebar-close").first
        # O botão adia a pesquisa sem enviar uma avaliação.
        if botao_adiar is not None:
            botao_adiar.click(timeout=5_000)
        elif botao_dispensa is not None:
            botao_dispensa.click(timeout=5_000)
        elif botao_titulo.count() and botao_titulo.is_visible():
            botao_titulo.click(timeout=5_000)
        else:
            page.keyboard.press("Escape")

        try:
            mascara.wait_for(state="hidden", timeout=10_000)
        except PlaywrightTimeoutError:
            page.keyboard.press("Escape")
            try:
                mascara.wait_for(state="hidden", timeout=5_000)
            except PlaywrightTimeoutError as erro:
                botoes_visiveis = dialogo.locator("button:visible, a:visible")
                rotulos = []
                for indice in range(botoes_visiveis.count()):
                    botao = botoes_visiveis.nth(indice)
                    rotulo = (
                        botao.get_attribute("aria-label")
                        or botao.get_attribute("title")
                        or botao.inner_text(timeout=500)
                    ).strip()
                    if rotulo:
                        rotulos.append(rotulo)
                detalhes = ", ".join(rotulos) if rotulos else "nenhum botão visível"
                raise RuntimeError(
                    "O diálogo NPS do SiTef continuou bloqueando a página "
                    f"após tentar dispensá-lo ({detalhes})."
                ) from erro
        print("Diálogo NPS do SiTef fechado.")
        return

def gerar_relatorio_ontem(page: Page, ontem: str) -> None:
    """Pesquisa o período informado no SiTef e solicita a exportação em XLSX."""
    fechar_dialogo_nps(page)
    aguardar_locator(page, 'img[alt="grafico"]', "menu Transações").hover()
    aguardar_locator(
        page, "#linkRelatorioTransacoes", "link do relatório de transações"
    ).click()

    campo_data_inicial = aguardar_locator(
        page,
        "#idFormularioRelatorioTransacoes\\:periodo\\:idDataInicial_input",
        "data inicial do relatório",
    )
    campo_data_final = aguardar_locator(
        page,
        "#idFormularioRelatorioTransacoes\\:periodo\\:idDataFinal_input",
        "data final do relatório",
    )
    for campo, valor in (
        (campo_data_inicial, f"{ontem} 00:00:00"),
        (campo_data_final, f"{ontem} 23:59:59"),
    ):
        campo.click()
        campo.press("Control+A")
        campo.type(valor, delay=50)
        campo.press("Tab")
        expect(campo).to_have_value(valor, timeout=5_000)
    print(f"Período confirmado: {ontem}, das 00:00:00 às 23:59:59.")

    aguardar_locator(
        page,
        "#idFormularioRelatorioTransacoes\\:btnPesquisar",
        "botão de pesquisa",
    ).click()

    aba_detalhes = aguardar_locator(
        page, SELETOR_ABA_DETALHES, "aba Detalhes", timeout=60
    )
    aba_detalhes.click()
    expect(aba_detalhes).to_have_attribute("aria-selected", "true", timeout=10_000)

    aguardar_locator(
        page, SELETOR_BOTAO_GERAR_ARQUIVO, "botão para gerar o arquivo"
    ).click()
    aguardar_locator(
        page,
        "text=Usar colunas pré-configuradas",
        "opção de colunas pré-configuradas",
    ).click()
    aguardar_locator(page, SELETOR_XLSX, "opção de exportação XLSX").click()
    print("Geração do arquivo XLSX solicitada.")

def caminho_disponivel(pasta: Path, nome: str) -> Path:
    """Escolhe um nome livre para não sobrescrever downloads anteriores."""
    candidato = pasta / nome
    contador = 1
    while candidato.exists():
        candidato = pasta / f"{Path(nome).stem} ({contador}){Path(nome).suffix}"
        contador += 1
    return candidato

def baixar_e_mover(page: Page, usuario_env: str) -> Path:
    """Baixa o XLSX de detalhes, arquiva-o e registra a conta no manifesto."""
    botao_baixar = abrir_pagina_downloads(page)
    with page.expect_download(timeout=180_000) as evento_download:
        botao_baixar.click()

    download = evento_download.value
    nome = Path(download.suggested_filename).name
    if "TRANSACOES_DETALHES" not in nome.upper() or not nome.lower().endswith(".xlsx"):
        raise RuntimeError(
            f"O portal baixou '{nome}', que não parece ser o XLSX de detalhes esperado."
        )
    rotulo = ROTULOS_CONTA.get(usuario_env)
    if not rotulo:
        raise ValueError(f"Conta sem diretório de destino configurado: {usuario_env}")

    DIRETORIO_DOWNLOADS.mkdir(parents=True, exist_ok=True)
    arquivo_local = caminho_disponivel(DIRETORIO_DOWNLOADS, nome)
    download.save_as(str(arquivo_local))

    try:
        PASTA_DESTINO.mkdir(parents=True, exist_ok=True)
    except OSError as erro:
        raise RuntimeError(
            f"Não foi possível acessar a pasta de destino {PASTA_DESTINO}: {erro}"
        ) from erro

    arquivo_destino = caminho_disponivel(PASTA_DESTINO, arquivo_local.name)
    shutil.move(str(arquivo_local), str(arquivo_destino))
    manifesto_downloads = os.getenv("SITEF_MANIFEST_DOWNLOADS")
    if manifesto_downloads:
        with Path(manifesto_downloads).open("a", encoding="utf-8") as arquivo_manifesto:
            arquivo_manifesto.write(f"{rotulo}\t{arquivo_destino}\n")
    print(f"Arquivo de {usuario_env} movido para: {arquivo_destino}")
    return arquivo_destino

def processar_conta(playwright, usuario_env: str, modo: str, ontem: str) -> None:
    """Processa uma conta com seu perfil Chromium e arquiva o relatório baixado."""
    sufixo = "_acm" if usuario_env == "USU_ACM" else "_pjeu"
    perfil = CAMINHO_PERFIL.with_name(CAMINHO_PERFIL.name + sufixo)
    perfil.mkdir(parents=True, exist_ok=True)

    opcoes = {
        "user_data_dir": str(perfil),
        "headless": True,
        "accept_downloads": True,
        "viewport": {"width": 1920, "height": 1080},
        "args": ["--no-first-run", "--no-default-browser-check"],
    }
    if CAMINHO_CHROME:
        caminho_chrome = Path(CAMINHO_CHROME)
        if not caminho_chrome.is_file():
            raise FileNotFoundError(f"CAMINHO_CHROME não existe: {caminho_chrome}")
        opcoes["executable_path"] = str(caminho_chrome)

    print(f"\nIniciando processamento de {usuario_env}.")
    contexto = playwright.chromium.launch_persistent_context(**opcoes)
    try:
        pagina = contexto.pages[0] if contexto.pages else contexto.new_page()
        navegar_para_sitef(pagina)
        autenticar(pagina, usuario_env)

        dias_para_expirar = ler_dias_para_expirar(pagina)
        if dias_para_expirar is not None:
            print(
                f"Senha de {usuario_env}: {dias_para_expirar} dias "
                "até a expiração."
            )
            if dias_para_expirar in {26, 15, 7, 3, 1, 0}:
                if dias_para_expirar == 0:
                    prazo = "hoje"
                elif dias_para_expirar == 1:
                    prazo = "em 1 dia"
                else:
                    prazo = f"em {dias_para_expirar} dias"
                enviar_mensagem(
                    f"A senha da conta {usuario_env} expira {prazo}."
                )

        if modo == "1":
            gerar_relatorio_ontem(pagina, ontem)
            print(f"Baixando relatório gerado de {ontem}...")
        else:
            print(f"Baixando arquivo existente para {usuario_env}...")
        baixar_e_mover(pagina, usuario_env)
        print(f"Processamento de {usuario_env} concluído.")
    finally:
        contexto.close()

def escolher_modo() -> str:
    """Obtém o modo pelo argumento do agendador ou por pergunta interativa."""
    parser = argparse.ArgumentParser(description="Automação de downloads do portal SiTef.")
    parser.add_argument(
        "modo",
        nargs="?",
        choices=("1", "2"),
        help="1: gerar e baixar relatório de ontem; 2: baixar arquivo existente",
    )
    modo = parser.parse_args().modo
    if modo:
        return modo

    print("Escolha o modo:")
    print("1. Gerar e baixar o relatório de ontem")
    print("2. Baixar arquivos existentes")
    modo = input("Digite 1 ou 2: ").strip()
    if modo not in {"1", "2"}:
        raise ValueError("Opção inválida. Execute novamente e escolha 1 ou 2.")
    return modo

def main() -> None:
    """Processa PJEU e ACM em sequência e registra falhas para o pipeline."""
    try:
        if not URL_SITEF:
            raise ValueError("Configure URL_SITEF no arquivo .env.")

        modo = escolher_modo()
        ontem = os.getenv("SITEF_DATA_RELATORIO") or (
            date.today() - timedelta(days=1)
        ).strftime("%d/%m/%Y")
        with sync_playwright() as playwright:
            for usuario_env in CONTAS:
                processar_conta(playwright, usuario_env, modo, ontem)
    except Exception as erro:
        caminho_erro = os.getenv("SITEF_ERRO_APP")
        if caminho_erro:
            try:
                Path(caminho_erro).write_text(
                    f"{type(erro).__name__}: {erro}",
                    encoding="utf-8",
                )
            except OSError as erro_arquivo:
                print(
                    f"Não foi possível registrar o erro da automação: "
                    f"{erro_arquivo}",
                    file=sys.stderr,
                )
        raise


if __name__ == "__main__":
    main() 
