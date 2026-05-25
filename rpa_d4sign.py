import asyncio
import sys
import os
import logging
from pathlib import Path
from datetime import datetime
from typing import Optional

from dotenv import load_dotenv
import pandas as pd
from playwright.async_api import (
    async_playwright,
    Page,
    BrowserContext,
    Download,
    TimeoutError as PlaywrightTimeoutError,
)

try:
    from tqdm import tqdm
    TQDM_AVAILABLE = True
except ImportError:
    TQDM_AVAILABLE = False

load_dotenv()

# ──────────────────────────────────────────────────────────────
#  CONFIGURAÇÃO
# ──────────────────────────────────────────────────────────────
LOGIN_URL     = "https://secure.d4sign.com.br/login.html"
DESK_URL      = "https://secure.d4sign.com.br/desk.html"
EMAIL         = os.environ["D4SIGN_EMAIL"]
PASSWORD      = os.environ["D4SIGN_PASSWORD"]
EXCEL_FILE    = "PARCEIROS PAGOS EM 2024.xlsx"
COLUNA_CODIGO = ""  # Vazio = detecção automática da coluna de códigos
DOWNLOAD_DIR  = Path("downloads_contratos")
HEADLESS      = False         # True para rodar sem abrir o navegador
TIMEOUT_MS    = 30_000        # Timeout padrão em milissegundos
MAX_RETRIES   = 2             # Tentativas extras por contrato

# ──────────────────────────────────────────────────────────────
#  LOGGING
# ──────────────────────────────────────────────────────────────
_ts  = datetime.now().strftime("%Y%m%d_%H%M%S")
_fmt = "%(asctime)s [%(levelname)-8s] %(message)s"
logging.basicConfig(
    level=logging.INFO,
    format=_fmt,
    handlers=[
        logging.FileHandler(f"rpa_{_ts}.log", encoding="utf-8"),
        logging.StreamHandler(sys.stdout),
    ],
)
log = logging.getLogger(__name__)

# ──────────────────────────────────────────────────────────────
#  CONTADORES GLOBAIS
# ──────────────────────────────────────────────────────────────
_ok: list[str]             = []
_nao_encontrado: list[str] = []
_erro: list[str]           = []
_pulado: list[str]         = []


# ══════════════════════════════════════════════════════════════
#  LEITURA DA PLANILHA
# ══════════════════════════════════════════════════════════════
def _detectar_coluna(df: pd.DataFrame) -> str:
    """Tenta identificar automaticamente qual coluna contém os códigos."""
    candidatos = []
    for col in df.columns:
        amostra = df[col].dropna()
        if len(amostra) == 0:
            continue
        nums = pd.to_numeric(amostra, errors="coerce").dropna()
        pct  = len(nums) / len(amostra)
        # Coluna >= 70 % numérica e valores positivos
        if pct >= 0.7 and (nums > 0).all():
            candidatos.append((col, pct))

    if not candidatos:
        raise ValueError(
            "Não foi possível detectar automaticamente a coluna de códigos.\n"
            f"Defina COLUNA_CODIGO no script. Colunas disponíveis: {list(df.columns)}"
        )
    candidatos.sort(key=lambda x: x[1], reverse=True)
    return candidatos[0][0]


def ler_codigos() -> list[str]:
    """Lê e normaliza os códigos da planilha Excel."""
    log.info(f"Lendo planilha: {EXCEL_FILE}")
    df  = pd.read_excel(EXCEL_FILE)
    log.info(f"Colunas encontradas: {list(df.columns)}")

    col = COLUNA_CODIGO or _detectar_coluna(df)
    log.info(f"Coluna de códigos selecionada: '{col}'")

    # Converte para numérico primeiro (robusto a int, float e texto)
    serie = pd.to_numeric(df[col], errors="coerce").dropna()
    codigos = (
        serie
        .astype(int)        # elimina casas decimais (8168.0 → 8168)
        .astype(str)
        .unique()
        .tolist()
    )
    log.info(f"Total de códigos únicos válidos: {len(codigos)}")
    return codigos


# ══════════════════════════════════════════════════════════════
#  HELPERS
# ══════════════════════════════════════════════════════════════
def ja_baixado(codigo: str) -> bool:
    """Verifica se o arquivo do código já existe na pasta de downloads."""
    return any(DOWNLOAD_DIR.glob(f"{codigo}_contrato.*"))


# ══════════════════════════════════════════════════════════════
#  LOGIN
# ══════════════════════════════════════════════════════════════
async def login(page: Page) -> bool:
    """Realiza o login no D4Sign e aguarda o redirecionamento para o desk."""
    log.info("Navegando para a página de login...")
    try:
        await page.goto(LOGIN_URL, wait_until="domcontentloaded", timeout=TIMEOUT_MS)

        # Campo de e-mail (múltiplos seletores de fallback)
        email_loc = page.locator(
            'input[type="email"], input[name*="email" i], #email, #signin_email'
        ).first
        await email_loc.wait_for(timeout=TIMEOUT_MS)
        await email_loc.fill(EMAIL)

        # Campo de senha
        pwd_loc = page.locator(
            'input[type="password"], input[name*="password" i], #password, #signin_password'
        ).first
        await pwd_loc.fill(PASSWORD)

        # Botão de submit
        submit_loc = page.locator(
            'button[type="submit"], input[type="submit"], button:has-text("Entrar")'
        ).first
        await submit_loc.click()

        # Aguarda redirecionamento para o desk (até 60s — D4Sign pode ser lento)
        await page.wait_for_url("**/desk**", timeout=60_000)
        log.info("Login realizado com sucesso.")
        return True

    except Exception as exc:
        log.error(f"Falha no login: {exc}")
        await page.screenshot(path="debug_falha_login.png")
        return False


# ══════════════════════════════════════════════════════════════
#  BUSCA DO DOCUMENTO
# ══════════════════════════════════════════════════════════════
async def buscar_documento(page: Page, codigo: str) -> bool:
    """Navega ao desk e pesquisa o código no campo de busca."""
    log.info(f"[{codigo}] Buscando no sistema...")
    try:
        await page.goto(DESK_URL, wait_until="networkidle", timeout=TIMEOUT_MS)

        # Campo "Buscar documentos"
        campo = page.get_by_placeholder("Buscar documentos")
        await campo.wait_for(timeout=TIMEOUT_MS)
        await campo.fill(codigo)

        # Botão Buscar
        buscar_btn = page.locator(
            'button:has-text("Buscar"), '
            'button[onclick*="submit_search"], '
            'input[value="Buscar"]'
        ).first
        await buscar_btn.click()

        # Aguarda resposta AJAX
        await page.wait_for_load_state("networkidle", timeout=TIMEOUT_MS)
        await page.wait_for_timeout(2_000)
        return True

    except Exception as exc:
        log.error(f"[{codigo}] Erro na busca: {exc}")
        return False


# ══════════════════════════════════════════════════════════════
#  ABERTURA DO CONTRATO
# ══════════════════════════════════════════════════════════════
async def abrir_contrato(page: Page, codigo: str) -> Optional[Page]:
    """
    Localiza o link do resultado e abre o contrato.
    Tenta clicar no <a> pai do <b> com o código.
    Suporta nova aba e navegação na mesma aba.
    """
    log.info(f"[{codigo}] Localizando resultado...")
    try:
        # Seletor preferencial: link <a> que contém <b> com o código
        link_loc = page.locator(f'a:has(b:has-text("{codigo}"))').first
        count = await page.locator(f'a:has(b:has-text("{codigo}"))').count()

        if count == 0:
            # Fallback: qualquer <b> com o código (ex: dentro de <td> clicável)
            count_b = await page.locator(f'b:has-text("{codigo}")').count()
            if count_b == 0:
                log.warning(f"[{codigo}] Nenhum resultado encontrado na busca.")
                _nao_encontrado.append(codigo)
                return None
            link_loc = page.locator(f'b:has-text("{codigo}")').first

        log.info(f"[{codigo}] Resultado localizado — clicando...")

        # 1ª tentativa: espera nova aba com timeout generoso (D4Sign abre via JS)
        try:
            async with page.context.expect_page(timeout=20_000) as nova_info:
                await link_loc.click()
            nova = await nova_info.value
            await nova.wait_for_load_state("domcontentloaded", timeout=TIMEOUT_MS)
            log.info(f"[{codigo}] Aberta nova aba: {nova.url}")
            return nova
        except PlaywrightTimeoutError:
            pass  # sem nova aba — testa outras possibilidades

        # 2ª tentativa: navegação na mesma aba (URL mudou para viewblob?)
        if "viewblob" in page.url:
            log.info(f"[{codigo}] Navegou na mesma aba: {page.url}")
            return page

        # 3ª tentativa: extrai o href do link e navega diretamente
        try:
            href = await link_loc.get_attribute("href", timeout=3_000)
            if href and href not in ("#", "", None) and "javascript" not in href.lower():
                url = href if href.startswith("http") else f"https://secure.d4sign.com.br{href}"
                await page.goto(url, wait_until="domcontentloaded", timeout=TIMEOUT_MS)
                log.info(f"[{codigo}] Navegado via href direto: {page.url}")
                return page
        except Exception:
            pass

        log.warning(f"[{codigo}] Não foi possível abrir o contrato. URL atual: {page.url}")
        _nao_encontrado.append(codigo)
        return None

    except Exception as exc:
        log.error(f"[{codigo}] Erro ao abrir contrato: {exc}")
        return None


# ══════════════════════════════════════════════════════════════
#  DOWNLOAD DO CONTRATO
# ══════════════════════════════════════════════════════════════
async def baixar_contrato(page: Page, codigo: str) -> bool:
    """Clica no botão Download → Download completo e salva o arquivo."""
    log.info(f"[{codigo}] Iniciando download...")
    try:
        # Aguarda e clica no botão "Download" (dropdown toggle)
        download_btn = page.locator(
            '#menuDropdown, '
            'button:has-text("Download"), '
            'a:has-text("Download")'
        ).first
        await download_btn.wait_for(state="visible", timeout=TIMEOUT_MS)
        await download_btn.click()
        await page.wait_for_timeout(1_000)

        # Clica em "Download completo" e captura o arquivo
        async with page.expect_download(timeout=120_000) as dl_info:
            await page.locator(
                'a:has-text("Download completo"), '
                'li:has-text("Download completo") > a, '
                'button:has-text("Download completo")'
            ).first.click()

        dl: Download = await dl_info.value

        # Define nome e caminho de destino
        sugerido = dl.suggested_filename or f"{codigo}_contrato.pdf"
        ext      = Path(sugerido).suffix or ".pdf"
        destino  = DOWNLOAD_DIR / f"{codigo}_contrato{ext}"

        await dl.save_as(str(destino))
        tamanho = destino.stat().st_size
        log.info(f"[{codigo}] Salvo em '{destino}' ({tamanho:,} bytes).")
        _ok.append(codigo)
        return True

    except PlaywrightTimeoutError:
        log.error(f"[{codigo}] Timeout aguardando o download.")
        await page.screenshot(path=f"debug_{codigo}_timeout.png")
        return False
    except Exception as exc:
        log.error(f"[{codigo}] Erro no download: {exc}")
        await page.screenshot(path=f"debug_{codigo}_erro.png")
        return False


# ══════════════════════════════════════════════════════════════
#  PROCESSAMENTO DE UM CÓDIGO
# ══════════════════════════════════════════════════════════════
async def processar(context: BrowserContext, codigo: str):
    """Orquestra busca → abertura → download para um único código."""
    if ja_baixado(codigo):
        log.info(f"[{codigo}] Já baixado anteriormente. Pulando.")
        _pulado.append(codigo)
        return

    page = await context.new_page()
    pagina_contrato: Optional[Page] = None

    try:
        if not await buscar_documento(page, codigo):
            _erro.append(codigo)
            return

        pagina_contrato = await abrir_contrato(page, codigo)
        if pagina_contrato is None:
            return  # já registrado em _nao_encontrado

        sucesso = False
        for tentativa in range(1 + MAX_RETRIES):
            if tentativa > 0:
                log.info(f"[{codigo}] Retentativa {tentativa}/{MAX_RETRIES}...")
                await asyncio.sleep(3)
            if await baixar_contrato(pagina_contrato, codigo):
                sucesso = True
                break

        if not sucesso:
            _erro.append(codigo)

    except Exception as exc:
        log.error(f"[{codigo}] Erro inesperado: {exc}")
        _erro.append(codigo)
    finally:
        if pagina_contrato is not None and pagina_contrato != page:
            try:
                await pagina_contrato.close()
            except Exception:
                pass
        try:
            await page.close()
        except Exception:
            pass


# ══════════════════════════════════════════════════════════════
#  MAIN
# ══════════════════════════════════════════════════════════════
async def main():
    DOWNLOAD_DIR.mkdir(exist_ok=True)

    # 1. Lê planilha
    try:
        codigos = ler_codigos()
    except Exception as exc:
        log.error(f"Erro ao ler a planilha: {exc}")
        sys.exit(1)

    if not codigos:
        log.warning("Nenhum código válido encontrado na planilha. Encerrando.")
        return

    async with async_playwright() as pw:
        browser = await pw.chromium.launch(headless=HEADLESS)
        context = await browser.new_context(accept_downloads=True)

        # 2. Login
        pg_login = await context.new_page()
        if not await login(pg_login):
            log.error("Login falhou. Verifique as credenciais ou o screenshot 'debug_falha_login.png'.")
            await browser.close()
            sys.exit(1)
        await pg_login.close()

        # 3. Processa cada código
        iterador = (
            tqdm(codigos, desc="Contratos", unit="doc", ncols=80)
            if TQDM_AVAILABLE else codigos
        )

        for codigo in iterador:
            await processar(context, codigo)

        await browser.close()

    # 4. Relatório final
    total = len(codigos)
    _sep  = "═" * 55
    log.info(f"\n{_sep}")
    log.info("              RELATÓRIO FINAL DE EXECUÇÃO")
    log.info(_sep)
    log.info(f"  Total de códigos processados : {total}")
    log.info(f"  Baixados com sucesso         : {len(_ok)}")
    log.info(f"  Já existiam (pulados)        : {len(_pulado)}")
    log.info(f"  Não encontrados no sistema   : {len(_nao_encontrado)}")
    log.info(f"  Erros                        : {len(_erro)}")

    if _nao_encontrado:
        log.info(f"\n  Códigos não encontrados : {_nao_encontrado}")
    if _erro:
        log.info(f"  Códigos com erro        : {_erro}")
    log.info(_sep)


if __name__ == "__main__":
    asyncio.run(main())
