import argparse
from pathlib import Path
from typing import Any, Dict, List

import pandas as pd
import win32com.client
from playwright.sync_api import expect, sync_playwright


LOGIN_URL = (
    "https://www2.correios.com.br/encomendas/servicosonline/default.cfm?e=1003"
)

SHEET_NAME = "coletas"

COLUMNS = [
    "codigo_administrativo",
    "email_login",
    "senha",
    "cep_origem",
    "cartao_postagem",
    "nome_contato",
    "numero_endereco",
    "complemento",
    "referencia",
    "ddd",
    "telefone",
    "email_remetente",
    "controle_cliente",
    "descricao_objeto",
    "valor_declarado_1",
    "valor_declarado_2",
    "destinatario_email",
    "assunto_email",
    "corpo_email",
]

# Servico deve ser fixo conforme solicitado.
SERVICE_CODE_FIXED = "03_301_0_9912271767"

# Fallbacks apenas para valores que podem vir vazios.
FALLBACKS = {
    "valor_declarado_1": "25",
    "valor_declarado_2": "63",
}

PRINTS_DIR = Path(__file__).resolve().parent / "prints"

_PW = None
_BROWSER = None
_CONTEXT = None


def _normalize_cell(value: Any) -> str:
    if value is None:
        return ""
    if isinstance(value, float) and pd.isna(value):
        return ""
    # Evita "nan" / valores vazios; normaliza para string.
    if pd.isna(value):
        return ""
    if isinstance(value, float) and value.is_integer():
        return str(int(value)).strip()
    return str(value).strip()


def _validate_required(dados: Dict[str, str], required: List[str]) -> None:
    missing = [k for k in required if not (dados.get(k, "") or "").strip()]
    if missing:
        raise ValueError(f"Campos vazios/ausentes na planilha: {', '.join(missing)}")


def ler_planilha(caminho_arquivo: str) -> List[Dict[str, str]]:
    df = pd.read_excel(caminho_arquivo, sheet_name=SHEET_NAME, dtype=object)

    missing_cols = [c for c in COLUMNS if c not in df.columns]
    if missing_cols:
        raise ValueError(
            f"Aba '{SHEET_NAME}' nao possui as colunas obrigatorias. Faltando: {missing_cols}"
        )

    df = df[COLUMNS].fillna("")

    linhas: List[Dict[str, str]] = []
    for _, row in df.iterrows():
        dados = {c: _normalize_cell(row[c]) for c in COLUMNS}
        # Ignora linhas totalmente vazias.
        if all(not dados[c] for c in COLUMNS):
            continue
        linhas.append(dados)

    return linhas


def iniciar_browser():
    global _BROWSER, _CONTEXT
    if _PW is None:
        raise RuntimeError("Playwright nao inicializado. Chame main() primeiro.")

    _BROWSER = _PW.chromium.launch(channel="chrome", headless=False)
    _CONTEXT = _BROWSER.new_context(locale="pt-BR")
    page = _CONTEXT.new_page()
    page.set_default_timeout(30000)
    return page


def safe_click(page, locator, timeout_ms: int = 30000) -> None:
    locator.wait_for(state="visible", timeout=timeout_ms)
    locator.click()


def safe_fill(page, locator, value: str, timeout_ms: int = 30000) -> None:
    value = (value or "").strip()
    locator.wait_for(state="visible", timeout=timeout_ms)
    locator.fill(value)


def realizar_login(page, dados: Dict[str, str]):
    # Sempre inicia no login para cada linha (evita estado inconsistente).
    page.goto(LOGIN_URL, wait_until="domcontentloaded", timeout=60000)
    page.wait_for_load_state("networkidle")

    _validate_required(dados, ["codigo_administrativo", "email_login", "senha"])

    safe_fill(page, page.locator("#tx_codigo"), dados["codigo_administrativo"])

    # Botao de confirmacao do codigo administrativo (seletor curto e robusto).
    safe_click(page, page.locator("#dadosLogin input[type='button']").first)

    safe_fill(page, page.locator("#tx_email"), dados["email_login"])

    # Tenta preencher a senha por seletor. Caso nao exista, usa input[type=password].
    pwd_locator = page.locator("#tx_senha")
    if pwd_locator.count() == 0:
        pwd_locator = page.locator("input[type='password']").first

    pwd_locator.wait_for(state="visible", timeout=30000)
    safe_fill(page, pwd_locator, dados["senha"])

    # Submit via Enter (alternativa mais estavel do que tentar textos especificos).
    page.keyboard.press("Enter")

    # Validacao minima de que o menu carregou.
    logistica = page.locator(
        'a:has-text("Logística Reversa"), a:has-text("Logistica Reversa")'
    ).first
    expect(logistica).to_be_visible()


def navegar_logistica_reversa(page):
    logistica = page.locator(
        'a:has-text("Logística Reversa"), a:has-text("Logistica Reversa")'
    ).first
    safe_click(page, logistica)

    # Opcao domiiciliar (mantem robustez com varios possiveis textos).
    domiciliar = page.locator(
        'a:has-text("Reversa Domiciliar"), a:has-text("reversa domiciliar"), a:has-text("Domiciliar")'
    ).first
    safe_click(page, domiciliar)

    servico_select = page.locator('select[name="servico"]')
    expect(servico_select).to_be_visible()


def preencher_formulario(page, dados: Dict[str, str]):
    required_site_fields = [
        "cep_origem",
        "cartao_postagem",
        "nome_contato",
        "numero_endereco",
        "complemento",
        "referencia",
        "ddd",
        "telefone",
        "email_remetente",
        "controle_cliente",
        "descricao_objeto",
    ]
    _validate_required(dados, required_site_fields)

    valor1 = (dados.get("valor_declarado_1") or "").strip() or FALLBACKS[
        "valor_declarado_1"
    ]
    valor2 = (dados.get("valor_declarado_2") or "").strip() or FALLBACKS[
        "valor_declarado_2"
    ]

    # Servico fixo.
    servico_select = page.locator('select[name="servico"]')
    servico_select.wait_for(state="visible")
    servico_select.select_option(SERVICE_CODE_FIXED)
    expect(servico_select).to_have_value(SERVICE_CODE_FIXED)

    # CEP de origem.
    safe_fill(page, page.locator('input[name="cepOrigem"]'), dados["cep_origem"])
    safe_click(page, page.locator('input[value="Ok"]'))

    # Cartao de postagem.
    cartao_select = page.locator('select[name="cartao"]')
    cartao_select.wait_for(state="visible")
    cartao_select.select_option(dados["cartao_postagem"])
    expect(cartao_select).to_have_value(dados["cartao_postagem"])

    safe_fill(page, page.locator('input[name="remNome"]'), dados["nome_contato"])
    safe_fill(
        page, page.locator('input[name="remNumero"]'), dados["numero_endereco"]
    )
    safe_fill(
        page, page.locator('input[name="remComplemento"]'), dados["complemento"]
    )
    safe_fill(
        page, page.locator('input[name="remReferencia"]'), dados["referencia"]
    )
    safe_fill(page, page.locator('input[name="remDDD"]'), dados["ddd"])
    safe_fill(
        page, page.locator('input[name="remTelefone"]'), dados["telefone"]
    )
    safe_fill(page, page.locator('input[name="remEmail"]'), dados["email_remetente"])

    # Agendamento: SEMPRE selecionar o 3o option do select.
    data_select = page.locator('select[name="dataAgendamento"]')
    data_select.wait_for(state="visible")
    third_value = data_select.locator("option").nth(2).get_attribute("value")
    if not third_value:
        raise RuntimeError("Nao foi possivel obter o 3o option do select dataAgendamento.")

    data_select.select_option(third_value)
    expect(data_select).to_have_value(third_value)

    # Dados do objeto.
    safe_fill(
        page, page.locator('input[name="objControleCliente"]'), dados["controle_cliente"]
    )
    safe_fill(page, page.locator('input[name="objDescricao"]'), dados["descricao_objeto"])
    safe_fill(
        page, page.locator('input[name="objValorDeclarado1"]'), valor1
    )
    safe_fill(
        page, page.locator('input[name="objValorDeclarado2"]'), valor2
    )


def enviar_coleta(page):
    botao_enviar = page.locator('input[name="btnEnviar"]').first
    safe_click(page, botao_enviar)

    bloco_confirm = page.locator('table:has-text("Número da Coleta")').first
    expect(bloco_confirm).to_be_visible(timeout=60000)


def capturar_print(page, indice: int) -> str:
    PRINTS_DIR.mkdir(parents=True, exist_ok=True)

    bloco = page.locator('table:has-text("Número da Coleta")').first
    bloco.wait_for(state="visible", timeout=20000)

    caminho_print = PRINTS_DIR / f"coleta_{indice}.png"
    bloco.screenshot(path=str(caminho_print))
    return str(caminho_print)


def criar_email_outlook(dados: Dict[str, str], caminho_print: str):
    _validate_required(dados, ["destinatario_email", "assunto_email", "corpo_email"])

    outlook = win32com.client.Dispatch("Outlook.Application")
    mail = outlook.CreateItem(0)  # 0 = olMailItem

    mail.To = dados["destinatario_email"]
    mail.Subject = dados["assunto_email"]
    mail.Body = dados["corpo_email"]
    mail.Attachments.Add(caminho_print)
    # Nao enviar: apenas exibir.
    mail.Display()


def processar_linha(page, dados: Dict[str, str], indice: int):
    def log(msg: str) -> None:
        print(f"[LINHA {indice}] {msg}")

    try:
        log("Iniciando")

        realizar_login(page, dados)
        log("Login OK")

        navegar_logistica_reversa(page)

        preencher_formulario(page, dados)

        enviar_coleta(page)
        log("Coleta enviada")

        caminho_print = capturar_print(page, indice)
        log("Print salvo")

        criar_email_outlook(dados, caminho_print)
        log("Email criado")

        log("Finalizado com sucesso")
    except Exception as e:
        # Erro por linha: nunca parar execucao total.
        print(f"[LINHA {indice}] ERRO: {str(e)}")
        return


def main():
    parser = argparse.ArgumentParser(
        description="RPA Correios - solicitacao de coleta por planilha Excel"
    )
    parser.add_argument("--excel", required=True, help="Caminho do arquivo Excel")
    args = parser.parse_args()

    excel_path = Path(args.excel).expanduser().resolve()
    if not excel_path.exists():
        raise FileNotFoundError(f"Arquivo Excel nao encontrado: {excel_path}")

    linhas = ler_planilha(str(excel_path))
    if not linhas:
        print("Nenhuma linha valida encontrada na aba 'coletas'.")
        return

    global _PW
    with sync_playwright() as p:
        _PW = p
        page = iniciar_browser()
        try:
            for idx, dados in enumerate(linhas, start=1):
                processar_linha(page, dados, idx)
        finally:
            # Limpeza correta.
            try:
                if _CONTEXT is not None:
                    _CONTEXT.close()
            finally:
                if _BROWSER is not None:
                    _BROWSER.close()


if __name__ == "__main__":
    main()

