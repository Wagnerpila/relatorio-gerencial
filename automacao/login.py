"""Login único: abre o navegador VISÍVEL para o colaborador entrar com a conta
Klabin. A sessão fica salva em ``perfil_navegador`` e daí em diante toda a
captura roda em segundo plano (headless). Repetir apenas se a sessão expirar.
"""
from pbi_engine import abrir_contexto, LOGIN_HOSTS
from playwright.sync_api import sync_playwright

URL = "https://app.powerbi.com/home?ctid=a2fda012-a924-4452-b67d-be71576f6506"

with sync_playwright() as pw:
    ctx = abrir_contexto(pw, headless=False)
    page = ctx.new_page()
    page.goto(URL)
    print("Faça o login na janela aberta com a conta Klabin (e-mail, senha e MFA).")
    print('IMPORTANTE: na pergunta "Continuar conectado?" responda SIM.')
    print("A janela fecha sozinha quando o Power BI carregar. Aguardando...")
    ok = False
    for _ in range(600):  # até 10 min
        page.wait_for_timeout(1000)
        if any(h in page.url for h in LOGIN_HOSTS):
            continue
        # Interface do Power BI carregada (botão de configurações no cabeçalho)
        if page.locator("[aria-label='Configurações'], [aria-label='Settings']").count() > 0:
            page.wait_for_timeout(5000)
            ok = True
            break
    print("Login concluído. Sessão salva." if ok else "Tempo esgotado sem concluir o login.")
    ctx.close()
