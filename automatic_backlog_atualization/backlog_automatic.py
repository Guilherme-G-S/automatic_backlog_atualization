import requests
import gspread
import re
import os
import logging
from google.oauth2.service_account import Credentials

# === CONFIG =====
BASE_DIR = os.path.dirname(os.path.abspath(__file__))
SERVICE_ACCOUNT_FILE = os.path.join(BASE_DIR, 'json', 'JSON do projeto na sua máquina local')
PLANILHA_EXISTENTE = 'Backlog de Correções - 2025'
ABA = '1º Semestre'
ABA_LOG = 'Log Atualizações'

JIRA_DOMAIN = 'LINK DO DOMINIO DO JIRA(URL)'
JIRA_EMAIL = 'EMAIL'
JIRA_TOKEN = 'TOKEN DO JIRA'
status_map = {
    "Validado - Preprod": "Validado DNEW",
    "Validado - PreProd": "Validado DNEW",
    "Em andamento": "Em correção",
    "a fazer back": "Aberto",
    "A Fazer back": "Aberto",
    "pr aprovado": "Em correção",
    "validado QNew": "Validado QNEW",
    "teste": "Em teste",
    "pr para aprovação": "Em correção",
    "Arquivar": "Arquivado",
    "regressivo back": "Aberto",
    "VALIDADO QNEW": "Validado QNEW",
    "a fazer front": "Aberto",
    "bloqueado": "Bloqueado",
    "repique": "Repique"
}

# === LOGGING CONFIG ===
logger = logging.getLogger()
logger.setLevel(logging.DEBUG)
formatter = logging.Formatter('%(asctime)s - %(levelname)s - %(message)s')
file_handler = logging.FileHandler('backlog_update.log', encoding='utf-8')
file_handler.setFormatter(formatter)
console_handler = logging.StreamHandler()
console_handler.setFormatter(formatter)
logger.addHandler(file_handler)
logger.addHandler(console_handler)

# === FUNÇÕES ===
def traduzir_status(status_jira, labels):
    return status_map.get(status_jira.strip(), status_jira.strip())

def autenticar_google_sheets():
    scopes = ["https://www.googleapis.com/auth/spreadsheets", "https://www.googleapis.com/auth/drive"]
    creds = Credentials.from_service_account_file(SERVICE_ACCOUNT_FILE, scopes=scopes)
    return gspread.authorize(creds)

def eh_card_valido(card):
    return re.match(r'^[A-Za-z]+-\d+$', card.strip()) is not None

def buscar_dados_jira(cards, lote=100):
    url = f"{JIRA_DOMAIN}/rest/api/3/search"
    headers = {"Accept": "application/json", "Content-Type": "application/json"}
    auth = (JIRA_EMAIL, JIRA_TOKEN)
    todas_issues = []
    for i in range(0, len(cards), lote):
        sub_lista = cards[i:i + lote]
        jql = f'key in ({" ,".join(sub_lista)})'
        params = {'jql': jql, 'fields': "key,status,labels,assignee,customfield_11767,customfield_11770"}
        try:
            res = requests.get(url, auth=auth, headers=headers, params=params, timeout=30)
            if res.status_code == 200:
                todas_issues.extend(res.json()['issues'])
            else:
                logger.error(f"Erro ao buscar no Jira: {res.status_code} - {res.text}")
        except requests.exceptions.RequestException as e:
            logger.error(f"Erro de requisição ao JIRA: {e}")
    return todas_issues

def criar_aba_log(sheet, gc):
    try:
        log_sheet = gc.open(PLANILHA_EXISTENTE).worksheet(ABA_LOG)
    except gspread.WorksheetNotFound:
        logger.info(f"Aba '{ABA_LOG}' não encontrada. Criando...")
        log_sheet = gc.open(PLANILHA_EXISTENTE).add_worksheet(title=ABA_LOG, rows="1000", cols="5")
        log_sheet.append_row(["Linha", "Card", "Campo", "Valor Antigo", "Valor Novo"])
    return log_sheet

def processar_planilha(sheet, gc):
    cards_col = sheet.col_values(3)[1:]           # C
    coluna_d = sheet.col_values(4)[1:]            # D
    status_atual = sheet.col_values(9)[1:]        # I
    responsaveis_atuais = sheet.col_values(11)[1:] # K

    max_len = max(len(cards_col), len(status_atual), len(responsaveis_atuais), len(coluna_d))
    cards_col += [""] * (max_len - len(cards_col))
    status_atual += [""] * (max_len - len(status_atual))
    responsaveis_atuais += [""] * (max_len - len(responsaveis_atuais))
    coluna_d += [""] * (max_len - len(coluna_d))

    log_sheet = criar_aba_log(sheet, gc)

    novos_status = []
    novos_responsaveis = []
    logs_para_inserir = []

    cards_validos = [c.strip().upper() for c in cards_col if eh_card_valido(c)]
    logger.info(f"Total de cards lidos: {len(cards_col)} | Válidos: {len(cards_validos)}")
    issues = buscar_dados_jira(cards_validos)
    issues_dict = {issue['key'].upper(): issue for issue in issues}

    for i in range(len(cards_col)):
        idx = i + 2
        card = cards_col[i].strip().upper()
        valor_d = coluna_d[i].strip()
        if not eh_card_valido(card):
            novos_status.append([status_atual[i]])
            novos_responsaveis.append([responsaveis_atuais[i]])
            continue

        issue = issues_dict.get(card)
        if not issue:
            logger.warning(f"[Linha {idx}] [{card}] Card não encontrado no Jira.")
            novos_status.append([status_atual[i]])
            novos_responsaveis.append([responsaveis_atuais[i]])
            continue

        fields = issue.get('fields', {})
        status_jira = fields.get('status', {}).get('name', '').strip()
        labels = fields.get('labels', [])
        assignee = fields.get('assignee')
        nome_responsavel = assignee.get('displayName', '') if assignee else ''
        custom_11767 = fields.get('customfield_11767')
        custom_11770 = fields.get('customfield_11770')

        # ==== NOVA LÓGICA COM BLOQUEIO "Validado New" ====
        if custom_11770 == "Validado✅" or custom_11767 == "Validado✅":
            status_final = "Validado New"
        elif valor_d in ["Sustentação WBA WEB", "Tombamento da Virada"]:
            status_final = "Fechado"
        else:
            status_final = traduzir_status(status_jira, labels)

        if status_atual[i].strip() == "Validado New":
            novos_status.append([status_atual[i]])
        elif status_atual[i] != status_final:
            logger.info(f"[Linha {idx}] [{card}] Status: '{status_atual[i]}' → '{status_final}'")
            novos_status.append([status_final])
            logs_para_inserir.append([idx, card, "Status", status_atual[i], status_final])
        else:
            novos_status.append([status_atual[i]])

        if responsaveis_atuais[i] != nome_responsavel:
            logger.info(f"[Linha {idx}] [{card}] Responsável: '{responsaveis_atuais[i]}' → '{nome_responsavel}'")
            novos_responsaveis.append([nome_responsavel])
            logs_para_inserir.append([idx, card, "Responsável", responsaveis_atuais[i], nome_responsavel])
        else:
            novos_responsaveis.append([responsaveis_atuais[i]])

    logger.debug(f"Preparando update: {len(novos_status)} status e {len(novos_responsaveis)} responsáveis")

    try:
        sheet.update(f"I2:I{max_len + 1}", novos_status)
        sheet.update(f"K2:K{max_len + 1}", novos_responsaveis)
        logger.info("✅ Atualizações aplicadas na planilha (via update).")
    except Exception as e:
        logger.error(f"❌ Erro ao atualizar planilha: {e}")

    try:
        if logs_para_inserir:
            log_sheet.append_rows(logs_para_inserir, value_input_option='USER_ENTERED')
        logger.info(f"✅ {len(logs_para_inserir)} registros adicionados ao log.")
    except Exception as e:
        logger.warning(f"Erro ao registrar logs em lote: {e}")

def main():
    try:
        gc = autenticar_google_sheets()
        sh = gc.open(PLANILHA_EXISTENTE)
        sheet = sh.worksheet(ABA)
        processar_planilha(sheet, gc)
    except Exception as e:
        logger.critical(f"Erro crítico na execução principal: {e}")

if __name__ == "__main__":
    main()
    logger.info("Fim da execução.")