"""
GE Finance → Google Sheets daily sync.
Flow:
  1. Login na API do GE Finance com email/senha
  2. Solicita exportação em dois períodos (0-45 dias e 45-90 dias)
  3. Aguarda cada arquivo ficar pronto (polling S3)
  4. Baixa os dois Excels e mescla (cabeçalho do primeiro, dados de ambos)
  5. Faz upload na aba "Dados Completos" do Google Sheets
"""
import io
import json
import logging
import os
import time
from datetime import datetime, timedelta, timezone

import gspread
import openpyxl
import requests
from google.oauth2.service_account import Credentials

logging.basicConfig(
    level=logging.INFO,
    format="%(asctime)s [%(levelname)s] %(message)s",
)
log = logging.getLogger(__name__)

GE_BASE        = "https://gestao-bff.ge.finance"
GE_APP         = "https://app.ge.finance"
SPREADSHEET_ID = "1OedjVQcNUoqmoPzeRs9TKsoC4LiDtemYs3cZ0--OTUo"
TARGET_TAB     = "Dados Completos"
EXPORT_DAYS    = 90   # janela total
SPLIT_DAYS     = 45   # cada pedido cobre metade
BUCKET_NAME    = "prod-gecom-spreadsheet-excelexport-production"
STATUS_ORDERS  = ["Entregue", "Enviado", "Aprovado", "Pronto para envio"]


# ---------------------------------------------------------------------------
# 1. Login
# ---------------------------------------------------------------------------
def ge_login(email: str, password: str) -> dict:
    resp = requests.post(
        f"{GE_BASE}/api/Auth/login",
        headers={
            "accept": "application/json, text/plain, */*",
            "content-type": "application/json",
            "language": "pt-BR",
            "origin": GE_APP,
            "referer": f"{GE_APP}/",
        },
        json={"username": email, "password": password},
        timeout=30,
    )
    resp.raise_for_status()
    data = resp.json()
    log.info("Login OK para %s", email)
    log.debug("Login response: %s", json.dumps(data, ensure_ascii=False)[:500])
    return data


def _extrair_auth(data: dict) -> tuple[str, str, str]:
    """Extrai token, customerId e customerPlanId da resposta de login."""
    log.info("Login response keys: %s", list(data.keys()))
    inner = data.get("data") or data
    if isinstance(inner, dict):
        log.info("Inner keys: %s", list(inner.keys()))

    token = (
        inner.get("token")
        or inner.get("accessToken")
        or inner.get("access_token")
        or data.get("token")
    )
    customer_id = (
        inner.get("customerId")
        or inner.get("customer_id")
        or data.get("customerId")
    )

    # customerPlanIds pode vir como lista, string JSON ou inteiro
    raw_plans = (
        inner.get("customerPlanIds")
        or inner.get("customerPlanId")
        or data.get("customerPlanIds")
        or data.get("customerPlanId")
    )
    log.info("customerPlanIds raw: %s (type=%s)", raw_plans, type(raw_plans).__name__)

    if isinstance(raw_plans, list) and raw_plans:
        plan_id = str(raw_plans[0])
    elif isinstance(raw_plans, str):
        # Pode ser string JSON "[1099,1274,...]" ou só "1099"
        try:
            parsed = json.loads(raw_plans)
            plan_id = str(parsed[0]) if isinstance(parsed, list) else str(parsed)
        except Exception:
            plan_id = raw_plans.strip()
    elif raw_plans is not None:
        plan_id = str(raw_plans)
    else:
        # Fallback: extrair do token JWT (campo customerPlanIds)
        try:
            import base64
            payload = token.split(".")[1]
            payload += "=" * (4 - len(payload) % 4)
            jwt_data = json.loads(base64.b64decode(payload))
            raw_jwt = jwt_data.get("customerPlanIds", "")
            parsed_jwt = json.loads(raw_jwt) if isinstance(raw_jwt, str) else raw_jwt
            plan_id = str(parsed_jwt[0]) if isinstance(parsed_jwt, list) else str(parsed_jwt)
            log.info("customerPlanId extraído do JWT: %s", plan_id)
        except Exception as e:
            log.warning("Falha ao extrair planId do JWT: %s", e)
            plan_id = "1099"  # fallback conhecido

    if not token:
        raise ValueError(f"Não foi possível extrair o token da resposta: {data}")
    log.info("customerId=%s | customerPlanId=%s", customer_id, plan_id)
    return str(token), str(customer_id), str(plan_id)


# ---------------------------------------------------------------------------
# 2. Solicitar exportação (período explícito)
# ---------------------------------------------------------------------------
def ge_solicitar_exportacao(token: str, customer_id: str, plan_id: str,
                             start_date: str, end_date: str) -> str:
    refresh = datetime.now(timezone.utc).strftime("%Y-%m-%dT%H:%M:%S.000")

    params = [
        ("pageSize",       500),
        ("firstDate",      start_date),
        ("endDate",        end_date),
        ("refreshDate",    refresh),
        ("sortColumn",     "date"),
        ("sortType",       2),
        ("currentPage",    1),
        ("exportType",     "product"),
        ("customerId",     customer_id),
        ("customerPlanId", plan_id),
        ("isTrial",        "false"),
        ("SortFilters",    ""),
        ("SalesChannel",   ""),
        ("Brands",         ""),
        ("sku",            ""),
        ("productName",    ""),
        ("search",         ""),
    ]
    for s in STATUS_ORDERS:
        params.append(("StatusOrder", s))

    for tentativa in range(1, 10):
        resp = requests.get(
            f"{GE_BASE}/api/SpreadSheetV2/GetSpreadSheetSystemNew",
            headers=_headers(token, customer_id, plan_id),
            params=params,
            timeout=60,
        )
        if resp.status_code < 500:
            break
        wait = min(2 ** tentativa, 120)
        log.warning("Tentativa %d/9: status %d — aguardando %ds antes de tentar novamente.", tentativa, resp.status_code, wait)
        time.sleep(wait)
    resp.raise_for_status()
    data = resp.json()
    log.debug("Resposta exportação: %s", json.dumps(data, ensure_ascii=False)[:500])

    request_id = (
        data.get("requestId")
        or data.get("RequestId")
        or data.get("id")
        or data.get("Id")
        or (data.get("data") if isinstance(data.get("data"), str) else None)
        or (data.get("data", {}).get("requestId") if isinstance(data.get("data"), dict) else None)
        or (data.get("Data", {}).get("requestId") if isinstance(data.get("Data"), dict) else None)
        or (data.get("Data", {}).get("RequestId") if isinstance(data.get("Data"), dict) else None)
    )
    if not request_id:
        raise ValueError(f"requestId não encontrado na resposta: {data}")

    log.info("Exportação solicitada. requestId=%s | período=%s → %s", request_id, start_date, end_date)
    return request_id


# ---------------------------------------------------------------------------
# 3. Aguardar + baixar
# ---------------------------------------------------------------------------
def ge_aguardar_e_baixar(token: str, customer_id: str, plan_id: str,
                          request_id: str, max_espera: int = 300, intervalo: int = 5) -> bytes:
    params = {"bucketName": BUCKET_NAME, "requestId": request_id}
    aguardado = 0

    while aguardado < max_espera:
        resp = requests.get(
            f"{GE_BASE}/api/SpreadSheetV2/GetSpreadSheetDownloadS3New",
            headers=_headers(token, customer_id, plan_id),
            params=params,
            timeout=30,
        )
        resp.raise_for_status()
        data = resp.json()
        log.info("Poll resposta: %s", str(data)[:300])

        url = (
            data.get("download_link")
            or data.get("url")
            or data.get("downloadUrl")
            or data.get("DownloadUrl")
            or data.get("fileUrl")
            or data.get("FileUrl")
            or data.get("Url")
            or (data.get("data") if isinstance(data.get("data"), str) and str(data.get("data", "")).startswith("http") else None)
            or (data.get("data", {}).get("url") if isinstance(data.get("data"), dict) else None)
            or (data.get("data", {}).get("download_link") if isinstance(data.get("data"), dict) else None)
            or (data.get("Data") if isinstance(data.get("Data"), str) and str(data.get("Data", "")).startswith("http") else None)
            or (data.get("Data", {}).get("url") if isinstance(data.get("Data"), dict) else None)
            or (data.get("Data", {}).get("Url") if isinstance(data.get("Data"), dict) else None)
            or (data.get("Data", {}).get("downloadUrl") if isinstance(data.get("Data"), dict) else None)
            or (data.get("Data", {}).get("DownloadUrl") if isinstance(data.get("Data"), dict) else None)
        )
        if url:
            log.info("Arquivo pronto! Baixando de: %s", url[:80])
            file_resp = requests.get(url, timeout=120)
            file_resp.raise_for_status()
            log.info("Baixados %d bytes.", len(file_resp.content))
            return file_resp.content

        log.info("Aguardando arquivo... (%ds / %ds)", aguardado, max_espera)
        time.sleep(intervalo)
        aguardado += intervalo

    raise TimeoutError(f"Arquivo não ficou pronto em {max_espera}s.")


# ---------------------------------------------------------------------------
# 4. Parsear Excel
# ---------------------------------------------------------------------------
def parsear_excel(content: bytes) -> list[list]:
    wb = openpyxl.load_workbook(io.BytesIO(content), read_only=True, data_only=True)
    ws = wb.active
    rows = [list(row) for row in ws.values]
    wb.close()
    log.info("Excel parseado: %d linhas × %d colunas.", len(rows), len(rows[0]) if rows else 0)
    return rows


# ---------------------------------------------------------------------------
# 5. Upload Google Sheets
# ---------------------------------------------------------------------------
def upload_google_sheets(rows: list[list]) -> None:
    def _limpar(v):
        if v is None:
            return ""
        if isinstance(v, (int, float)):
            return v
        return str(v)

    linhas = [[_limpar(c) for c in row] for row in rows]

    # Força colunas de SKU como texto puro para evitar conversão numérica
    if linhas:
        header = [str(h).strip().lower() for h in linhas[0]]
        sku_cols = [i for i, h in enumerate(header) if "sku" in h]
        for row in linhas[1:]:
            for i in sku_cols:
                if i < len(row) and row[i] != "":
                    row[i] = str(row[i])

    log.info("Enviando %d linhas para Google Sheets…", len(linhas))

    sa_info = json.loads(os.environ["GOOGLE_SERVICE_ACCOUNT_JSON"])
    creds   = Credentials.from_service_account_info(sa_info, scopes=[
        "https://www.googleapis.com/auth/spreadsheets",
        "https://www.googleapis.com/auth/drive",
    ])
    gc    = gspread.authorize(creds)
    sheet = gc.open_by_key(SPREADSHEET_ID)

    try:
        ws = sheet.worksheet(TARGET_TAB)
    except gspread.exceptions.WorksheetNotFound:
        ws = sheet.add_worksheet(title=TARGET_TAB, rows=1, cols=1)
        log.info("Aba '%s' criada.", TARGET_TAB)

    # Redimensiona para o tamanho exato antes de limpar/atualizar,
    # evitando ultrapassar o limite de 10 milhões de células do Google Sheets
    num_rows = len(linhas)
    num_cols = len(linhas[0]) if linhas else 1
    ws.resize(rows=num_rows, cols=num_cols)
    ws.clear()

    # Envia em lotes de 5000 linhas para evitar erro 500 do Sheets API (payload grande demais)
    LOTE = 5000
    for inicio in range(0, num_rows, LOTE):
        lote = linhas[inicio:inicio + LOTE]
        cell_range = f"A{inicio + 1}"
        ws.update(lote, cell_range, value_input_option="RAW")
        log.info("Lote enviado: linhas %d–%d de %d", inicio + 1, inicio + len(lote), num_rows)

    log.info("Aba '%s' atualizada com %d linhas × %d colunas.", TARGET_TAB, num_rows, num_cols)


# ---------------------------------------------------------------------------
# Helpers
# ---------------------------------------------------------------------------
def _headers(token: str, customer_id: str, plan_id: str) -> dict:
    return {
        "accept":         "application/json, text/plain, */*",
        "accept-language":"pt-BR,pt;q=0.9",
        "authorization":  f"Bearer {token}",
        "customerid":     customer_id,
        "customerplanid": plan_id,
        "language":       "pt-BR",
        "origin":         GE_APP,
        "referer":        f"{GE_APP}/",
    }


# ---------------------------------------------------------------------------
# Main
# ---------------------------------------------------------------------------
def main():
    email    = os.environ["GE_EMAIL"]
    password = os.environ["GE_PASSWORD"]

    auth_data            = ge_login(email, password)
    token, cid, plan_id = _extrair_auth(auth_data)

    hoje   = datetime.now(timezone.utc).date()
    meio   = hoje - timedelta(days=SPLIT_DAYS)       # ponto de corte
    antigo = hoje - timedelta(days=EXPORT_DAYS)       # início da janela

    # Período 1: 45-90 dias atrás (dados mais antigos)
    log.info("=== Período 1: %s → %s ===", antigo, meio)
    rid1   = ge_solicitar_exportacao(token, cid, plan_id, antigo.strftime("%Y-%m-%d"), meio.strftime("%Y-%m-%d"))
    rows1  = parsear_excel(ge_aguardar_e_baixar(token, cid, plan_id, rid1, max_espera=3600, intervalo=20))

    # Período 2: 0-45 dias atrás (dados mais recentes)
    log.info("=== Período 2: %s → %s ===", meio, hoje)
    rid2   = ge_solicitar_exportacao(token, cid, plan_id, meio.strftime("%Y-%m-%d"), hoje.strftime("%Y-%m-%d"))
    rows2  = parsear_excel(ge_aguardar_e_baixar(token, cid, plan_id, rid2, max_espera=3600, intervalo=20))

    if not rows1 and not rows2:
        raise ValueError("Ambos os arquivos Excel estão vazios.")

    # Mescla: cabeçalho do período 1 + dados de ambos (sem repetir cabeçalho do período 2)
    if rows1 and rows2:
        rows = rows1 + rows2[1:]   # rows2[0] é o cabeçalho duplicado
    else:
        rows = rows1 or rows2

    log.info("Total após mesclagem: %d linhas.", len(rows))

    upload_google_sheets(rows)
    log.info("✅ Sync concluído!")


if __name__ == "__main__":
    main()
