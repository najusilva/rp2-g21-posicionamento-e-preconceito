# --- Imports ---

import requests
import time
import os
from datetime import datetime, timezone, timedelta
from openpyxl.cell.cell import ILLEGAL_CHARACTERS_RE
from openpyxl import Workbook, load_workbook


# --- Variáveis Globais ---

# Filtros dos posts
API_URL = 'https://arctic-shift.photon-reddit.com/api/posts/search'
SUBREDDITS = ['brasilivre', 'brasil', 'FilosofiaBAR']
START_DATE = datetime(2026, 3, 24, tzinfo=timezone.utc)
END_DATE = datetime(2026, 3, 26, tzinfo=timezone.utc)
MIN_COMMENTS = 100

# Parâmetros de chamada de API
BATCH_LIMIT = 50
MAX_RETRIES = 3
RETRY_DELAY = 3
REQUEST_TIMEOUT = 60
HEADERS = {
    'User-Agent': (
        'Mozilla/5.0 (Windows NT 10.0; Win64; x64) '
        'AppleWebKit/537.36 (KHTML, like Gecko) '
        'Chrome/128.0.0.0 Safari/537.36'
    ),
    'Accept': 'application/json, text/plain, */*'
}

# Parâmetros do Excel
PATH_CANDIDATOS = 'posts_candidatos.xlsx'
COLS_CANDIDATOS = ['id', 'subreddit', 'data_utc', 'titulo', 'corpo']
LARGURAS = (10, 18, 12, 60, 80)
FIELDS = ['id', 'title', 'created_utc', 'num_comments', 'selftext', 'subreddit']


# --- Funções da API ---

def fetch_batch(subreddit, after_ts, before_ts):
    """Lista de posts, [] se não há posts, None se a API falhou."""

    params = {
        'subreddit': subreddit,
        'limit': BATCH_LIMIT,
        'sort': 'desc',
        'after': after_ts,
        'before': before_ts,
        'fields': ','.join(FIELDS)
    }

    for tentativa in range(1, MAX_RETRIES + 1):
        try:
            resp = requests.get(API_URL, params=params, headers=HEADERS, timeout=REQUEST_TIMEOUT)
            if resp.status_code == 422:
                try:
                    erro = resp.json().get('error', '')
                except Exception:
                    erro = resp.text[:300]
                if 'timeout' in str(erro).lower():
                    print(f'    ⚠️ Timeout da API | r/{subreddit} | Tentativa {tentativa}/{MAX_RETRIES}')
                    if tentativa < MAX_RETRIES:
                        espera = RETRY_DELAY * tentativa
                        print(f'     aguardando {espera}s...')
                        time.sleep(espera)
                        continue
                    return None
                print(f'    ❌ Erro 422 na URL: {resp.url} | Corpo da resposta: {resp.text[:500]}')
                return None
            if resp.status_code >= 400:
                print(f'    ❌ Erro {resp.status_code} na URL: {resp.url} | Corpo da resposta: {resp.text[:500]}')
                return None
            return resp.json().get('data', [])
        except requests.exceptions.Timeout:
            print(f'    ⚠️ Timeout de conexão | r/{subreddit} | Tentativa {tentativa}/{MAX_RETRIES}')
            if tentativa < MAX_RETRIES:
                time.sleep(RETRY_DELAY * tentativa)
        except requests.exceptions.RequestException as e:
            print(f'    ⚠️ Erro de conexão: {e}')
            if tentativa < MAX_RETRIES:
                time.sleep(RETRY_DELAY * tentativa)

    return None


def fetch_batch_adaptive(subreddit, after_ts, before_ts):
    """Se a janela der timeout, divide ao meio."""

    resultado = fetch_batch(subreddit, after_ts, before_ts)

    if resultado is not None:
        return resultado

    duracao = before_ts - after_ts

    if duracao <= 5 * 60:
        print(f'    ❌ Não foi possível consultar r/{subreddit} neste intervalo.')
        return None

    meio = after_ts + duracao // 2
    print('    🔄 Reduzindo janela de consulta para tentar novamente...')
    a = fetch_batch_adaptive(subreddit, after_ts, meio)
    b = fetch_batch_adaptive(subreddit, meio, before_ts)

    if a is None or b is None:
        return None

    return a + b


# --- Funções do excel de candidatos ---

def limpar(value):
    """Normalização do texto para evitar caracteres que o Openpyxl rejeita."""

    if isinstance(value, str):
        value = ILLEGAL_CHARACTERS_RE.sub('', value)
        return value[:32000]
    return value


def adicionar_candidatos(linhas):
    """Acrescentar linhas ao Excel."""

    while True:

        try:

            if os.path.exists(PATH_CANDIDATOS):
                wb = load_workbook(PATH_CANDIDATOS)
                ws = wb.active

            else:
                wb = Workbook()
                ws = wb.active
                ws.title = 'candidatos'
                ws.append(COLS_CANDIDATOS)

                for col, w in zip('ABCDE', LARGURAS):
                    ws.column_dimensions[col].width = w
                ws.freeze_panes = 'A2'

            for l in linhas:
                ws.append([limpar(l.get(c)) for c in COLS_CANDIDATOS])

            ws.auto_filter.ref = f'A1:E{ws.max_row}'
            wb.save(PATH_CANDIDATOS)
            return

        except PermissionError:

            input(f'❌ Não consegui gravar em {PATH_CANDIDATOS}. Feche o arquivo no Excel e aperte Enter.')


def fazer_linha(post, subreddit):
    """Formatar linha para inserir no Excel."""

    criado = datetime.fromtimestamp(int(post.get('created_utc') or 0), tz=timezone.utc)

    return {
        'id': post['id'],
        'subreddit': post.get('subreddit', subreddit),
        'data_utc': f'{criado:%Y-%m-%d}',
        'titulo': post.get('title'),
        'corpo': post.get('selftext')
    }


# --- Funções de Varredura ---

def scanear_reddit(subreddit, day_start_ts, day_end_ts):
    """Varre r/subreddit em um dia e grava os candidatos."""

    before_ts = day_end_ts
    novos = []

    while True:
        batch = fetch_batch_adaptive(subreddit, day_start_ts, before_ts)
        if batch is None:
            print(f'    ⚠️ Não foi possível consultar completamente r/{subreddit} neste intervalo.')
            break
        if not batch:
            break
        for post in batch:
            if not post.get('id'):
                continue
            if not ((post.get('num_comments') or 0) > MIN_COMMENTS):
                continue
            novos.append(fazer_linha(post, subreddit))
            print(f"    ➕ {post['id']} | {post.get('num_comments')} comentários | {(post.get('title') or '')[:70]}")
        oldest = min(batch, key=lambda p: p['created_utc'])
        if oldest['created_utc'] <= day_start_ts:
            break
        if len(batch) < BATCH_LIMIT:
            break
        before_ts = oldest['created_utc']
        time.sleep(1)

    if novos:
        adicionar_candidatos(novos)


def coletar_posts():
    """Percorre todos os dias e subreddits do intervalo."""

    current_day = START_DATE

    while current_day <= END_DATE:
        day_start_ts = int(current_day.timestamp())
        day_end_ts = int((current_day + timedelta(days=1)).timestamp())
        print(f'📅 {current_day:%Y-%m-%d}')
        for subreddit in SUBREDDITS:
            print(f'  🔎 r/{subreddit}')
            scanear_reddit(subreddit, day_start_ts, day_end_ts)
        current_day += timedelta(days=1)

    print('✅ Todos os posts foram coletados.')


# --- Execução ---

if __name__ == '__main__':
    coletar_posts()
