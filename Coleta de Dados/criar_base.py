# --- Imports ---

import requests
import time
import os
import sys
from datetime import datetime, timezone
from zoneinfo import ZoneInfo
from openpyxl.cell.cell import ILLEGAL_CHARACTERS_RE
from openpyxl import Workbook, load_workbook


# --- Variáveis Globais ---

# Retorno esperado
API_URL = 'https://arctic-shift.photon-reddit.com/api/comments/search'
COMMENT_FIELDS = [
    'id',
    'parent_id',
    'link_id',
    'body',
    'author',
    'created_utc',
    'score',
    'subreddit',
    'author_flair_text'
]

# Parâmetros do Excel
PATH_CANDIDATOS = 'posts_candidatos.xlsx'
PATH_BASE = 'BASE_COMENTARIOS.xlsx'
COLS_BASE = [
    'comentario-pai', 'id', 'comentario', 'responde_a', 'naju', 'becky', 'derick',
    'subreddit', 'author_flair_text', 'score', 'created_utc'
]
LARGURAS = (60, 10, 80, 12, 8, 8, 8, 20, 24, 12, 20)

# Parâmetros da API
BATCH_LIMIT = 50
MAX_RETRIES = 6
RETRY_DELAY = 10
RETRY_MAX_WAIT = 120
REQUEST_TIMEOUT = 60
FAILED_ROUNDS = 3
FAILED_ROUND_PAUSE = 90
HEADERS = {
    'User-Agent': (
        'Mozilla/5.0 (Windows NT 10.0; Win64; x64) '
        'AppleWebKit/537.36 (KHTML, like Gecko) '
        'Chrome/128.0.0.0 Safari/537.36'
    ),
    'Accept': 'application/json, text/plain, */*'
}


# --- Utilidades ---

def limpar(value):
    """Normalização do texto para evitar caracteres que o Openpyxl rejeita."""

    if isinstance(value, str):
        value = ILLEGAL_CHARACTERS_RE.sub('', value)
        return value[:32000]
    return value

def tirar_prefixo(value):
    """Remove o prefixo do Reddit (t1_, t3_) de um id."""

    value = value or ''
    if len(value) > 3 and value[2] == '_' and value[0] == 't':
        return value[3:]
    return value

def eh_post(parent_id):
    """Verdadeiro se o pai do comentário é o próprio post."""

    return (parent_id or '').startswith('t3_')

def converter_data_publicacao(timestamp):
    """Converte timestamp Unix UTC para data/hora de Brasília, compatível com Excel."""
    if timestamp in (None, ''):
        return None
    try:
        data_utc = datetime.fromtimestamp(float(timestamp), tz=timezone.utc)
        # O Excel não armazena fuso horário; salvamos a hora local de Brasília.
        return data_utc.astimezone(ZoneInfo('America/Sao_Paulo')).replace(tzinfo=None)
    except (TypeError, ValueError, OSError, OverflowError):
        return None

def foi_apagado(text):
    """Verdadeiro se o texto foi removido ou está vazio."""

    return (text or '').strip() in ('[deleted]', '[removed]', '')

def texto_completo_post(post):
    """Título e corpo do post juntos."""

    titulo = (post.get('title') or '').strip()
    corpo = (post.get('selftext') or '').strip()
    if foi_apagado(corpo):
        return titulo

    return f'{titulo}\n\n{corpo}'


# --- Leitura dos posts ---

def carregar_posts():
    """Lê todos os posts do Excel de candidatos."""

    wb = load_workbook(PATH_CANDIDATOS, read_only=True, data_only=True)
    ws = wb.active

    linhas = ws.iter_rows(values_only=True)
    cabecalho = [str(h).strip() if h is not None else '' for h in next(linhas)]

    try:
        idx = {nome: cabecalho.index(nome) for nome in ('id', 'subreddit', 'titulo', 'corpo')}
    except ValueError as e:
        wb.close()
        raise RuntimeError(f'Cabeçalho inesperado em {PATH_CANDIDATOS}: {cabecalho}') from e

    posts = []

    for r in linhas:
        r = tuple(r) + (None,) * max(0, len(cabecalho) - len(r))
        pid = r[idx['id']]
        if not pid:
            continue
        posts.append({
            'id': str(pid),
            'subreddit': r[idx['subreddit']] or '',
            'title': r[idx['titulo']] or '',
            'selftext': r[idx['corpo']] or ''
        })

    wb.close()
    return posts


# --- Funções da API ---

def fetch_comments_page(post_id, after_ts):
    """Uma página de comentários, None se a API falhou."""

    params = {
        'link_id': post_id,
        'limit': BATCH_LIMIT,
        'sort': 'asc',
        'fields': ','.join(COMMENT_FIELDS)
    }

    if after_ts is not None:
        params['after'] = after_ts

    for tentativa in range(1, MAX_RETRIES + 1):
        try:
            resp = requests.get(API_URL, params=params, headers=HEADERS, timeout=REQUEST_TIMEOUT)
            if resp.status_code == 200:
                return resp.json().get('data', [])
            print(f'    ⚠️ Erro {resp.status_code} | Tentativa {tentativa}/{MAX_RETRIES} | {resp.text[:120]}')
        except requests.exceptions.RequestException as e:
            print(f'    ⚠️ Erro de conexão: {e} | Tentativa {tentativa}/{MAX_RETRIES}')

        if tentativa < MAX_RETRIES:
            espera = min(RETRY_DELAY * 2 ** (tentativa - 1), RETRY_MAX_WAIT)
            print(f'     aguardando {espera}s...')
            time.sleep(espera)

    return None


def fetch_all_comments(post_id):
    """Todos os comentários do post, None se alguma página falhar."""

    comentarios = {}
    after_ts = None

    while True:
        page = fetch_comments_page(post_id, after_ts)
        if page is None:
            return None
        if not page:
            break
        novos = 0
        for c in page:
            cid = c.get('id')
            if cid and cid not in comentarios:
                comentarios[cid] = c
                novos += 1
        print(f'     ... {len(comentarios)} comentários baixados')
        if len(page) < BATCH_LIMIT:
            break
        last_ts = max(int(c.get('created_utc') or 0) for c in page)
        if novos == 0:
            after_ts = last_ts + 1
        elif after_ts is None:
            after_ts = last_ts - 1
        else:
            after_ts = max(last_ts - 1, after_ts)
        time.sleep(1)

    return list(comentarios.values())


# --- Árvore de comentários ---

def montar_arvore(comentarios):
    """(por_id, filhos, raizes). Pai ausente na base vira raiz."""

    por_id = {c['id']: c for c in comentarios}
    filhos = {}
    raizes = []

    for c in comentarios:
        pai_raw = c.get('parent_id') or ''
        pai = tirar_prefixo(pai_raw)
        if eh_post(pai_raw) or pai not in por_id:
            raizes.append(c)
        else:
            filhos.setdefault(pai, []).append(c)

    return por_id, filhos, raizes


def ordenar_irmaos(lista):
    """Ordena por score (maior primeiro) e depois por data."""

    return sorted(lista, key=lambda c: (-(c.get('score') or 0), c.get('created_utc') or 0))


def fazer_linhas(post, comentarios):
    """Uma linha por comentário, na ordem da árvore."""

    texto_post = texto_completo_post(post)
    por_id, filhos, raizes = montar_arvore(comentarios)
    linhas = []

    for raiz in ordenar_irmaos(raizes):
        pilha = [(raiz, True)]
        while pilha:
            no, eh_raiz = pilha.pop()
            if eh_raiz:
                comentario_pai = texto_post
                responde_a = None
            else:
                pai = por_id[tirar_prefixo(no.get('parent_id'))]
                comentario_pai = pai.get('body') or ''
                responde_a = pai['id']
            linhas.append({
                'comentario-pai': comentario_pai,
                'id': no['id'],
                'comentario': no.get('body') or '',
                'responde_a': responde_a,
                'subreddit': no.get('subreddit') or post.get('subreddit') or '',
                'author_flair_text': no.get('author_flair_text') or '',
                'score': no.get('score'),
                'created_utc': converter_data_publicacao(no.get('created_utc'))
            })
            for filho in reversed(ordenar_irmaos(filhos.get(no['id'], []))):
                pilha.append((filho, False))

    return linhas


# --- Excel da base ---

def adicionar_comentarios(linhas):
    """Acrescentar linhas ao Excel."""

    while True:
        try:
            if os.path.exists(PATH_BASE):
                wb = load_workbook(PATH_BASE)
                ws = wb.active
                cabecalhos_existentes = [
                    str(ws.cell(row=1, column=col).value).strip()
                    if ws.cell(row=1, column=col).value is not None else ''
                    for col in range(1, ws.max_column + 1)
                ]
                for nome in COLS_BASE:
                    if nome not in cabecalhos_existentes:
                        ws.cell(row=1, column=ws.max_column + 1, value=nome)
                        cabecalhos_existentes.append(nome)
            else:
                wb = Workbook()
                ws = wb.active
                ws.title = 'comentarios'
                ws.append(COLS_BASE)
                ws.freeze_panes = 'A2'
            indices = {
                str(ws.cell(row=1, column=col).value).strip(): col
                for col in range(1, ws.max_column + 1)
                if ws.cell(row=1, column=col).value is not None
            }
            for l in linhas:
                nova_linha = ws.max_row + 1
                for nome, valor in l.items():
                    if nome in indices:
                        ws.cell(row=nova_linha, column=indices[nome], value=limpar(valor))
            for col, w in enumerate(LARGURAS, start=1):
                ws.column_dimensions[ws.cell(row=1, column=col).column_letter].width = w
            coluna_data = indices.get('created_utc')
            if coluna_data:
                for linha_excel in range(2, ws.max_row + 1):
                    celula = ws.cell(row=linha_excel, column=coluna_data)
                    if isinstance(celula.value, (int, float)):
                        celula.value = converter_data_publicacao(celula.value)
                    if isinstance(celula.value, datetime):
                        celula.number_format = 'dd/mm/yyyy hh:mm:ss'
            ws.auto_filter.ref = f'A1:{ws.cell(row=1, column=ws.max_column).column_letter}{ws.max_row}'
            wb.save(PATH_BASE)
            return

        except PermissionError:
            input(f'❌ Não consegui gravar em {PATH_BASE}. Feche o arquivo no Excel e aperte Enter.')


# --- Funções de Processamento ---

def processar_post(post):
    """Baixa os comentários de um post e grava no Excel."""

    print(f'  ⏬ Baixando todos os comentários de {post["id"]}...')
    comentarios = fetch_all_comments(post['id'])

    if comentarios is None:
        print('  ❌ Falha ao baixar os comentários. Post NÃO gravado.')
        return False

    if not comentarios:
        print('  ⚠️ A API não retornou nenhum comentário. Post NÃO gravado.')
        return False

    linhas = fazer_linhas(post, comentarios)
    adicionar_comentarios(linhas)
    print(f'  ✅ {len(linhas)} linhas gravadas em {PATH_BASE}')
    return True


def coletar_comentarios():
    """Percorre todos os posts, com rodadas extras para os que falharem."""

    if not os.path.exists(PATH_CANDIDATOS):
        print(f'❌ Não encontrei {PATH_CANDIDATOS}. Rode o script 1 antes.')
        sys.exit(1)

    pendentes = carregar_posts()
    print(f'Posts a processar: {len(pendentes)}')

    try:
        for rodada in range(FAILED_ROUNDS + 1):
            if rodada > 0:
                print(f'\n🔁 Rodada extra {rodada}/{FAILED_ROUNDS}: {len(pendentes)} posts falharam. Aguardando {FAILED_ROUND_PAUSE}s...')
                time.sleep(FAILED_ROUND_PAUSE)
            falhas = []
            for n, post in enumerate(pendentes, start=1):
                print(f'\n📌 POST {n}/{len(pendentes)} | {post["id"]} | r/{post["subreddit"]}')
                print(f'   {post["title"]}')
                if not processar_post(post):
                    falhas.append(post)
            pendentes = falhas
            if not pendentes:
                break

    except KeyboardInterrupt:
        print('\n⛔ Encerrado por você.')
        return

    if pendentes:
        ids = ', '.join(p['id'] for p in pendentes)
        print(f'\n⚠️ {len(pendentes)} posts não foram gravados: {ids}')
    else:
        print('\n✅ Todos os comentários foram coletados.')


# --- Execução ---

if __name__ == '__main__':
    coletar_comentarios()
