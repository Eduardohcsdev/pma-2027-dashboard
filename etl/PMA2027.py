#!/usr/bin/env python
# coding: utf-8

# ## PMA 2027
# 
# null

# In[7]:


get_ipython().system('pip install python-dotenv')


# In[8]:


import os
import io
import re
import json
import base64
import requests
import unicodedata
import msal
import pandas as pd
from dotenv import load_dotenv

# =======================================================
# 1. CARREGAR VARIÁVEIS DO AMBIENTE (.env)
# =======================================================
print("Carregando credenciais do ambiente...")
load_dotenv('./builtin/.env', override=True) # Ajuste o caminho do seu .env se necessário

# Credenciais GitHub
GITHUB_TOKEN = os.getenv("GITHUB_TOKEN")
REPO_OWNER = os.getenv("REPO_OWNER")
REPO_NAME = os.getenv("REPO_NAME")
FILE_PATH = os.getenv("FILE_PATH") # Ex: 'index.html'

# Credenciais SharePoint
TENANT_ID = os.getenv("TENANT_ID") 
CLIENT_ID = os.getenv("CLIENT_ID")
CLIENT_SECRET = os.getenv("CLIENT_SECRET")
USERNAME = os.getenv("username_microsoft")
PASSWORD = os.getenv("password_microsoft")
SHAREPOINT_URL = os.getenv("SHAREPOINT_URL_RAIZ") # Ex: https://empresa.sharepoint.com
SHAREPOINT_SITE = os.getenv("SHAREPOINT_SITE")    # Ex: /sites/SNGM
SHAREPOINT_DOC = os.getenv("SHAREPOINT_DOC")      

# Caminho do Template no Lakehouse
TEMPLATE_PATH = '/lakehouse/default/Files/template_dashboard.html'

# Configuração da Planilha Fonte no SharePoint
PASTA_PLANILHA = "Projetos/PMA2027" # Altere para a pasta onde a planilha do PMA está salva
NOME_PLANILHA = "Base_de_dados_Para_o_dashboard.xlsx"

# =======================================================
# 2. FUNÇÃO DE AUTENTICAÇÃO NO SHAREPOINT (MSAL)
# =======================================================
def get_acesstoken():
    AUTHORITY = f"https://login.microsoftonline.com/{TENANT_ID}"
    SCOPE = [f"{SHAREPOINT_URL}/.default"]

    app = msal.ConfidentialClientApplication(
        client_id=CLIENT_ID,
        client_credential=CLIENT_SECRET,
        authority=AUTHORITY
    )

    result = app.acquire_token_by_username_password(
        username=USERNAME,
        password=PASSWORD,
        scopes=SCOPE
    )

    if "access_token" in result:
        print("✅ Token do SharePoint gerado com sucesso!")
        return result['access_token']
    else:
        print("❌ Erro ao obter o token do SharePoint:")
        print("Erro:", result.get("error"))
        print("Descrição:", result.get("error_description"))
        return None

# =======================================================
# 3. BAIXAR E LER A PLANILHA DO SHAREPOINT
# =======================================================
# Configuração do caminho exato da nova planilha
NOME_PLANILHA = "02. Plataforma - PMA_2027.xlsx"
RELATIVE_URL = f"{SHAREPOINT_SITE}/Shared Documents/General/PMA 2027/0. Fichas preenchidas/{NOME_PLANILHA}"
# =======================================================
# 3. BAIXAR E LER A PLANILHA DO SHAREPOINT
# =======================================================
token_sp = get_acesstoken()
if not token_sp:
    raise Exception("Falha na autenticação do SharePoint. Processo interrompido.")

# Constrói o URL de download da API REST do SharePoint
base_url = f"{SHAREPOINT_URL}{SHAREPOINT_SITE}/_api/web"
download_url = f"{base_url}/GetFileByServerRelativeUrl('{RELATIVE_URL}')/$value"

headers_sp = {
    'Authorization': f'Bearer {token_sp}'
}

print("=====================================")
print(f"Tentando baixar deste caminho exato: {RELATIVE_URL}")
print("=====================================")

response_sp = requests.get(download_url, headers=headers_sp)

if response_sp.status_code == 200:
    print("✅ Planilha baixada com sucesso!")
    excel_bytes = io.BytesIO(response_sp.content)
else:
    print(f"❌ Erro ao baixar a planilha: {response_sp.status_code}")
    print(response_sp.text)
    raise Exception("Falha no download da planilha.")

print("Lendo abas com o Pandas...")
# LÊ A PLANILHA E CRIA A VARIÁVEL 'base'
base = pd.read_excel(excel_bytes, sheet_name='Base_BI')
oes = pd.read_excel(excel_bytes, sheet_name='Base_OE').dropna(how='all')
ader = pd.read_excel(excel_bytes, sheet_name='Base_Aderência')

# =======================================================
# 4. PROCESSAR OS DADOS E MONTAR O JSON (merge: Base_BI['diretriz.1'] -> Base_Aderência['ID'])
# =======================================================
def montar_dados(base, ader, oes):
    """Chaves do modelo:  Base_BI['diretriz.1'] (nº da diretriz)  ->  Base_Aderência['ID'] (nº da diretriz).
    A Base_Aderência traz tema, desafio, texto da diretriz e aderência a cada OE; a Base_BI traz iniciativa x diretriz."""
    vazio = lambda v: v is None or (isinstance(v, float) and pd.isna(v)) or str(v).strip().lower() in ('', 'nan', 'em branco')
    txt = lambda v: None if vazio(v) else str(v).strip()
    for d in (base, ader, oes): d.columns = [str(c).strip() for c in d.columns]

    def prefixo(v, chaves, padrao):
        v = txt(v)
        if v is None: return padrao, None
        for c in chaves:
            if v.lower().startswith(c.lower()): return c, v[len(c):].strip(' -–:()') or None
        return padrao if padrao != 'Outro' else 'Outro', v

    def num(v):
        if vazio(v) or str(v).strip().upper() == 'NÃO INDICADO': return None
        return ('%g' % v).replace('.', ',') if isinstance(v, (int, float)) else str(v).strip()

    # ---- Objetivos estratégicos (Base_OE): coluna A = "Nome do OE" + “texto do que almeja”
    def divide(c):
        c = str(c).strip(); i = c.find('\u201c')
        return (c[:i].strip(' -–\n'), c[i:].strip()) if i > 0 else (c, None)
    oes = oes.dropna(how='all').copy()
    oes['_n'] = oes['Objetivo_Estrategico'].map(lambda c: divide(c)[0])
    oes['_a'] = oes['Objetivo_Estrategico'].map(lambda c: divide(c)[1])
    OE = []
    for i, nome in enumerate(dict.fromkeys(oes['_n']), 1):
        s = oes[oes['_n'] == nome]
        OE.append(dict(id=i, nome=nome, almeja=s['_a'].iloc[0],
                       visao=[dict(t=str(r.Tema_Visao_Futuro).strip(), d=str(r.Descricao_Visao_Futuro).strip()) for r in s.itertuples()]))

    # ---- Diretrizes: 1 linha por ID na Base_Aderência (77) com a aderência a cada OE
    dirs = []
    for did, g in ader.dropna(subset=['ID']).groupby('ID', sort=True):
        r = g.iloc[0]
        ad = {int(re.search(r'\d+', str(o)).group()): int(c) for o, c in zip(g['Objetivo'], g['Codigo_Aderencia'])}
        dirs.append(dict(i=int(did), tema=str(r['Tema']).strip(), desafio=str(r['Desafio']).strip(), txt=str(r['Diretriz']).strip(), ad=ad))
    D = {d['i']: d for d in dirs}

    # ---- Iniciativas: 1 por ID; diretrizes = todos os 'diretriz.1' numéricos válidos das linhas da iniciativa
    b = base.dropna(subset=['ID da iniciativa']).copy()
    ini = []
    for id_, g in b.groupby('ID da iniciativa', sort=True):
        r = g.apply(lambda s: s.dropna().iloc[0] if s.notna().any() else None)
        ids = sorted(set(pd.to_numeric(g['diretriz.1'], errors='coerce').dropna().astype(int)) & set(D))
        m = re.search(r'\d', str(r['OE vinculada'])); oeV = int(m.group()) if m else 0
        nome = [x.strip() for x in str(r['Nome da iniciativa']).split('\n') if x.strip()]
        sit, sit_obs = prefixo(r['Situação'], ['Em execução', 'Em validação', 'Em fase de estruturação/planejamento'], 'Outro')
        if sit == 'Outro':
            mm = re.match(r'(Prevista para iniciar em \d{4})', str(txt(r['Situação']) or ''), re.I)
            if mm: sit, sit_obs = mm.group(1).capitalize(), None
            elif txt(r['Situação']) is None: sit = 'Não informada'
        nat, nat_obs = prefixo(r['Natureza da Iniciativa'], ['Regulação/Normativo', 'Articulação', 'Projeto', 'Estudo', 'Evento', 'Ação'], 'Não informada')
        ini.append(dict(id=str(id_).strip(), nome=nome[0] if nome else str(id_), curto=nome[-1] if len(nome) > 1 else None,
                        desc=txt(r['Breve Descrição (incluir problema)']), resultado=txt(r['Objetivo da iniciativa']) or '',
                        sit=sit, sit_obs=sit_obs, unidade=txt(r['Unidade responsável']) or 'Não informada', nat=nat, nat_obs=nat_obs,
                        mj=num(r['Meta junho']), md=num(r['Meta Dezembro']), oeV=oeV, dirs=ids,
                        temas=sorted({D[i]['tema'] for i in ids}),
                        ader=max([D[i]['ad'].get(oeV, 0) for i in ids]) if ids and oeV else None))
    print('iniciativas', len(ini), '| sem diretriz válida:', [i['id'] for i in ini if not i['dirs']])
    print('situações:', sorted({i['sit'] for i in ini}), '| naturezas:', sorted({i['nat'] for i in ini}))
    return dict(oe=OE, dirs=dirs, ini=ini)

DATA = montar_dados(base, ader, oes)

# =======================================================
# 5. INJETAR DADOS NO HTML
# =======================================================
print("Injetando dados no Template HTML...")
with open(TEMPLATE_PATH, 'r', encoding='utf-8') as file:
    html_template = file.read()

# Verificação de integridade: impede publicar uma página quebrada se o template do Lakehouse estiver cortado
if html_template.count('/*__DATA__*/') != 1 or html_template.count('</script>') < 2 or not html_template.rstrip().endswith('</html>'):
    raise Exception(f"Template incompleto no Lakehouse ({len(html_template)} caracteres; termina em {html_template.strip()[-25:]!r}). Reenvie o template_dashboard.html pelo botão Upload do Lakehouse.")

json_data = json.dumps(DATA, ensure_ascii=False)
print('Texto com "<!--":', '<!--' in json_data, '| com "<script":', '<script' in json_data.lower())
json_data = json_data.replace('<', '\\u003c')  # evita que o navegador "engula" o <script> da página
novo_html = html_template.replace('/*__DATA__*/', f'const DATA={json_data};')

# =======================================================
# 6. ENVIAR PARA O GITHUB PAGES
# =======================================================
print("Subindo pro GitHub...")
github_url = f'https://api.github.com/repos/{REPO_OWNER}/{REPO_NAME}/contents/{FILE_PATH}'
headers_gh = {
    'Authorization': f'token {GITHUB_TOKEN}', 
    'Accept': 'application/vnd.github.v3+json'
}

response_get = requests.get(github_url, headers=headers_gh)
file_sha = response_get.json()['sha'] if response_get.status_code == 200 else None

html_base64 = base64.b64encode(novo_html.encode('utf-8')).decode('utf-8')

payload = {
    'message': 'Atualização automática via Fabric (MME SharePoint)', 
    'content': html_base64
}
if file_sha: payload['sha'] = file_sha

response_put = requests.put(github_url, headers=headers_gh, json=payload)

if response_put.status_code in [200, 201]:
    print("✅ Sucesso! Dashboard PMA 2027 atualizado no GitHub Pages.")
else:
    print(f"❌ Erro ao atualizar o GitHub: {response_put.status_code}")
    print(response_put.text)

