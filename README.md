# Painel de Monitoramento — Plano de Metas e Ações (PMA) 2027

Painel interativo desenvolvido pela **Secretaria Nacional de Geologia, Mineração e Transformação Mineral (SNGM/MME)** a partir dos dados elaborados pelo **Departamento de Planejamento e Política Mineral (DPPM/MME)** para acompanhamento da execução do **PMA 2027** e seu alinhamento ao **Plano Nacional de Mineração 2050 (PNM 2050)**.

🔗 **Acesse o painel online:** [Visualizar Dashboard PMA 2027 (GitHub Pages)](https://eduardohcsdev.github.io/pma-2027-dashboard/)

---

## Arquitetura e Fluxo de Atualização

O painel funciona de forma estática no **GitHub Pages**, alimentado por um pipeline automatizado em Python executado em notebook no **Microsoft Fabric / Power BI**:

```text
[SharePoint MME (.xlsx)] 
       │  (Autenticação MSAL + API REST SharePoint)
       ▼
[Notebook Python — Microsoft Fabric]
       │  (Tratamento via Pandas + Cruzamento de Diretrizes/OEs)
       ▼
[Injeção JSON no template_dashboard.html (Lakehouse)]
       │  (Commit via API REST do GitHub)
       ▼
[index.html — GitHub Pages]
```

1. **Extração:** O script autentica no SharePoint institucional via `msal` e baixa a planilha `02. Plataforma - PMA_2027.xlsx`.
2. **Transformação:** Lê as abas `Base_BI`, `Base_OE` e `Base_Aderência`, consolidando iniciativas, objetivos estratégicos, visão de futuro, metas intermediárias/finais e graus de aderência.
3. **Carga e Publicação:** Substitui o marcador `/*__DATA__*/` no `template_dashboard.html` pelo objeto `const DATA = {...};` e realiza o `PUT` via API do GitHub atualizando o `index.html`.

---

## Estrutura do Repositório

* `index.html`: Aplicação web final (HTML/CSS/JS) publicada no GitHub Pages.
* `img/capa/`: Elementos visuais de identidade (`capa-pma.jpg` e `cabecalho.png`).
* `img/icones/`: Ícones temáticos dos 9 eixos estratégicos do PMA 2027.
* `etl/PMA_2027.py`: Código-fonte do pipeline ETL executado no Microsoft Fabric.
* `etl/template_dashboard.html`: Template base utilizado pelo pipeline para injeção dos dados.

---

## Configuração do Ambiente (Microsoft Fabric)

Para executar o pipeline de atualização, o arquivo `.env` no ambiente do notebook (`./builtin/.env`) deve conter as seguintes variáveis:

```env
# GitHub
GITHUB_TOKEN=seu_personal_access_token
REPO_OWNER=usuario_ou_organizacao
REPO_NAME=nome_do_repositorio
FILE_PATH=index.html

# Microsoft / SharePoint
TENANT_ID=id_do_tenant_azure
CLIENT_ID=id_do_aplicativo
CLIENT_SECRET=segredo_do_aplicativo
username_microsoft=usuario@mme.gov.br
password_microsoft=sua_senha
SHAREPOINT_URL_RAIZ=[https://suaorganizacao.sharepoint.com](https://suaorganizacao.sharepoint.com)
SHAREPOINT_SITE=/sites/SNGM
```

---

## Manutenção

* **Atualizar apenas os dados do painel:** Edite a planilha oficial no SharePoint e execute novamente o notebook no Microsoft Fabric.
* **Alterar layout, textos fixos ou gráficos:** Edite o arquivo `template_dashboard.html`, faça o upload da nova versão para `/lakehouse/default/Files/template_dashboard.html` no Fabric e rode o notebook para republicar o `index.html`.
