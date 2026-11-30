# Projeto BI — Resultados Comerciais 2026

Painel Streamlit conectado diretamente à planilha compartilhada no Google Sheets.
Os dados são atualizados sob demanda pelo botão **Atualizar Dados**.
Os painéis usam a identidade visual de Paulo Lopes Advogados; mantenha
`logo-paulo-lopes.jpg` no projeto para que o Streamlit e a exportação HTML exibam
a marca.

## Preparação

```powershell
python -m pip install -r requirements.txt
python -m streamlit run app.py
```

O painel será aberto em `http://localhost:8501`.

## Filtro de período

Use o seletor no topo para ver **Total Geral** ou um mês específico. No total,
a meta é a soma das metas de todos os meses disponíveis; ao selecionar um mês,
o progresso usa somente a meta e as entradas daquele mês. Os cartões, gráficos,
resumo e lista de contratos acompanham o período selecionado.

## Acesso à planilha

O app lê a aba `RESULTADO` e as abas mensais da planilha. Para que o Streamlit
Cloud possa acessá-la sem credenciais, configure o compartilhamento como
**qualquer pessoa com o link pode visualizar**. Os dados vêm exclusivamente do
Google Sheets, sem fallback para planilhas Excel locais. O cache expira em
30 segundos, cada requisição inclui um parâmetro
anticache e o botão **Atualizar Dados** limpa o cache do Streamlit e busca os
dados novamente. A tela informa a data e hora da última sincronização com o fuso
horário local.

## Publicação no Streamlit Cloud

Publique o repositório no GitHub e configure o arquivo principal como
`projeto-bi/app.py` (ou `app.py` se o repositório tiver como raiz esta pasta).
O `requirements.txt` desta pasta será usado para instalar as dependências.

## Exportar painel estático para compartilhamento

```powershell
python build_dashboard_html.py
```

O comando gera `dashboard-diretoria.html` a partir dos CSVs em `data/`, que podem
ser criados localmente pelo script `generate_data.py` usando `contratos-fechados.xlsx`.
Esses arquivos são ignorados pelo Git para evitar publicar dados locais de clientes.
