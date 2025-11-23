
# Streamlit Dashboard - Obra Alto Padrão

## O que está aqui
Projeto Streamlit que consome a sua planilha de obra (Excel ou Google Sheets via service account) e gera:
- Curva S física (planejado x executado)
- Curva S financeira (pago x total)
- % Físico ponderado por Peso %
- % Financeiro (Pago / Total)
- Painel de pendências com filtro e gráficos
- Estoque com alerta <10%
- Checklist de entrega

## Como usar localmente
1. Instale Python 3.8+
2. Crie e ative um ambiente virtual:
   ```bash
   python -m venv venv
   source venv/bin/activate   # mac/linux
   venv\Scripts\activate    # windows
   pip install -r requirements.txt
   ```
3. Coloque o arquivo `obra_template.xlsx` (já incluído) na mesma pasta do `app.py` ou faça upload pelo widget do app.
4. Rode:
   ```bash
   streamlit run app.py
   ```
5. Abra o link mostrado (normalmente http://localhost:8501) no celular ou desktop.

## Google Sheets via Service Account
1. Crie uma service account no Google Cloud Console e gere uma chave JSON.
2. Compartilhe sua planilha com o e-mail da service account (role 'Viewer' ou 'Editor').
3. No app, escolha "Google Sheets (service account)", faça upload do JSON e cole o Sheet ID.

## Deploy no Streamlit Cloud (grátis)
1. Crie um repositório no GitHub com estes arquivos.
2. No Streamlit Cloud, conecte o repositório e faça deploy.
3. Se quiser usar Google Sheets, configure secrets: `GSPREAD_JSON` com o JSON da service account (ou faça upload no app manualmente).

## Observações
- O app tenta usar as abas com os nomes: `Cronograma`, `Controle Financeiro`, `Pendências Diárias`, `Estoque Acabamentos`, `Checklist Entrega`. Se os nomes forem diferentes, ajuste no Excel/Sheets ou renomeie as abas.
- O app lê a coluna `% Executado` como valor 0..1 (ou 0..100 — tenta normalizar).
- Se tiver dúvidas, cole aqui o print do erro e eu ajudo a ajustar.
