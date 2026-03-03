# Chorojô • Vendas & Estoque (Streamlit)

Este app foi criado a partir da planilha **CHOROJÔ - Planilha Geral.xlsx**.

## O que ele faz
- Cadastro de produtos (código, nome, categoria, valor, canal, status, obs)
- Registro de **entrada** (IN) e **venda/saída** (OUT) com validação de estoque
- Painel com estoque atual e total vendido
- Importa dados da planilha e exporta de volta para Excel

## Rodar no seu PC
1) Instale o Python 3.10+  
2) No terminal, dentro desta pasta:

```bash
pip install -r requirements.txt
streamlit run app.py
```

## Publicar com link (Streamlit Community Cloud)
1) Crie um repositório no GitHub com estes arquivos (app.py, requirements.txt, README.md).  
2) Acesse o Streamlit Community Cloud e faça o deploy do repositório.  
3) O Streamlit vai gerar um link público do app.

> Observação: o banco de dados local fica em `data/chorojô.db`.
