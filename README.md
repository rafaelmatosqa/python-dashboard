# Projeto de Automação de Testes

Dashboard corporativo em Python usando Streamlit, Pandas e Plotly.

## Estrutura esperada da planilha

O arquivo deve conter as colunas:

- `componente`
- `id_teste`
- `status`

Status previstos:

- `ENTREGUE`
- `EM ANDAMENTO`
- `REFINAMENTO`
- `PENDENTE REFINAMENTO`
- `NÃO INICIADO`

## Meta configurada

- 500 casos automatizados
- Prazo: 30/12/2026

## Instalação

```bash
pip install -r requirements.txt
```

## Execução

Coloque o arquivo `dados_automacao.xlsx` na mesma pasta do `app.py` e execute:

```bash
streamlit run app.py
```

Também é possível carregar um arquivo Excel ou CSV diretamente pela barra lateral.

## HTML automático

Sempre que o dashboard é carregado ou os filtros são alterados, o arquivo abaixo é atualizado automaticamente:

```text
dashboard_automacao.html
```

O mesmo arquivo também pode ser baixado pela barra lateral do dashboard.

Observação: o HTML usa a biblioteca Plotly via CDN. Para abrir os gráficos interativos, o computador precisa ter acesso à internet.
