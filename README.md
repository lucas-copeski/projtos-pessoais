# Gerenciador de Gastos e Renda (Python)

Aplicativo simples em Python para gerenciar entradas de renda e gastos, com um gráfico em pizza mostrando a distribuição dos gastos por categoria.

Requisitos

- Python 3.8+
- Instalar dependências:

```bash
pip install -r requirements.txt
```

Uso

```bash
python main.py
```

Como usar

- Preencha o campo `Nome / Categoria` (ex: "Alimentação", "Transporte").
- Informe o `Valor` e clique em `Adicionar Renda` ou `Adicionar Gasto`.
- Dê duplo-clique em uma entrada para alternar entre gasto e renda (sinal).
- Selecione um item e clique em `Remover Selecionado` para excluir.
- Clique em `Limpar Tudo` para apagar todos os dados.

Persistência

Os dados são salvos em `data.json` no mesmo diretório do script.

Melhorias sugeridas

- Filtrar por período/data
- Categorias pré-definidas + edição
- Exportar/importar CSV

Feito com: PyQt5 + Matplotlib
