# Automação de Planilhas com Python e openpyxl

Projeto em Python com orientação a objetos para gerar e estilizar planilhas Excel (`.xlsx`) usando a biblioteca `openpyxl`. O script estrutura cabeçalhos, aplica formatação visual aos dados, formata valores monetários e insere fórmula de soma (`SUM`) para o total.

## Funcionalidades

- Criação de planilha Excel via classe `CriandoPlanilha` com `openpyxl`.
- Aplicação de estilos visuais via classe `EstilizacaoPlanilha` e método `estilizacao_dados()` chamado durante a montagem da planilha.
- Formatação de moeda e cálculo automático do total com fórmula `SUM`.
- Ignora arquivos gerados e temporários (como `Planilha.xlsx` e `__pycache__/`) por meio do `.gitignore`.

## Tecnologias utilizadas

- Python 3
- `openpyxl`
- Git e GitHub

## Como executar

1. Instale a dependência `openpyxl`:

```bash
pip install openpyxl
```

2. Execute o script principal:

```bash
python main.py
```

## Estrutura do projeto

```text
planilha/
├── main.py
├── .gitignore
└── README.md
```

## Publicar alterações no GitHub

```bash
git add .
git commit -m "Atualiza README e código"
git push
```