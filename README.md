# Simples Nacional Find

Script Python que consulta CNPJs em APIs públicas da Receita Federal e gera uma planilha Excel com o status do Simples Nacional.

## Como usar

**1. Instale as dependências**
```bash
make install
```

**2. Crie o arquivo `cnpjs.txt`** com um CNPJ por linha (use `cnpjs.exemplo.txt` como referência)

**3. Execute**
```bash
make run
```

A planilha é gerada ao final, após consultar todos os CNPJs. O progresso é exibido no terminal em tempo real.

A planilha `simples_nacional_YYYYMMDD_HHMMSS.xlsx` é gerada com as colunas:

| CNPJ | Razão Social | Simples Nacional | Situação Cadastral | Município | UF | Atividade Principal | Obs |
|---|---|---|---|---|---|---|---|

## Requisitos

- Python 3.12+
- [uv](https://github.com/astral-sh/uv)
