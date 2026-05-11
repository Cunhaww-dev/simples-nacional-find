# CLAUDE.md

This file provides guidance to Claude Code (claude.ai/code) when working with code in this repository.

## Commands

```bash
make install    # instala dependências (uv sync)
make run        # executa consulta_planilha.py
```

O gerenciador de pacotes é o `uv`. Para adicionar dependências: `uv add <pacote>`. Nunca usar `pip` diretamente.

## Arquitetura

Script único: **`consulta_planilha.py`**

- **Entrada:** `cnpjs.txt` — um CNPJ por linha, linhas com `#` são ignoradas (não commitar; ver `cnpjs.exemplo.txt`)
- **Saída:** `simples_nacional_YYYYMMDD_HHMMSS.xlsx` gerado na raiz do projeto

### Fluxo

1. Lê e classifica os CNPJs do `cnpjs.txt`
2. Deduplica — cada CNPJ único é consultado uma única vez
3. Consulta as APIs em cascata de forma assíncrona (`asyncio.as_completed`)
4. Gera a planilha Excel com resultado enriquecido

### Cascata de APIs

Ordem de prioridade — avança para a próxima em caso de 429, timeout ou `optante = None`:

| # | API | Campo Simples |
|---|---|---|
| 1 | `publica.cnpj.ws/cnpj/{cnpj}` | `simples.optante` (bool) |
| 2 | `brasilapi.com.br/api/cnpj/v1/{cnpj}` | `opcao_pelo_simples` (bool) |
| 3 | `minhareceita.org/{cnpj}` | `opcao_pelo_simples` (bool) |

### Types

`DadosAPI` — retorno normalizado de qualquer API  
`Resultado` — estrutura de cada linha da planilha gerada

### Classificação de entradas inválidas

| Caso | Simples Nacional | Obs |
|---|---|---|
| CNPJ zerado (`00.000.000/0000-00`) | vazio | `CNPJ inválido ou zerado` |
| CPF (11 dígitos) | `N/A` | `CPF — não é CNPJ` |
| Linha vazia | vazio | `CNPJ não informado` |
| 404 na API | vazio | `CNPJ não encontrado / possivelmente inativo` |
| Empresa não ATIVA | `SIM`/`NÃO` | `Situação: BAIXADA` (ou outra) |
