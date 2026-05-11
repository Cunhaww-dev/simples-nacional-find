#!/usr/bin/env python3
"""
Lê CNPJs de cnpjs.txt, consulta APIs e gera uma planilha Excel com os resultados.
Uso: python3 consulta_planilha.py
"""

import asyncio
import httpx
import re
import openpyxl
from openpyxl.styles import Font, PatternFill, Alignment
from datetime import datetime
from pathlib import Path
from typing import TypedDict

# ── Configurações ─────────────────────────────────────────────────────────────
ARQUIVO_ENTRADA  = Path("cnpjs.txt")
MAX_CONCORRENTES = 3
DELAY_SEGUNDOS   = 0.4
MAX_TENTATIVAS   = 2

URLS = {
    "cnpjws":       "https://publica.cnpj.ws/cnpj/{}",
    "brasilapi":    "https://brasilapi.com.br/api/cnpj/v1/{}",
    "minhareceita": "https://minhareceita.org/{}",
}
APIS = list(URLS.keys())

CABECALHOS = [
    "CNPJ",
    "Razão Social",
    "Simples Nacional",
    "Situação Cadastral",
    "Município",
    "UF",
    "Atividade Principal",
    "Obs",
]


# ── Types ─────────────────────────────────────────────────────────────────────

class DadosAPI(TypedDict):
    cnpj: str
    razao_social: str
    optante: bool | None
    situacao: str
    municipio: str
    uf: str
    cnae: str
    status: str
    api: str


class Resultado(TypedDict):
    cnpj_fmt: str
    razao_social: str
    simples_label: str | None
    situacao: str
    municipio: str
    uf: str
    cnae: str
    obs: str | None


# ── Utilitários ───────────────────────────────────────────────────────────────

def extrair_digitos(texto: str) -> str | None:
    if not texto:
        return None
    digitos = re.sub(r"\D", "", str(texto).strip())
    if len(digitos) == 14:
        return digitos
    if len(digitos) == 11:
        return "CPF"
    return None


def cnpj_invalido(digitos: str) -> bool:
    return len(set(digitos)) == 1


def formatar_cnpj(digitos: str) -> str:
    return f"{digitos[:2]}.{digitos[2:5]}.{digitos[5:8]}/{digitos[8:12]}-{digitos[12:]}"


def extrair_dados_api(dados: dict, api: str) -> dict:
    if api == "cnpjws":
        return {
            "razao_social": dados.get("razao_social") or "",
            "optante":      (dados.get("simples") or {}).get("optante"),
            "situacao":     str(dados.get("situacao_cadastral") or "").upper(),
            "municipio":    dados.get("municipio") or "",
            "uf":           dados.get("uf") or "",
            "cnae":         dados.get("cnae_fiscal_descricao") or "",
        }
    else:
        situacao = dados.get("descricao_situacao_cadastral") or dados.get("situacao_cadastral") or ""
        cnae     = dados.get("cnae_fiscal_descricao") or ""
        if not cnae and isinstance(dados.get("atividade_principal"), list):
            cnae = dados["atividade_principal"][0].get("text", "") if dados["atividade_principal"] else ""
        return {
            "razao_social": dados.get("razao_social") or "",
            "optante":      dados.get("opcao_pelo_simples"),
            "situacao":     str(situacao).upper(),
            "municipio":    dados.get("municipio") or "",
            "uf":           dados.get("uf") or "",
            "cnae":         cnae,
        }


# ── Consulta com cascata de APIs ──────────────────────────────────────────────

async def consultar_uma_api(
    client: httpx.AsyncClient,
    cnpj_digitos: str,
    api: str,
) -> tuple[dict | None, str]:
    url = URLS[api].format(cnpj_digitos)

    for tentativa in range(1, MAX_TENTATIVAS + 1):
        try:
            resp = await client.get(url, timeout=20)

            if resp.status_code == 200:
                return extrair_dados_api(resp.json(), api), "ok"

            if resp.status_code == 429:
                await asyncio.sleep(3 * tentativa)
                continue

            if resp.status_code == 404:
                return None, "nao_encontrado"

            return None, f"http_{resp.status_code}"

        except httpx.TimeoutException:
            if tentativa < MAX_TENTATIVAS:
                await asyncio.sleep(1)
            else:
                return None, "timeout"
        except Exception as exc:
            return None, f"erro: {exc}"

    return None, "rate_limit"


async def consultar(
    client: httpx.AsyncClient,
    cnpj_digitos: str,
    semaforo: asyncio.Semaphore,
) -> DadosAPI:
    async with semaforo:
        await asyncio.sleep(DELAY_SEGUNDOS)

        ultimo_status = "falha"

        for api in APIS:
            dados, status = await consultar_uma_api(client, cnpj_digitos, api)

            if status == "nao_encontrado":
                return {"cnpj": cnpj_digitos, "razao_social": "", "optante": None,
                        "situacao": "", "municipio": "", "uf": "", "cnae": "",
                        "status": "nao_encontrado", "api": api}

            if status == "ok" and dados and dados.get("optante") is not None:
                return {**dados, "cnpj": cnpj_digitos, "status": "ok", "api": api}

            ultimo_status = status

        return {"cnpj": cnpj_digitos, "razao_social": "", "optante": None,
                "situacao": "", "municipio": "", "uf": "", "cnae": "",
                "status": ultimo_status, "api": "todas"}


# ── Geração da planilha ───────────────────────────────────────────────────────

def criar_planilha(resultados: list[Resultado]) -> Path:
    wb = openpyxl.Workbook()
    ws = wb.active
    ws.title = "Simples Nacional"

    header_fill = PatternFill("solid", fgColor="1F4E79")
    header_font = Font(bold=True, color="FFFFFF")

    for col, titulo in enumerate(CABECALHOS, 1):
        cell = ws.cell(1, col, titulo)
        cell.fill      = header_fill
        cell.font      = header_font
        cell.alignment = Alignment(horizontal="center")

    cor_sim      = PatternFill("solid", fgColor="C6EFCE")
    cor_nao      = PatternFill("solid", fgColor="FFCCCC")
    cor_invalido = PatternFill("solid", fgColor="F2F2F2")

    for row, r in enumerate(resultados, 2):
        simples = r["simples_label"]
        fill    = cor_sim if simples == "SIM" else cor_nao if simples == "NÃO" else cor_invalido

        valores = [
            r["cnpj_fmt"],
            r["razao_social"],
            simples or "",
            r["situacao"],
            r["municipio"],
            r["uf"],
            r["cnae"],
            r["obs"] or "",
        ]

        for col, val in enumerate(valores, 1):
            cell = ws.cell(row, col, val)
            if col == 3:
                cell.fill = fill

    larguras = [20, 45, 18, 18, 20, 5, 50, 35]
    for col, largura in enumerate(larguras, 1):
        ws.column_dimensions[openpyxl.utils.get_column_letter(col)].width = largura

    arquivo = Path(f"simples_nacional_{datetime.now().strftime('%Y%m%d_%H%M%S')}.xlsx")
    wb.save(arquivo)
    return arquivo


# ── Main ──────────────────────────────────────────────────────────────────────

async def main() -> None:
    try:
        linhas = [
            l.strip()
            for l in ARQUIVO_ENTRADA.read_text(encoding="utf-8").splitlines()
            if l.strip() and not l.startswith("#")
        ]
    except FileNotFoundError:
        print(f"Arquivo '{ARQUIVO_ENTRADA}' não encontrado.")
        print("Crie o arquivo com um CNPJ por linha (veja cnpjs.exemplo.txt).")
        return

    entradas_validas: dict[str, str] = {}
    invalidos: list[Resultado] = []

    for linha in linhas:
        digitos = extrair_digitos(linha)
        if digitos == "CPF":
            invalidos.append({"cnpj_fmt": linha, "razao_social": "", "simples_label": "N/A",
                              "situacao": "", "municipio": "", "uf": "", "cnae": "",
                              "obs": "CPF — não é CNPJ"})
        elif not digitos or cnpj_invalido(digitos):
            invalidos.append({"cnpj_fmt": linha, "razao_social": "", "simples_label": None,
                              "situacao": "", "municipio": "", "uf": "", "cnae": "",
                              "obs": "CNPJ inválido ou zerado"})
        elif digitos not in entradas_validas:
            entradas_validas[digitos] = linha

    total = len(entradas_validas)

    print("=" * 60)
    print("  CONSULTA SIMPLES NACIONAL")
    print("=" * 60)
    print(f"  CNPJs únicos válidos: {total}")
    print(f"  Inválidos/zerados   : {len(invalidos)}")
    print(f"  Iniciando consultas...\n")

    semaforo = asyncio.Semaphore(MAX_CONCORRENTES)
    cache: dict[str, DadosAPI] = {}

    async with httpx.AsyncClient(
        headers={"User-Agent": "consulta-simples/2.0"},
        follow_redirects=True,
    ) as client:
        tarefas = [
            asyncio.create_task(consultar(client, digitos, semaforo))
            for digitos in entradas_validas
        ]

        concluidos = 0
        for fut in asyncio.as_completed(tarefas):
            resultado   = await fut
            digitos     = resultado["cnpj"]
            cache[digitos] = resultado
            concluidos += 1

            status  = resultado["status"]
            optante = resultado["optante"]
            razao   = resultado["razao_social"][:35]

            if status == "ok":
                label = "SIM" if optante else "NÃO"
                print(f"[{concluidos:>3}/{total}]  {formatar_cnpj(digitos)}  {label}  [{resultado['api']}]  {razao}")
            else:
                print(f"[{concluidos:>3}/{total}]  {formatar_cnpj(digitos)}  [{status}]")

    resultados: list[Resultado] = []

    for digitos in entradas_validas:
        r       = cache.get(digitos, {})
        status  = r.get("status")
        optante = r.get("optante")
        situacao = r.get("situacao", "")

        if status == "ok":
            simples_label = "SIM" if optante else "NÃO"
            obs = f"Situação: {situacao}" if situacao and situacao != "ATIVA" else None
        elif status == "nao_encontrado":
            simples_label = None
            obs = "CNPJ não encontrado / possivelmente inativo"
        else:
            simples_label = None
            obs = f"Erro na consulta: {status}"

        resultados.append({
            "cnpj_fmt":     formatar_cnpj(digitos),
            "razao_social": r.get("razao_social", ""),
            "simples_label": simples_label,
            "situacao":     situacao,
            "municipio":    r.get("municipio", ""),
            "uf":           r.get("uf", ""),
            "cnae":         r.get("cnae", ""),
            "obs":          obs,
        })

    resultados.extend(invalidos)

    sim = sum(1 for r in resultados if r.get("simples_label") == "SIM")
    nao = sum(1 for r in resultados if r.get("simples_label") == "NÃO")
    sem = len(resultados) - sim - nao

    print("\n" + "=" * 60)
    print(f"  Optantes do Simples (SIM) : {sim}")
    print(f"  Não optantes       (NÃO)  : {nao}")
    print(f"  Sem resultado             : {sem}")
    print("=" * 60)

    arquivo = criar_planilha(resultados)
    print(f"\n  Planilha gerada: {arquivo}\n")


if __name__ == "__main__":
    asyncio.run(main())
