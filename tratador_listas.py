"""
Tratador de Listas — pipeline de padronização, validação e deduplicação de cadastros.

Uso:
    python tratador_listas.py                      # processa todos os arquivos da pasta "entrada"
    python tratador_listas.py minha_lista.xlsx     # processa um arquivo específico
    python tratador_listas.py lista.csv --remover-invalidos --amostra-mascarada

Saídas (pasta "saida"):
    <nome>_tratada.xlsx           abas: Lista tratada | Pendências | Duplicados removidos
    <nome>_relatorio.html         relatório de qualidade antes/depois (só números agregados)
    <nome>_amostra_mascarada.xlsx (opcional) 10 linhas com dados mascarados, para prints
    historico_execucoes.csv       uma linha por execução, para medir os indicadores do projeto

LGPD: todo o processamento é local. O relatório e o histórico contêm apenas números
agregados, nunca dados pessoais.
"""

from __future__ import annotations

import argparse
import html
import re
import sys
import time
import unicodedata
from dataclasses import dataclass, field
from datetime import datetime
from pathlib import Path

import pandas as pd

VERSAO = "0.1"

# --------------------------------------------------------------------------------------
# Mapeamento de colunas: nomes aceitos na lista de entrada -> nome padrão
# --------------------------------------------------------------------------------------
SINONIMOS = {
    "nome": ["nome", "nome completo", "cliente", "razao social", "nome/razao social", "contato"],
    "documento": ["documento", "cpf", "cnpj", "cpf/cnpj", "cpf_cnpj", "doc"],
    "telefone": ["telefone", "celular", "fone", "whatsapp", "tel", "telefone/celular", "contato telefone"],
    "email": ["email", "e-mail", "e mail", "mail", "correio eletronico"],
    "cidade": ["cidade", "municipio"],
    "uf": ["uf", "estado"],
    "cep": ["cep"],
}
CAMPOS = list(SINONIMOS)

DDDS_VALIDOS = {
    11, 12, 13, 14, 15, 16, 17, 18, 19, 21, 22, 24, 27, 28, 31, 32, 33, 34, 35, 37, 38,
    41, 42, 43, 44, 45, 46, 47, 48, 49, 51, 53, 54, 55, 61, 62, 63, 64, 65, 66, 67, 68, 69,
    71, 73, 74, 75, 77, 79, 81, 82, 83, 84, 85, 86, 87, 88, 89,
    91, 92, 93, 94, 95, 96, 97, 98, 99,
}
UFS = {
    "AC", "AL", "AP", "AM", "BA", "CE", "DF", "ES", "GO", "MA", "MT", "MS", "MG", "PA", "PB",
    "PR", "PE", "PI", "RJ", "RN", "RS", "RO", "RR", "SC", "SP", "SE", "TO",
}
PARTICULAS = {"da", "de", "do", "das", "dos", "e"}
CORRECOES_DOMINIO = {
    "gmail.con": "gmail.com", "gmail.co": "gmail.com", "gmial.com": "gmail.com",
    "gamil.com": "gmail.com", "gmai.com": "gmail.com", "gmail.com.br": "gmail.com",
    "hotmail.con": "hotmail.com", "hotmal.com": "hotmail.com", "hotmial.com": "hotmail.com",
    "outlook.con": "outlook.com", "outlok.com": "outlook.com",
    "yahoo.con": "yahoo.com", "yaho.com.br": "yahoo.com.br",
}
RE_EMAIL = re.compile(r"^[a-z0-9._%+-]+@[a-z0-9-]+(\.[a-z0-9-]+)*\.[a-z]{2,}$")


# --------------------------------------------------------------------------------------
# Funções de limpeza e validação (testadas em test_tratador.py)
# --------------------------------------------------------------------------------------
def vazio(valor) -> bool:
    return valor is None or (isinstance(valor, float) and pd.isna(valor)) or str(valor).strip() == ""


def sem_acento(texto: str) -> str:
    return "".join(c for c in unicodedata.normalize("NFKD", texto) if not unicodedata.combining(c))


def padronizar_cabecalho(texto: str) -> str:
    return re.sub(r"\s+", " ", sem_acento(str(texto)).strip().lower().replace("_", " "))


def padronizar_nome(valor) -> str:
    if vazio(valor):
        return ""
    palavras = re.sub(r"\s+", " ", str(valor)).strip().lower().split(" ")
    saida = []
    for i, p in enumerate(palavras):
        saida.append(p if (i > 0 and p in PARTICULAS) else p[:1].upper() + p[1:])
    return " ".join(saida)


def chave_nome(nome: str) -> str:
    return re.sub(r"[^a-z ]", "", sem_acento(nome).lower()).strip()


def cpf_valido(cpf: str) -> bool:
    if len(cpf) != 11 or not cpf.isdigit() or cpf == cpf[0] * 11:
        return False
    for tamanho in (9, 10):
        soma = sum(int(cpf[i]) * (tamanho + 1 - i) for i in range(tamanho))
        dv = (soma * 10) % 11 % 10
        if dv != int(cpf[tamanho]):
            return False
    return True


def cnpj_valido(cnpj: str) -> bool:
    """Aceita o CNPJ numérico e o alfanumérico (vigente desde jul/2026):
    12 primeiros caracteres em [0-9A-Z], 2 dígitos verificadores numéricos.
    Cada caractere vale (código ASCII - 48)."""
    if len(cnpj) != 14 or not re.fullmatch(r"[0-9A-Z]{12}[0-9]{2}", cnpj):
        return False
    if cnpj == cnpj[0] * 14:
        return False
    valores = [ord(c) - 48 for c in cnpj]
    for tamanho, pesos in ((12, [5, 4, 3, 2, 9, 8, 7, 6, 5, 4, 3, 2]),
                           (13, [6, 5, 4, 3, 2, 9, 8, 7, 6, 5, 4, 3, 2])):
        resto = sum(v * p for v, p in zip(valores[:tamanho], pesos)) % 11
        dv = 0 if resto < 2 else 11 - resto
        if dv != valores[tamanho]:
            return False
    return True


def tratar_documento(valor) -> tuple[str, str]:
    """Retorna (documento formatado ou vazio, status: ok | invalido | vazio)."""
    if vazio(valor):
        return "", "vazio"
    bruto = re.sub(r"[^0-9A-Za-z]", "", str(valor)).upper()
    # Excel costuma cortar zeros à esquerda de CPFs numéricos
    if bruto.isdigit() and 9 <= len(bruto) < 11:
        bruto = bruto.zfill(11)
    if bruto.isdigit() and len(bruto) == 11 and cpf_valido(bruto):
        return f"{bruto[:3]}.{bruto[3:6]}.{bruto[6:9]}-{bruto[9:]}", "ok"
    if len(bruto) in (12, 13) and bruto.isdigit():
        bruto = bruto.zfill(14)
    if len(bruto) == 14 and cnpj_valido(bruto):
        return f"{bruto[:2]}.{bruto[2:5]}.{bruto[5:8]}/{bruto[8:12]}-{bruto[12:]}", "ok"
    return "", "invalido"


def tratar_telefone(valor) -> tuple[str, str]:
    if vazio(valor):
        return "", "vazio"
    d = re.sub(r"\D", "", str(valor))
    if d.startswith("55") and len(d) in (12, 13):
        d = d[2:]
    if d.startswith("0") and len(d) in (11, 12):
        d = d[1:]
    if len(d) not in (10, 11) or int(d[:2]) not in DDDS_VALIDOS:
        return "", "invalido"
    numero = d[2:]
    if len(numero) == 9 and numero[0] == "9":
        return f"({d[:2]}) {numero[:5]}-{numero[5:]}", "ok"
    if len(numero) == 8 and numero[0] in "2345":
        return f"({d[:2]}) {numero[:4]}-{numero[4:]}", "ok"
    if len(numero) == 8 and numero[0] in "6789":
        # celular antigo sem o nono dígito
        numero = "9" + numero
        return f"({d[:2]}) {numero[:5]}-{numero[5:]}", "ok"
    return "", "invalido"


def tratar_email(valor) -> tuple[str, str]:
    if vazio(valor):
        return "", "vazio"
    e = str(valor).strip().lower().replace(" ", "").rstrip(".")
    if "@" in e:
        usuario, _, dominio = e.rpartition("@")
        dominio = CORRECOES_DOMINIO.get(dominio, dominio)
        e = f"{usuario}@{dominio}"
    if ".." in e or not RE_EMAIL.match(e):
        return "", "invalido"
    return e, "ok"


def tratar_cep(valor) -> tuple[str, str]:
    if vazio(valor):
        return "", "vazio"
    d = re.sub(r"\D", "", str(valor))
    if len(d) == 7:
        d = d.zfill(8)
    if len(d) != 8 or d == "00000000":
        return "", "invalido"
    return f"{d[:5]}-{d[5:]}", "ok"


def tratar_uf(valor) -> tuple[str, str]:
    if vazio(valor):
        return "", "vazio"
    u = sem_acento(str(valor)).strip().upper()
    return (u, "ok") if u in UFS else ("", "invalido")


def tratar_cidade(valor) -> tuple[str, str]:
    if vazio(valor):
        return "", "vazio"
    return padronizar_nome(valor), "ok"


TRATADORES = {
    "documento": tratar_documento,
    "telefone": tratar_telefone,
    "email": tratar_email,
    "cep": tratar_cep,
    "uf": tratar_uf,
    "cidade": tratar_cidade,
}


# --------------------------------------------------------------------------------------
# Leitura e mapeamento
# --------------------------------------------------------------------------------------
def ler_lista(caminho: Path) -> pd.DataFrame:
    if caminho.suffix.lower() in (".xlsx", ".xlsm", ".xls"):
        return pd.read_excel(caminho, dtype=str, keep_default_na=False)
    for codificacao in ("utf-8-sig", "latin-1"):
        try:
            return pd.read_csv(caminho, dtype=str, keep_default_na=False, sep=None,
                               engine="python", encoding=codificacao)
        except UnicodeDecodeError:
            continue
    raise ValueError(f"Não foi possível ler {caminho.name}")


def mapear_colunas(df: pd.DataFrame) -> dict[str, str]:
    """Retorna {campo_padrao: coluna_original} para as colunas reconhecidas."""
    mapa = {}
    for coluna in df.columns:
        cab = padronizar_cabecalho(coluna)
        for campo, nomes in SINONIMOS.items():
            if campo not in mapa and cab in nomes:
                mapa[campo] = coluna
                break
    return mapa


# --------------------------------------------------------------------------------------
# Deduplicação: registros que compartilham documento, e-mail ou (nome + telefone)
# são a mesma pessoa. Union-find junta cadeias (A=B por e-mail, B=C por documento).
# --------------------------------------------------------------------------------------
class UnionFind:
    def __init__(self, n: int):
        self.pai = list(range(n))

    def achar(self, x: int) -> int:
        while self.pai[x] != x:
            self.pai[x] = self.pai[self.pai[x]]
            x = self.pai[x]
        return x

    def unir(self, a: int, b: int) -> None:
        ra, rb = self.achar(a), self.achar(b)
        if ra != rb:
            self.pai[max(ra, rb)] = min(ra, rb)  # o registro mais antigo vira o representante


def agrupar_duplicados(df: pd.DataFrame) -> list[int]:
    """Recebe o DataFrame já tratado; devolve o id do grupo de cada linha."""
    uf = UnionFind(len(df))
    vistos: dict[tuple, int] = {}
    for i, linha in enumerate(df.itertuples(index=False)):
        chaves = []
        if linha.documento:
            chaves.append(("doc", linha.documento))
        if linha.email:
            chaves.append(("email", linha.email))
        if linha.telefone and linha.nome:
            chaves.append(("nome_tel", chave_nome(linha.nome), linha.telefone))
        for chave in chaves:
            if chave in vistos:
                uf.unir(vistos[chave], i)
            else:
                vistos[chave] = i
    return [uf.achar(i) for i in range(len(df))]


def consolidar_grupo(grupo: pd.DataFrame, campos: list[str]) -> pd.Series:
    """Mantém o registro mais completo e preenche lacunas com os demais do grupo."""
    preenchidos = (grupo[campos] != "").sum(axis=1)
    base = grupo.loc[preenchidos.idxmax()].copy()
    for campo in campos:
        if base[campo] == "":
            outros = grupo.loc[grupo[campo] != "", campo]
            if not outros.empty:
                base[campo] = outros.iloc[0]
    return base


# --------------------------------------------------------------------------------------
# Pipeline
# --------------------------------------------------------------------------------------
@dataclass
class Resultado:
    arquivo: str
    total_entrada: int = 0
    total_saida: int = 0
    duplicados_removidos: int = 0
    removidos_sem_contato: int = 0
    colunas_reconhecidas: dict = field(default_factory=dict)
    colunas_ignoradas: list = field(default_factory=list)
    status_antes: dict = field(default_factory=dict)   # campo -> {"ok": n, "invalido": n, "vazio": n}
    status_depois: dict = field(default_factory=dict)
    emails_corrigidos: int = 0
    pendentes_saida: int = 0
    segundos: float = 0.0


def contar_status(serie: pd.Series) -> dict:
    c = serie.value_counts()
    return {k: int(c.get(k, 0)) for k in ("ok", "invalido", "vazio")}


def carregar_entrada(caminhos: list[Path]) -> tuple[pd.DataFrame, list[str]]:
    """Lê um ou mais arquivos e devolve um único DataFrame com as colunas padrão
    (nome, documento, ...) + _arquivo e _linha, e a lista de colunas ignoradas."""
    partes, ignoradas = [], []
    for caminho in caminhos:
        bruto = ler_lista(caminho)
        mapa = mapear_colunas(bruto)
        if not mapa:
            raise ValueError(
                f"{caminho.name}: nenhuma coluna reconhecida. Use cabeçalhos como "
                "Nome, CPF/CNPJ, Telefone, E-mail, Cidade, UF, CEP."
            )
        ignoradas += [str(c) for c in bruto.columns if c not in mapa.values()]
        parte = pd.DataFrame({campo: bruto[col] for campo, col in mapa.items()})
        parte["_arquivo"] = caminho.name
        parte["_linha"] = range(2, len(bruto) + 2)  # +2: cabeçalho e base 1, como no Excel
        partes.append(parte)
    junto = pd.concat(partes, ignore_index=True)
    for campo in CAMPOS:
        if campo in junto.columns:
            junto[campo] = junto[campo].fillna("")
    return junto, sorted(set(ignoradas))


def processar(caminho: Path | list[Path], pasta_saida: Path, remover_invalidos: bool = False,
              amostra_mascarada: bool = False, sem_acentos: bool = False,
              nome_saida: str | None = None) -> Resultado:
    """Trata um arquivo, ou vários unificados numa só lista (passando uma lista de caminhos)."""
    inicio = time.perf_counter()
    caminhos = caminho if isinstance(caminho, list) else [caminho]
    unificado = len(caminhos) > 1
    res = Resultado(arquivo=", ".join(c.name for c in caminhos))

    bruto, ignoradas = carregar_entrada(caminhos)
    res.total_entrada = len(bruto)
    mapa = {campo: campo for campo in CAMPOS if campo in bruto.columns}
    res.colunas_reconhecidas = dict(mapa)
    res.colunas_ignoradas = ignoradas

    campos = [c for c in CAMPOS if c in mapa]
    df = pd.DataFrame(index=bruto.index)
    for campo in CAMPOS:
        df[campo] = ""
    status = pd.DataFrame(index=bruto.index)

    # 1) padronização + validação
    if "nome" in mapa:
        df["nome"] = bruto[mapa["nome"]].map(padronizar_nome)
        status["nome"] = df["nome"].map(lambda v: "ok" if v else "vazio")
    for campo, funcao in TRATADORES.items():
        if campo not in mapa:
            continue
        tratado = bruto[mapa[campo]].map(funcao)
        df[campo] = tratado.map(lambda t: t[0])
        status[campo] = tratado.map(lambda t: t[1])

    if "email" in mapa:
        def foi_corrigido(original, tratado):
            if not tratado:
                return False
            return str(original).strip().lower().replace(" ", "").rstrip(".") != tratado
        res.emails_corrigidos = int(sum(
            foi_corrigido(o, t) for o, t in zip(bruto[mapa["email"]], df["email"])
        ))

    res.status_antes = {campo: contar_status(status[campo]) for campo in campos}

    # 2) pendências por registro (campo informado, mas inválido)
    def descrever_pendencias(i):
        itens = [f"{campo} inválido" for campo in campos if status.at[i, campo] == "invalido"]
        if not (df.at[i, "telefone"] or df.at[i, "email"]):
            itens.append("sem contato válido")
        return "; ".join(itens)

    df["pendencias"] = [descrever_pendencias(i) for i in df.index]
    df["linha_original"] = bruto["_linha"]
    df["arquivo_origem"] = bruto["_arquivo"]

    # 3) deduplicação
    df["grupo"] = agrupar_duplicados(df)
    consolidados = []
    descartados = []
    for _, grupo in df.groupby("grupo", sort=False):
        if len(grupo) == 1:
            consolidados.append(grupo.iloc[0])
            continue
        mantido = consolidar_grupo(grupo, campos)
        consolidados.append(mantido)
        extra = grupo.drop(index=mantido.name).copy()
        extra["mantido_linha"] = mantido["linha_original"]
        extra["mantido_arquivo"] = mantido["arquivo_origem"]
        descartados.append(extra)
    saida = pd.DataFrame(consolidados).sort_index()
    # pendências podem ter sido resolvidas pela fusão (ex.: telefone veio do duplicado)
    saida["pendencias"] = [
        "; ".join(
            [p for p in pend.split("; ") if p and p != "sem contato válido"
             and not (p.endswith(" inválido") and linha[p.removesuffix(" inválido")])]
            + ([] if (linha["telefone"] or linha["email"]) else ["sem contato válido"])
        )
        for pend, (_, linha) in zip(saida["pendencias"], saida.iterrows())
    ]
    res.duplicados_removidos = len(df) - len(saida)

    if remover_invalidos:
        sem_contato = saida["pendencias"].str.contains("sem contato válido")
        res.removidos_sem_contato = int(sem_contato.sum())
        saida = saida[~sem_contato]

    res.total_saida = len(saida)
    res.pendentes_saida = int((saida["pendencias"] != "").sum())
    res.status_depois = {
        campo: {
            "ok": int((saida[campo] != "").sum()),
            "invalido": 0,  # inválidos não são exportados: viram campo vazio + pendência
            "vazio": int((saida[campo] == "").sum()),
        }
        for campo in campos
    }

    # 4) exportação
    pasta_saida.mkdir(parents=True, exist_ok=True)
    if sem_acentos:
        for campo in ("nome", "cidade"):
            saida[campo] = saida[campo].map(sem_acento)
    base = nome_saida or (caminhos[0].stem if not unificado else "lista_unificada")
    nomes_colunas = {
        "nome": "Nome", "documento": "CPF/CNPJ", "telefone": "Telefone", "email": "E-mail",
        "cidade": "Cidade", "uf": "UF", "cep": "CEP",
        "pendencias": "Pendências", "linha_original": "Linha original",
        "mantido_linha": "Mantido na linha", "arquivo_origem": "Arquivo de origem",
        "mantido_arquivo": "Mantido no arquivo",
    }
    colunas_export = campos
    ref = ["arquivo_origem", "linha_original"] if unificado else ["linha_original"]
    ref_mantido = ["mantido_arquivo", "mantido_linha"] if unificado else ["mantido_linha"]
    arquivo_xlsx = pasta_saida / f"{base}_tratada.xlsx"
    with pd.ExcelWriter(arquivo_xlsx, engine="openpyxl") as w:
        saida[colunas_export].rename(columns=nomes_colunas).to_excel(
            w, sheet_name="Lista tratada", index=False)
        saida.loc[saida["pendencias"] != "", ref + colunas_export + ["pendencias"]] \
            .rename(columns=nomes_colunas).to_excel(w, sheet_name="Pendências", index=False)
        if descartados:
            dup = pd.concat(descartados)
            dup[ref + ref_mantido + colunas_export].rename(columns=nomes_colunas) \
                .to_excel(w, sheet_name="Duplicados removidos", index=False)
        else:
            pd.DataFrame({"Info": ["Nenhum duplicado encontrado"]}).to_excel(
                w, sheet_name="Duplicados removidos", index=False)
        for aba in w.sheets.values():
            for col in aba.columns:
                largura = max(len(str(c.value or "")) for c in col[:200])
                aba.column_dimensions[col[0].column_letter].width = min(max(10, largura + 2), 45)

    if amostra_mascarada:
        amostra = saida[colunas_export].head(10).copy()
        for campo in colunas_export:
            amostra[campo] = amostra[campo].map(lambda v, c=campo: mascarar(v, c))
        amostra.rename(columns=nomes_colunas).to_excel(
            pasta_saida / f"{base}_amostra_mascarada.xlsx", index=False)

    res.segundos = time.perf_counter() - inicio
    (pasta_saida / f"{base}_relatorio.html").write_text(gerar_relatorio(res), encoding="utf-8")
    registrar_historico(res, pasta_saida / "historico_execucoes.csv")
    return res


def mascarar(valor: str, campo: str) -> str:
    if not valor:
        return ""
    if campo == "nome":
        return " ".join(p[0] + "***" for p in valor.split())
    if campo == "email":
        u, _, d = valor.partition("@")
        return f"{u[:2]}***@{d}"
    if campo in ("documento", "telefone"):
        digitos = [i for i, c in enumerate(valor) if c.isalnum()]
        manter = set(digitos[-2:])
        return "".join(c if (not c.isalnum() or i in manter) else "*" for i, c in enumerate(valor))
    if campo == "cep":
        return valor[:2] + "***-***"
    return valor


# --------------------------------------------------------------------------------------
# Relatório e histórico (somente números agregados)
# --------------------------------------------------------------------------------------
ROTULOS = {"nome": "Nome", "documento": "CPF/CNPJ", "telefone": "Telefone", "email": "E-mail",
           "cidade": "Cidade", "uf": "UF", "cep": "CEP"}


def pct(parte: int, total: int) -> str:
    return f"{(100 * parte / total):.1f}%".replace(".", ",") if total else "—"


def gerar_relatorio(r: Resultado) -> str:
    linhas_campos = ""
    for campo, a in r.status_antes.items():
        d = r.status_depois[campo]
        linhas_campos += (
            f"<tr><td>{ROTULOS[campo]}</td>"
            f"<td>{pct(a['ok'], r.total_entrada)}</td><td>{pct(a['invalido'], r.total_entrada)}</td>"
            f"<td>{pct(a['vazio'], r.total_entrada)}</td>"
            f"<td class='depois'>{pct(d['ok'], r.total_saida)}</td>"
            f"<td class='depois'>{pct(d['vazio'], r.total_saida)}</td></tr>"
        )
    pct_dup = pct(r.duplicados_removidos, r.total_entrada)
    ignoradas = ", ".join(html.escape(c) for c in r.colunas_ignoradas) or "nenhuma"
    remov = (f"<div class='card'><b>{r.removidos_sem_contato}</b><span>removidos sem contato válido</span></div>"
             if r.removidos_sem_contato else "")
    return f"""<!DOCTYPE html>
<html lang="pt-BR"><head><meta charset="utf-8">
<title>Relatório de qualidade — {html.escape(r.arquivo)}</title>
<style>
 body {{ font-family: Segoe UI, Arial, sans-serif; margin: 40px auto; max-width: 860px; color: #1f2937; }}
 h1 {{ font-size: 22px; margin-bottom: 4px; }}
 .sub {{ color: #6b7280; margin-top: 0; }}
 .cards {{ display: flex; gap: 12px; flex-wrap: wrap; margin: 24px 0; }}
 .card {{ border: 1px solid #e5e7eb; border-radius: 8px; padding: 14px 18px; min-width: 140px; }}
 .card b {{ display: block; font-size: 24px; }}
 .card span {{ color: #6b7280; font-size: 13px; }}
 table {{ border-collapse: collapse; width: 100%; font-size: 14px; }}
 th, td {{ border-bottom: 1px solid #e5e7eb; padding: 8px 10px; text-align: right; }}
 th:first-child, td:first-child {{ text-align: left; }}
 th {{ background: #f9fafb; font-weight: 600; }}
 .depois {{ background: #f0fdf4; }}
 .nota {{ color: #6b7280; font-size: 12px; margin-top: 24px; }}
</style></head><body>
<h1>Relatório de qualidade da lista</h1>
<p class="sub">{html.escape(r.arquivo)} · {datetime.now():%d/%m/%Y %H:%M} · Tratador de Listas v{VERSAO}</p>
<div class="cards">
 <div class="card"><b>{r.total_entrada}</b><span>registros recebidos</span></div>
 <div class="card"><b>{r.duplicados_removidos}</b><span>duplicados removidos ({pct_dup})</span></div>
 {remov}
 <div class="card"><b>{r.total_saida}</b><span>registros entregues</span></div>
 <div class="card"><b>{r.pendentes_saida}</b><span>com pendência para revisar</span></div>
 <div class="card"><b>{f"{r.segundos:.1f}".replace(".", ",")} s</b><span>tempo de processamento</span></div>
</div>
<h2 style="font-size:17px">Qualidade por campo</h2>
<table>
 <tr><th rowspan="2">Campo</th><th colspan="3">Antes (lista recebida)</th><th colspan="2" class="depois">Depois (lista entregue)</th></tr>
 <tr><th>Válido</th><th>Inválido</th><th>Vazio</th><th class="depois">Válido</th><th class="depois">Vazio</th></tr>
 {linhas_campos}
</table>
<p class="nota">E-mails com domínio corrigido automaticamente: {r.emails_corrigidos}.
Valores inválidos não são exportados: o campo fica vazio e o registro aparece na aba "Pendências".
Colunas ignoradas: {ignoradas}.<br>
Este relatório contém apenas números agregados. Nenhum dado pessoal sai do computador onde a ferramenta roda.</p>
</body></html>"""


def registrar_historico(r: Resultado, caminho: Path) -> None:
    linha = {
        "data_hora": datetime.now().strftime("%Y-%m-%d %H:%M:%S"),
        "arquivo": r.arquivo,
        "registros_entrada": r.total_entrada,
        "registros_saida": r.total_saida,
        "duplicados_removidos": r.duplicados_removidos,
        "pct_duplicados": round(100 * r.duplicados_removidos / r.total_entrada, 2) if r.total_entrada else 0,
        "pendentes_saida": r.pendentes_saida,
        "segundos": round(r.segundos, 2),
    }
    for campo, a in r.status_antes.items():
        linha[f"pct_{campo}_invalido_antes"] = round(100 * a["invalido"] / r.total_entrada, 2) if r.total_entrada else 0
        linha[f"pct_{campo}_vazio_antes"] = round(100 * a["vazio"] / r.total_entrada, 2) if r.total_entrada else 0
    df = pd.DataFrame([linha])
    if caminho.exists():
        df = pd.concat([pd.read_csv(caminho, sep=";"), df], ignore_index=True)
    df.to_csv(caminho, sep=";", index=False, encoding="utf-8-sig")


# --------------------------------------------------------------------------------------
def pasta_base() -> Path:
    # funciona tanto como script quanto como executável gerado pelo PyInstaller
    if getattr(sys, "frozen", False):
        return Path(sys.executable).parent
    return Path(__file__).resolve().parent


def main(argv=None) -> int:
    p = argparse.ArgumentParser(description="Trata, valida e deduplica listas de cadastro.")
    p.add_argument("arquivos", nargs="*", help="arquivos .xlsx/.csv (padrão: todos da pasta 'entrada')")
    p.add_argument("--saida", default=None, help="pasta de saída (padrão: 'saida')")
    p.add_argument("--remover-invalidos", action="store_true",
                   help="remove registros sem nenhum contato válido (telefone ou e-mail)")
    p.add_argument("--amostra-mascarada", action="store_true",
                   help="gera 10 linhas com dados mascarados, para usar em prints")
    p.add_argument("--sem-acentos", action="store_true",
                   help="remove acentos de nomes e cidades (para sistemas que não aceitam acento)")
    p.add_argument("--unificar", metavar="NOME", default=None,
                   help="junta todos os arquivos numa única lista tratada chamada NOME")
    a = p.parse_args(argv)

    base = pasta_base()
    pasta_saida = Path(a.saida) if a.saida else base / "saida"
    if a.arquivos:
        arquivos = [Path(x) for x in a.arquivos]
    else:
        entrada = base / "entrada"
        entrada.mkdir(exist_ok=True)
        arquivos = sorted(f for f in entrada.iterdir()
                          if f.suffix.lower() in (".xlsx", ".xls", ".csv") and not f.name.startswith("~$"))
        if not arquivos:
            print(f"Coloque as listas (.xlsx ou .csv) na pasta: {entrada}")
            return 1

    lotes = [arquivos] if a.unificar else [[arq] for arq in arquivos]
    erros = 0
    for lote in lotes:
        try:
            r = processar(lote if len(lote) > 1 else lote[0], pasta_saida, a.remover_invalidos,
                          a.amostra_mascarada, a.sem_acentos, a.unificar)
            print(f"OK  {r.arquivo}: {r.total_entrada} recebidos -> {r.total_saida} entregues "
                  f"({r.duplicados_removidos} duplicados, {r.pendentes_saida} pendências) "
                  f"em {r.segundos:.1f}s")
        except Exception as e:  # noqa: BLE001 — mostrar o erro ao usuário e seguir para o próximo
            erros += 1
            print(f"ERRO {', '.join(x.name for x in lote)}: {e}")
    print(f"Resultados em: {pasta_saida}")
    if getattr(sys, "frozen", False):
        input("Pressione Enter para fechar...")
    return 1 if erros else 0


if __name__ == "__main__":
    sys.exit(main())
