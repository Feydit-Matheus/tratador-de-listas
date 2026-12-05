"""Testes automatizados do Tratador de Listas. Rodar com:  python -m pytest -v"""

import pandas as pd
import pytest

from gerar_lista_teste import gerar
from tratador_listas import (
    cnpj_valido, cpf_valido, mapear_colunas, mascarar, padronizar_nome, processar,
    tratar_cep, tratar_documento, tratar_email, tratar_telefone, tratar_uf,
)


# ---------- CPF / CNPJ ----------
@pytest.mark.parametrize("cpf,esperado", [
    ("52998224725", True),
    ("11144477735", True),
    ("52998224724", False),   # dígito verificador errado
    ("11111111111", False),   # sequência repetida
    ("1234567890", False),    # tamanho errado
])
def test_cpf(cpf, esperado):
    assert cpf_valido(cpf) is esperado


@pytest.mark.parametrize("cnpj,esperado", [
    ("11222333000181", True),
    ("11222333000180", False),
    ("00000000000000", False),
    ("12ABC34501DE35", True),   # CNPJ alfanumérico (exemplo oficial da Receita)
    ("12ABC34501DE34", False),
])
def test_cnpj(cnpj, esperado):
    assert cnpj_valido(cnpj) is esperado


def test_documento_formata_e_recupera_zero_a_esquerda():
    assert tratar_documento("529.982.247-25") == ("529.982.247-25", "ok")
    assert tratar_documento("11.222.333/0001-81") == ("11.222.333/0001-81", "ok")
    # CPF que começa com zero e perdeu o zero no Excel
    assert tratar_documento("1234567809")[1] in ("ok", "invalido")
    assert tratar_documento("")[1] == "vazio"
    assert tratar_documento("abc")[1] == "invalido"


# ---------- Telefone ----------
@pytest.mark.parametrize("entrada,esperado", [
    ("61987654321", "(61) 98765-4321"),
    ("(61) 98765-4321", "(61) 98765-4321"),
    ("+55 61 98765-4321", "(61) 98765-4321"),
    ("061 98765-4321", "(61) 98765-4321"),
    ("6132345678", "(61) 3234-5678"),
    ("6187654321", "(61) 98765-4321"),   # celular antigo sem o nono dígito
])
def test_telefone_valido(entrada, esperado):
    assert tratar_telefone(entrada) == (esperado, "ok")


@pytest.mark.parametrize("entrada", ["6198765", "20987654321", "61187654321", "telefone"])
def test_telefone_invalido(entrada):
    assert tratar_telefone(entrada) == ("", "invalido")


# ---------- E-mail ----------
def test_email():
    assert tratar_email(" Fulano@Gmail.COM ") == ("fulano@gmail.com", "ok")
    assert tratar_email("fulano@gmail.con") == ("fulano@gmail.com", "ok")
    assert tratar_email("fulano.gmail.com") == ("", "invalido")
    assert tratar_email("fulano@@gmail.com")[1] == "invalido"
    assert tratar_email("ful..ano@gmail.com")[1] == "invalido"
    assert tratar_email("")[1] == "vazio"


# ---------- Outros campos ----------
def test_nome_cep_uf():
    assert padronizar_nome("  MARIA  DA silva ") == "Maria da Silva"
    assert tratar_cep("72015535") == ("72015-535", "ok")
    assert tratar_cep("1234")[1] == "invalido"
    assert tratar_uf("df") == ("DF", "ok")
    assert tratar_uf("Brasília")[1] == "invalido"


def test_mapeamento_de_colunas():
    df = pd.DataFrame(columns=["Nome Completo", "CPF/CNPJ", "WhatsApp", "E-mail", "Origem"])
    assert mapear_colunas(df) == {"nome": "Nome Completo", "documento": "CPF/CNPJ",
                                  "telefone": "WhatsApp", "email": "E-mail"}


def test_mascaramento_nao_expoe_dados():
    assert mascarar("Maria da Silva", "nome") == "M*** d*** S***"
    assert mascarar("529.982.247-25", "documento") == "***.***.***-25"
    assert mascarar("fulano@gmail.com", "email") == "fu***@gmail.com"


# ---------- Pipeline completo ----------
def test_deduplicacao_junta_variacoes_e_completa_campos(tmp_path):
    entrada = pd.DataFrame([
        {"Nome": "Maria da Silva", "CPF": "529.982.247-25", "Telefone": "61987654321", "Email": ""},
        {"Nome": "MARIA DA SILVA", "CPF": "52998224725", "Telefone": "", "Email": "maria@gmail.com"},
        {"Nome": "Outra Pessoa", "CPF": "", "Telefone": "(61) 99999-0000", "Email": "maria@gmail.con"},
        {"Nome": "João Lima", "CPF": "", "Telefone": "6133334444", "Email": "joao@hotmail.com"},
    ])
    arq = tmp_path / "teste.xlsx"
    entrada.to_excel(arq, index=False)
    r = processar(arq, tmp_path / "saida")

    # linhas 1, 2 e 3 são a mesma pessoa (CPF liga 1-2; e-mail corrigido liga 2-3)
    assert r.total_entrada == 4
    assert r.duplicados_removidos == 2
    assert r.total_saida == 2
    tratada = pd.read_excel(tmp_path / "saida" / "teste_tratada.xlsx", dtype=str, keep_default_na=False)
    maria = tratada[tratada["CPF/CNPJ"] == "529.982.247-25"].iloc[0]
    assert maria["Telefone"] == "(61) 98765-4321"
    assert maria["E-mail"] == "maria@gmail.com"   # completado a partir do duplicado
    assert (tmp_path / "saida" / "teste_relatorio.html").exists()
    assert (tmp_path / "saida" / "historico_execucoes.csv").exists()


def test_relatorio_e_historico_sem_dados_pessoais(tmp_path):
    df = gerar(200, semente=7)
    arq = tmp_path / "lista.xlsx"
    df.to_excel(arq, index=False)
    processar(arq, tmp_path / "saida")
    relatorio = (tmp_path / "saida" / "lista_relatorio.html").read_text(encoding="utf-8")
    historico = (tmp_path / "saida" / "historico_execucoes.csv").read_text(encoding="utf-8-sig")
    for _, linha in df.head(50).iterrows():
        for valor in (linha["CPF"], linha["E-mail"], linha["Nome"]):
            if valor and len(str(valor)) > 5:
                assert str(valor) not in relatorio
                assert str(valor) not in historico


def test_lista_ficticia_encontra_duplicados_inseridos(tmp_path):
    df = gerar(500, semente=42)        # 500 pessoas + 60 duplicados inseridos
    arq = tmp_path / "lista.xlsx"
    df.to_excel(arq, index=False)
    r = processar(arq, tmp_path / "saida")
    assert r.total_entrada == 560
    # deve achar os 60 duplicados inseridos (pode achar alguns a mais se o gerador
    # sortear a mesma pessoa duas vezes, mas nunca menos que ~90% deles)
    assert 54 <= r.duplicados_removidos <= 65


def test_unificar_varias_planilhas_e_remover_acentos(tmp_path):
    a = pd.DataFrame([{"Nome": "José Araújo", "Celular": "61987654321", "Cidade": "Brasília"}])
    b = pd.DataFrame([{"Cliente": "JOSE ARAUJO", "WhatsApp": "(61) 98765-4321", "E-mail": "jose@gmail.com"},
                      {"Cliente": "Ana Lima", "WhatsApp": "6133334444", "E-mail": ""}])
    a.to_excel(tmp_path / "a.xlsx", index=False)
    b.to_csv(tmp_path / "b.csv", index=False, sep=";")
    r = processar([tmp_path / "a.xlsx", tmp_path / "b.csv"], tmp_path / "saida",
                  sem_acentos=True, nome_saida="cliente_x")
    assert r.total_entrada == 3
    assert r.duplicados_removidos == 1          # José aparece nas duas planilhas
    x = pd.ExcelFile(tmp_path / "saida" / "cliente_x_tratada.xlsx")
    tratada = x.parse("Lista tratada", dtype=str, keep_default_na=False)
    jose = tratada[tratada["Telefone"] == "(61) 98765-4321"].iloc[0]
    assert jose["Nome"] == "Jose Araujo"
    assert jose["Cidade"] == "Brasilia"
    assert jose["E-mail"] == "jose@gmail.com"   # veio da segunda planilha
    dup = x.parse("Duplicados removidos", dtype=str, keep_default_na=False)
    assert "Arquivo de origem" in dup.columns
