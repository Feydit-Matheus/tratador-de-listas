"""
Gera uma lista FICTÍCIA e "suja" para testar o Tratador de Listas sem usar dados reais.
Todos os nomes, documentos, telefones e e-mails são inventados.

Uso:  python gerar_lista_teste.py [quantidade] [arquivo_saida]
      python gerar_lista_teste.py 500 entrada/lista_ficticia.xlsx
"""

import random
import sys
from pathlib import Path

import pandas as pd

PRIMEIROS = ["Ana", "Bruno", "Carla", "Diego", "Eduarda", "Felipe", "Gabriela", "Hugo", "Isabela",
             "João", "Larissa", "Marcos", "Natália", "Otávio", "Paula", "Rafael", "Sofia", "Thiago",
             "Vitória", "Wesley", "Júlia", "Lucas", "Mariana", "Pedro", "Camila", "Rodrigo"]
SOBRENOMES = ["Silva", "Souza", "Oliveira", "Santos", "Pereira", "Lima", "Carvalho", "Ferreira",
              "Rodrigues", "Almeida", "Costa", "Gomes", "Ribeiro", "Martins", "Araújo", "Barbosa"]
CIDADES = [("Brasília", "DF", "61"), ("Taguatinga", "DF", "61"), ("Goiânia", "GO", "62"),
           ("São Paulo", "SP", "11"), ("Belo Horizonte", "MG", "31"), ("Salvador", "BA", "71")]
DOMINIOS = ["gmail.com", "hotmail.com", "outlook.com", "yahoo.com.br"]
ERROS_DOMINIO = {"gmail.com": "gmail.con", "hotmail.com": "hotmal.com", "outlook.com": "outlook.con"}


def cpf_aleatorio(rng):
    n = [rng.randint(0, 9) for _ in range(9)]
    for t in (9, 10):
        s = sum(n[i] * (t + 1 - i) for i in range(t))
        n.append((s * 10) % 11 % 10)
    return "".join(map(str, n))


def registro_limpo(rng, i):
    nome = f"{rng.choice(PRIMEIROS)} {rng.choice(['da', 'de', ''])} {rng.choice(SOBRENOMES)} {rng.choice(SOBRENOMES)}"
    nome = " ".join(nome.split())
    cidade, uf, ddd = rng.choice(CIDADES)
    usuario = (nome.split()[0] + "." + nome.split()[-1]).lower()
    usuario = usuario.translate(str.maketrans("áéíóúâêôãõç", "aeiouaeoaoc")) + str(i)
    return {
        "Nome": nome,
        "CPF": cpf_aleatorio(rng),
        "Celular": f"{ddd}9{rng.randint(1000, 9999)}{rng.randint(1000, 9999)}",
        "E-mail": f"{usuario}@{rng.choice(DOMINIOS)}",
        "Cidade": cidade,
        "UF": uf,
        "CEP": f"{rng.randint(10000, 99999)}{rng.randint(100, 999)}",
        "Origem": rng.choice(["Indicação", "Site", "Evento"]),
    }


def sujar(rng, r):
    r = dict(r)
    sorteio = rng.random()
    if sorteio < 0.25:   # formatação diferente
        c = r["Celular"]
        r["Celular"] = rng.choice([f"({c[:2]}) {c[2:7]}-{c[7:]}", f"+55 {c}", f"0{c[:2]} {c[2:]}"])
        r["Nome"] = rng.choice([r["Nome"].upper(), r["Nome"].lower(), "  " + r["Nome"] + " "])
        cpf = r["CPF"]
        r["CPF"] = f"{cpf[:3]}.{cpf[3:6]}.{cpf[6:9]}-{cpf[9:]}"
    elif sorteio < 0.32:  # CPF inválido (dígito trocado)
        r["CPF"] = r["CPF"][:-1] + str((int(r["CPF"][-1]) + 1) % 10)
    elif sorteio < 0.38:  # telefone incompleto
        r["Celular"] = r["Celular"][:7]
    elif sorteio < 0.44:  # e-mail com domínio digitado errado
        u, d = r["E-mail"].split("@")
        r["E-mail"] = f"{u}@{ERROS_DOMINIO.get(d, d)}"
    elif sorteio < 0.48:  # e-mail sem @
        r["E-mail"] = r["E-mail"].replace("@", "")
    elif sorteio < 0.55:  # campos em branco
        r[rng.choice(["CPF", "E-mail", "CEP"])] = ""
    return r


def gerar(qtd=500, semente=42):
    rng = random.Random(semente)
    base = [registro_limpo(rng, i) for i in range(qtd)]
    linhas = [sujar(rng, r) for r in base]
    # ~12% de duplicados: mesma pessoa com variações (maiúsculas, formato, só parte dos campos)
    for r in rng.sample(base, k=int(qtd * 0.12)):
        dup = dict(r)
        dup["Nome"] = dup["Nome"].upper()
        c = dup["Celular"]
        dup["Celular"] = f"({c[:2]}) {c[2:7]}-{c[7:]}"
        dup[rng.choice(["E-mail", "CEP", "Cidade"])] = ""
        linhas.append(dup)
    rng.shuffle(linhas)
    return pd.DataFrame(linhas)


if __name__ == "__main__":
    qtd = int(sys.argv[1]) if len(sys.argv) > 1 else 500
    destino = Path(sys.argv[2]) if len(sys.argv) > 2 else Path("entrada/lista_ficticia.xlsx")
    destino.parent.mkdir(parents=True, exist_ok=True)
    df = gerar(qtd)
    df.to_excel(destino, index=False)
    print(f"{len(df)} registros fictícios gravados em {destino}")
