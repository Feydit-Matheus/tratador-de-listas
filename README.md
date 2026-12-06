# Tratador de Listas

Ferramenta em Python que padroniza, valida e deduplica listas de cadastro (Excel ou CSV) e gera um relatório de qualidade com antes e depois. Desenvolvida no Projeto de Extensão (PEX) do CST em Análise e Desenvolvimento de Sistemas.

## O que ela faz

| Etapa | Detalhe |
| --- | --- |
| Importação | Lê `.xlsx` e `.csv` (detecta separador e codificação). Reconhece colunas como Nome, CPF/CNPJ, Telefone/Celular/WhatsApp, E-mail, Cidade, UF e CEP. Outras colunas são ignoradas. |
| Padronização | Nome com maiúsculas corretas ("Maria da Silva"), telefone `(61) 98765-4321`, CPF/CNPJ com máscara, e-mail minúsculo, CEP `00000-000`. |
| Validação | CPF e CNPJ pelo dígito verificador, incluindo o CNPJ alfanumérico; telefone por DDD e formato; e-mail por formato, com correção de domínios digitados errado (`gmail.con` vira `gmail.com`); UF e CEP. |
| Deduplicação | Junta registros que compartilham CPF/CNPJ, e-mail ou nome + telefone, mesmo escritos de formas diferentes. Mantém o registro mais completo e preenche os campos vazios com os dados dos duplicados. |
| Exportação | `saida/<lista>_tratada.xlsx` com três abas: Lista tratada, Pendências e Duplicados removidos. |
| Relatório | `saida/<lista>_relatorio.html` com o antes e depois por campo e o tempo de processamento. |
| Histórico | `saida/historico_execucoes.csv` com uma linha por execução, usado para medir os indicadores do projeto. |

**LGPD:** tudo roda localmente. O relatório e o histórico só contêm números agregados, nunca dados pessoais. Para prints, use `--amostra-mascarada`.

> **Vai só usar a ferramenta?** Leia o [Guia rápido de uso](GUIA_RAPIDO.md), em linguagem simples e sem programação.

## Instalação (uma vez)

1. Instale o Python 3.11 ou superior (python.org). No Windows, marque **"Add Python to PATH"**.
2. Na pasta do projeto, rode:

```
pip install -r requirements.txt
```

## Uso

1. Coloque as listas na pasta `entrada`.
2. Rode:

```
python tratador_listas.py
```

3. Os resultados aparecem na pasta `saida`.

Opções:

```
python tratador_listas.py minha_lista.xlsx           # um arquivo específico
python tratador_listas.py --remover-invalidos        # remove registros sem telefone nem e-mail válido
python tratador_listas.py --amostra-mascarada        # gera 10 linhas mascaradas para prints
python tratador_listas.py --sem-acentos              # remove acentos de nomes e cidades
python tratador_listas.py --unificar cliente_x       # junta todas as planilhas da pasta numa só lista
```

## Executável para Windows (sem instalar Python no computador do MEI)

No computador de desenvolvimento, dê dois cliques em `gerar_executavel.bat`. Ele cria `dist/TratadorDeListas.exe`. Copie o `.exe` para o computador do MEI junto com uma pasta `entrada` vazia. Daí é só pôr as listas na pasta `entrada` e dar dois cliques no `.exe`.

## Testes

```
python gerar_lista_teste.py 500 entrada/lista_ficticia.xlsx   # gera uma lista fictícia "suja"
python -m pytest -v                                          # 29 testes automatizados
```

## Google Forms do PEX IV

O arquivo `criar_formulario.gs` cria o questionário para os clientes. As instruções estão no topo do arquivo.

## Roteiro do piloto (PEX V)

1. **Antes:** cronometre o dono do MEI tratando uma lista real do jeito de sempre e anote os minutos.
2. Rode a ferramenta na mesma lista bruta. O relatório traz o tempo e a qualidade de antes e depois.
3. Repita com 2 ou 3 listas. O `historico_execucoes.csv` acumula tudo.
4. Tire prints do relatório HTML e da amostra mascarada, nunca da lista real.
5. Peça ao dono a nota de facilidade de uso (de 1 a 5) e duas frases de feedback.
