# Guia rápido de uso — Tratador de Listas

Este guia é para quem vai usar a ferramenta no dia a dia. Você não precisa saber programar.

## Antes da primeira vez

Você vai receber uma pasta com:

- `TratadorDeListas.exe`: o programa
- `entrada`: a pasta onde você coloca as listas
- `saida`: a pasta onde aparecem os resultados (ela é criada sozinha na primeira vez)

Deixe tudo na mesma pasta, por exemplo em `Documentos\TratadorDeListas`.

## Passo a passo

1. **Coloque a lista na pasta `entrada`.** Pode ser Excel (.xlsx) ou CSV. Dá para colocar várias de uma vez.
2. **Feche a lista no Excel**, se ela estiver aberta.
3. **Dê dois cliques em `TratadorDeListas.exe`.** Uma janela preta abre e mostra uma linha "OK" para cada lista tratada.
4. **Aperte Enter** para fechar a janela.
5. **Abra a pasta `saida`.** Para cada lista há três arquivos:

| Arquivo | O que é | O que fazer |
| --- | --- | --- |
| `<lista>_tratada.xlsx` | A lista pronta, já padronizada e sem duplicados | É o arquivo que vai para o cliente (aba "Lista tratada") |
| `<lista>_relatorio.html` | O relatório de qualidade, com o antes e depois | Abra no navegador. Pode ser enviado ao cliente junto com a lista |
| `historico_execucoes.csv` | Um registro de todas as listas já tratadas | Não precisa mexer |

6. **Revise a aba "Pendências"** do arquivo tratado. Ela mostra os registros com algum dado inválido e o motivo, por exemplo "telefone inválido". Decida se corrige, se mantém ou se remove o registro antes de enviar.

## Opções úteis

Para usar uma opção, abra o Prompt de Comando dentro da pasta (clique na barra de endereço da pasta, digite `cmd` e aperte Enter) e digite:

| Quero... | Digite |
| --- | --- |
| Tirar acentos (para sistemas que não aceitam) | `TratadorDeListas.exe --sem-acentos` |
| Juntar várias planilhas do mesmo cliente numa lista só | `TratadorDeListas.exe --unificar nome_do_cliente` |
| Tirar da lista quem não tem telefone nem e-mail válido | `TratadorDeListas.exe --remover-invalidos` |
| Gerar uma amostra com dados escondidos, para prints | `TratadorDeListas.exe --amostra-mascarada` |

## Problemas comuns

| O que aparece | O que fazer |
| --- | --- |
| "Coloque as listas na pasta entrada" | A pasta `entrada` está vazia, ou a lista não é .xlsx nem .csv |
| "nenhuma coluna reconhecida" | Renomeie o cabeçalho das colunas para nomes como Nome, CPF, Telefone, E-mail, Cidade, UF, CEP |
| Erro de permissão ao salvar | Algum arquivo da pasta `saida` está aberto no Excel. Feche e rode de novo |
| O Windows mostra "O Windows protegeu o computador" | Clique em "Mais informações" e depois em "Executar assim mesmo". Isso acontece porque o programa não é de uma empresa grande, não por ter vírus |
| Um contato que é a mesma pessoa não foi unido | A ferramenta só une registros com o mesmo CPF/CNPJ, e-mail ou nome + telefone. Sem nenhum desses em comum, ela não arrisca unir pessoas diferentes |

## Cuidados com os dados (LGPD)

- As listas são processadas só no seu computador. Nada é enviado para a internet.
- Apague as listas brutas e tratadas das pastas `entrada` e `saida` 30 dias depois da entrega ao cliente.
- Para prints e apresentações, use a amostra mascarada, nunca a lista real.
