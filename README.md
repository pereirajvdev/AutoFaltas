# AutoFaltas

Automação do Gerador de Relatórios (Recursos Humanos e Folha de Pagamento) que gera os PDFs `FALTAS <lançamento> <ano>.pdf` (lançamentos 682 e 619).

Use **exatamente um** modo de entrada por execução.

## Modo 1 — Planilha Excel (`.xlsx`)

```powershell
python src/main.py vinculos.xlsx
```

Lê somente a **primeira aba**. O cabeçalho é procurado nas 20 primeiras linhas; colunas em qualquer ordem, colunas extras são ignoradas.

| Campo | Variações aceitas (sem distinção de maiúsculas/acentos) |
|---|---|
| Matrícula | Matrícula, Mat, Matrícula Funcional |
| Início | Início, Início do vínculo, Data Inicial |
| Fim | Fim, Final, Término, Data Final |

Datas: data do Excel, `DD/MM/AAAA` ou `AAAA-MM-DD`. Matrícula: inteiro maior que zero. Anos entre 1900 e 2100. Início não pode ser posterior ao fim. Linhas totalmente vazias são ignoradas; qualquer outra linha inválida interrompe a execução **antes** da automação, indicando linha, campo, valor e motivo.

## Modo 2 — Intervalo (ou ano único) e uma matrícula

```powershell
python src/main.py 2017-2024 --mat 22057
python src/main.py 2019 --mat 22057
```

## Modo 3 — Lista de vínculos em JSON

```powershell
python src/main.py --registros "[{`"matricula`":`"1234`",`"inicio`":2017,`"fim`":2019}]"
# Também pode gravar o destino efetivo em um arquivo JSON:
python src/main.py --registros "[{`"matricula`":`"1234`",`"inicio`":2017,`"fim`":2019}]" --retorno retorno.json
```

Lista de objetos com `matricula` (inteiro ou texto numérico), `inicio` e `fim` (anos). Erros apontam o índice (`registros[i]`) e o motivo.

## Consolidação dos anos

Cada vínculo expande para todos os anos de início a fim (inclusive). Os anos são consolidados **por matrícula**, sem repetições, e cada par (matrícula, ano) é processado uma única vez. Anos que exigem o mesmo conjunto de matrículas são processados juntos, num único Gerador.

## Destino dos PDFs

1. `--pasta "D:\Fichas"`, se informada (força o destino em qualquer modo);
2. senão a lógica automática (pasta do servidor para matrícula única; pasta da planilha no modo 1; pasta padrão dos servidores nos demais casos).

A pasta é criada se não existir.

No modo `--registros`, `--retorno retorno.json` grava o retorno no mesmo formato usado pelo AutoFicha:

```json
{
  "status": "sucesso",
  "sucesso": true,
  "pastas_processadas": ["C:/Servidores/NOME DO SERVIDOR"],
  "total_pastas": 1,
  "total_fichas_salvas": 2,
  "falhas": [],
  "erro": ""
}
```

Só são contabilizados PDFs existentes e com conteúdo. `status` pode ser `sucesso`, `parcial` ou `falha`, conforme o resultado da geração.

## Outras opções

`--perf`, `--rapido`, `--sem-cache` (inalteradas). `--help` mostra todos os modos e exemplos.
