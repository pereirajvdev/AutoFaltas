# AutoFaltas

Automação do sistema de RH que gera as fichas de faltas (lançamentos **682** e **619**) em PDF.

## Modos de entrada (use exatamente um)

```powershell
python src/main.py vinculos.xlsx                      # 1) planilha (1ª aba): Matrícula | Início | Fim
python src/main.py 2017-2024 --mat 22057              # 2) intervalo (ou ano único) + matrícula
python src/main.py --registros "[{`"matricula`":`"1234`",`"inicio`":2017,`"fim`":2019}]" `
       --pasta "D:\Fichas" --retorno ret.json         # 3) JSON
```

Opções: `--pasta`, `--retorno`, `--perf`, `--rapido`, `--sem-cache`.

## Validação antes da automação
Argumentos, planilha/JSON, matrículas, anos, associações, consolidação e destinos (criação e permissão de gravação) são validados **antes** de abrir o sistema. Qualquer erro encerra a execução (código 2) sem iniciar a automação.

## Processamento em lote
1. Cada vínculo é expandido (início..fim, inclusive) e consolidado por matrícula (sem anos repetidos, ordenado).
2. O Gerador é aberto uma vez e todas as matrículas são selecionadas e confirmadas juntas.
3. Para cada lançamento, o código é preenchido no primeiro ano. Nos anos seguintes, só o ano é alterado. A ordem é 619 e depois 682.
4. Em cada lançamento, são processados em ordem crescente todos os anos distintos solicitados para as matrículas. Cada PDF contém os resultados disponíveis para as matrículas selecionadas (`FALTAS <lançamento> <ano>.pdf`).

Exemplo: `1234 → 2017–2020` e `5678 → 2018–2021` selecionam as duas matrículas uma vez; cada lançamento percorre a união dos anos, de 2017 a 2021.

## Destino dos PDFs (prioridade)
1. `--pasta` (qualquer modo; criada se não existir).
2. `--registros` com mais de uma matrícula **distinta**: `--pasta` é obrigatória.
3. Sem `--pasta`: planilha → pasta do `.xlsx`; `--mat`/`--registros` com 1 matrícula → pasta do servidor (nome lido na janela, normalizado) em `C:\Users\Joao Castro\Desktop\JOAO\Servidores`. Sem nome identificado, nada é gerado.

## Retorno (`--retorno`, só com `--registros`)
Gravado de forma atômica (arquivo `.tmp` + `os.replace`); reiniciado a cada execução como "não concluída".

```json
{ "status": "sucesso|parcial|falha", "sucesso": true,
  "pastas_processadas": [], "total_pastas": 0,
  "total_fichas_salvas": 0, "falhas": [{"pasta": null, "ano": 2018, "motivo": "..."}],
  "erro": "" }
```
Só contam PDFs existentes, não vazios e gerados/atualizados nesta execução; só entram pastas com PDFs válidos. `sucesso` exige todos os PDFs previstos (anos distintos × lançamentos) e nenhuma falha. O `motivo` identifica matrículas, lançamento e ano.

## Falhas
Falhas preservam os PDFs já gerados. Ao final é impresso um resumo (lote, matrículas, combinações matrícula/ano, PDFs, falhas, pastas).

## Testes
`python tests/test_lote.py` (simula os módulos de GUI; roda em qualquer SO).
