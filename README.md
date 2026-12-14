# Banco de Horas

Projeto de automação em Python para organizar saldos, vencimentos e tratativas de banco de horas. O fluxo operacional extrai dados do PDF mensal, atualiza o histórico em CSV e alimenta uma planilha Excel. O Power BI pode ler essas tabelas para exibir a fila de trabalho. Um segundo comando gera uma minuta consolidada em Word.

## Demonstração com dados fictícios

A demonstração começa com CSVs sintéticos gerados pelo próprio script e percorre a abertura de tratativas, o registro de condutas e a emissão do Word. O extrator de PDF está em `src/extract.py` e requer um PDF no leiaute esperado. O painel é descrito aqui como parte da arquitetura.

No PowerShell, na raiz do projeto:

```powershell
python -m venv .venv
.\.venv\Scripts\python.exe -m pip install -r requirements.txt
.\.venv\Scripts\python.exe src/demo.py
```

A pasta `demo_saida` receberá os CSVs, a planilha preenchida e o relatório em Word. Para repetir a demonstração, renomeie a pasta de saída da primeira execução.

| Vínculo fictício | Saldo oficial | Abertura automática |
| --- | --- | --- |
| 001 | +12h01 | Sim |
| 002 | −12h01 | Sim |
| 003 | +12h00 | Fora do recorte |
| 004 | −12h00 | Fora do recorte |

A segunda execução da atualização encontra as duas tratativas já existentes e preserva os preenchimentos. No Word, cada matrícula tem uma linha com as justificativas e condutas dentro das seis competências de origem até o fechamento.

## Organização do código

- `src/extract.py` lê o PDF e organiza os CSVs por competência.
- `src/atualizar_tratativas.py` atualiza o Excel conforme o saldo oficial por matrícula.
- `src/gerar_relatorio_divgp.py` gera a minuta consolidada para as matrículas solicitadas.
- `src/demo.py` prepara dados fictícios e executa a demonstração.
- `exemplos/modelo_tratativas.xlsx` fornece a estrutura vazia usada pela demonstração.

Para executar o extrator com uma planilha compatível em outro caminho, configure a variável de ambiente `BANCO_HORAS_EXCEL`. O padrão é `data/Tratativas.xlsx`.

## Dados de portfólio

O exemplo usa apenas vínculos fictícios. Os arquivos gerados durante a demonstração ficam fora do versionamento.
