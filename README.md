# Automações – Planilha CONTROLE e Planejamento Mensal

Scripts em Python que mantêm a **01_CONTROLE_CONTRATOS 5.xlsx** atualizada com as datas das
planilhas de origem e geram automaticamente as abas de **planejamento mensal**.

Todas as gravações são feitas pelo próprio Excel, via COM (`pywin32`). Assim, checkboxes,
formatação condicional, validações e tabelas não são perdidas, o que aconteceria se o arquivo
fosse salvo pelo `openpyxl`.

---

## 1. Visão geral

```
LISTA UNIFICADA DE MATERIAIS ──► coletaDatasNacional.py     ──► CONTROLE  col AN  (Material local)
FOLLOW UP IMPORTADOS_2026    ──► coletaDatasImportado.py    ──► CONTROLE  col AQ  (P.O Date)
FOLLOW UP IMPORTADOS_2026    ──► coletaMaterialImportado.py ──► CONTROLE  col AR  (Material import.)
MANUFATURA E PRODUÇÃO 2026   ──► atualizarFabrica.py        ──► CONTROLE  col AX  (Montagem)
GERENCIAMENTO DE PROJETOS    ──► atualizarDocs.py           ──► CONTROLE  (Docs)

CONTROLE + FOLLOW UP         ──► gerarPlanejamento.py       ──► 02_PLANEJAMENTO_<MÊS>.xlsx  aba "Planej. Mmm - AA"
```

| Script | Como roda |
|---|---|
| Os 5 scripts da CONTROLE | Manualmente, pelo `executarTodos.py` (gera também o relatório PDF em `relatorios\`) |
| `gerarPlanejamento.py` | Automaticamente, pelo loop do `DASHBOARD-GestaoPedidos\atualizar_dashboards.py` |

---

## 2. Arquivos da pasta

| Arquivo | Função |
|---|---|
| `executarTodos.py` | Roda os scripts da CONTROLE em ordem e gera o relatório PDF |
| `coletaDatasNacional.py` | Data de previsão do material nacional → **AN** |
| `coletaDatasImportado.py` | Data do PO (Follow Up, coluna "Data PO") → **AQ** |
| `coletaMaterialImportado.py` | Data prevista do fornecedor (Follow Up, coluna I) → **AR** |
| `atualizarFabrica.py` | Deadline de montagem (Manufatura) → **AX** |
| `atualizarDocs.py` | Datas de documentação (Gerenciamento de Projetos) → CONTROLE |
| `gerarPlanejamento.py` | Cria ou atualiza a aba de planejamento do mês |
| `backup.py` | Backup antes de alterar: no máximo 10 por arquivo |
| `relatorio.py` | Registro das alterações e PDF no padrão Aselco |

---

## 3. Regras de negócio

### 3.1 Material importado (coluna AR)
Origem: `FOLLOW UP IMPORTADOS_2026.xlsx`, aba **IMPORTADOS 2026**, coluna **I – Data prevista Fornecedor (SO)**.
A ligação com a CONTROLE é pelo **PV** (coluna B do Follow Up e coluna C da CONTROLE).

- O PV pode ter vários POs.
- Se **algum** PO estiver vazio ou "Pendente", a AR fica **em branco**.
- Linhas com **"NA"** (não se aplica) são ignoradas.
- Se **todos** os POs tiverem data, a AR recebe a **data crítica**, que é a data mais próxima de hoje.
- Células da AR com fórmula nunca são sobrescritas.

### 3.2 Planejamento mensal
Arquivo: `P:\CONTRATOS\DEZ_26\02_PLANEJAMENTO_DEZ_26.xlsx`, configurado em `ARQ_PLANEJAMENTO`.

**Aba CONFIG:** **B1** = mês (`5` ou `Mai`) e **B2** = ano (`2027` ou `27`).

**Quem entra na aba:** PVs da CONTROLE com **FIRMADO (M)** dentro do mês e **REAL. (N)** vazia,
ou seja, firmados e ainda não faturados. Se o mesmo PV tiver a mesma data em várias linhas,
os valores são somados.

**Colunas preenchidas:**

| Coluna do planejamento | Origem |
|---|---|
| Cliente | CONTROLE H |
| Número de PV | CONTROLE C |
| CONTRATUAL | CONTROLE M (Firmado) |
| Valor | CONTROLE K |
| EQUIPAMENTO | CONTROLE B |
| DATA PO | CONTROLE AQ |
| PRONTO ORIGEM | CONTROLE AR |
| MAT.LOCAL | CONTROLE AN |
| **Atividade** | Primeira etapa pendente da CONTROLE (ver abaixo) |
| **N PO** / **FORNECEDOR** | Follow Up, todos os POs e fornecedores do PV separados por " / " |
| Status, coluna A | **Manuais**: são preservados a cada atualização |

**Atividade:** o script percorre as etapas na ordem abaixo. A primeira com data e **sem OK marcado** vira
`AGUARDANDO <ETAPA> - dd/mm/aa`.

| Etapa | Data | OK |
|---|---|---|
| Docs | AK | AL |
| Material local | AN | AO |
| Material importado | AR | AS |
| Logística | AU | AV |
| Montagem | AX | AY |
| Teste | BA | BB |
| Entrega | BD | BE |

Etapas com "-" ou vazias são tratadas como "não se aplica". Se todas estiverem OK, a Atividade fica
**AGUARDANDO FATURAMENTO**.

**Aba nova:** é criada a partir do layout da `Planej. Jan - 27` (`ABA_MODELO`), com a tabela, o TOTAL e a
Média. O **NUMERÁRIO** e o **RESUMO** vêm copiados do modelo e devem ser ajustados à mão.

**Aba existente:** entram os PVs novos e saem os que já foram faturados; Status e coluna A são mantidos.
Se nada mudou, o arquivo **não é salvo** e não gera backup.

---

## 4. Como usar

### Planejamento (automático)
1. Abra o planejamento e preencha a **CONFIG** (B1 = mês, B2 = ano).
2. **Salve e feche** o arquivo.
3. Em poucos segundos a aba `Planej. Mmm - AA` aparece. O terminal do `ATUALIZAR.bat` mostra:
   ```
   Planejamento: Aba 'Planej. Mai - 27' criada
   Planejamento: PVs firmados e não faturados: 33  |  Total: R$ ...
   ```

A aba também é atualizada sozinha sempre que a **CONTROLE** é salva.

### CONTROLE (manual)
```powershell
python "P:\!Automatização-pastas\Planilha_CONTROLE\executarTodos.py"
```

### Simular sem gravar
```powershell
python coletaMaterialImportado.py --simular
python gerarPlanejamento.py --simular
```

---

## 5. Execução automática (loop)

- Arquivo: `DASHBOARD-GestaoPedidos\atualizar_dashboards.py --loop`, pela tarefa agendada
  **"Aselco - Atualizar Dashboards"**.
- Confere a cada **1 segundo** a assinatura (data de modificação + tamanho) da **CONTROLE** e do **planejamento**.
- Só abre o Excel quando um dos dois mudou. A assinatura é relida depois de rodar, para o próprio salvamento
  não disparar outra execução.
- Se der erro (por exemplo, arquivo aberto), registra uma vez no log e tenta de novo na próxima mudança.
- Log: `DASHBOARD-GestaoPedidos\log_atualizacao.txt`, exibido em tempo real pelo `monitor_log.py`.

> Depois de alterar o **atualizar_dashboards.py**, reinicie o loop: encerre o `pythonw.exe` e execute a tarefa
> agendada de novo. Mudanças nos scripts desta pasta valem na hora, porque o loop chama o script a cada execução.

---

## 6. Backups

- Pasta **`backups`**, ao lado da planilha alterada:
  - CONTROLE: `P:\!Automatização-pastas\backups\`
  - Planejamento: `P:\CONTRATOS\DEZ_26\backups\`
- Criados **somente quando algo vai mudar**.
- No máximo **10 por arquivo**: ao criar o 11º, o mais antigo é apagado (`MAXIMO` em `backup.py`).

---

## 7. Problemas comuns

| Sintoma | Causa / solução |
|---|---|
| "arquivo aberto por …" no log | O planejamento ou a CONTROLE está aberto. Salve e feche: o script só grava com o arquivo fechado |
| Mudei o mês e nada aconteceu | A CONFIG não foi salva ou o arquivo ficou aberto. Confira B1/B2, salve e feche |
| Data aparece como `15/03/yyyy` | Formato gravado em inglês no Excel em português. Os scripts já usam `dd/mm/aaaa`; células antigas: Ctrl+1 → `dd/mm/aaaa` |
| Excel "fantasma" travando o arquivo | Gerenciador de Tarefas → Detalhes → encerre o `EXCEL.EXE` sem janela |
| Mudança no loop não fez efeito | Reinicie o `pythonw.exe` da tarefa agendada |
| Virou o mês da pasta (ex.: `JAN_27`) | Atualize `ARQ_PLANEJAMENTO` em `gerarPlanejamento.py` e `PLANEJAMENTO` em `atualizar_dashboards.py` |

---

## 8. Requisitos

- Windows com Microsoft Excel (em português).
- Python 3 com `openpyxl`, `pywin32` e `pandas`:
  ```powershell
  pip install openpyxl pywin32 pandas
  ```
