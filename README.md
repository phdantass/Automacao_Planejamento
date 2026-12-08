# Automações – Planilha de Controle e Planejamento Mensal

Scripts em Python que mantêm a **planilha de controle de contratos** atualizada com as datas das
planilhas de origem e geram automaticamente as abas de **planejamento mensal**.

Todas as gravações são feitas pelo próprio Excel, via COM (`pywin32`). Assim, checkboxes,
formatação condicional, validações e tabelas não são perdidas, o que aconteceria se o arquivo
fosse salvo pelo `openpyxl`.

> Nesta documentação, nomes de arquivos, caminhos e valores são **genéricos**.
> Os caminhos reais ficam nas constantes de configuração, no início de cada script.

---

## Planilhas envolvidas

| Planilha | O que é |
|---|---|
| **Planilha de controle de contratos** (aba CONTROLE) | Base central da carteira de pedidos. Cada linha é um pedido de venda (PV), com cliente, equipamento, valor, data de entrega firmada com o cliente, data de faturamento e o cronograma de etapas internas (documentação, compras, importação, logística, montagem, teste e entrega), cada uma com sua data prevista e uma caixa de OK |
| **Follow-up de importados** | Acompanhamento das compras internacionais. Cada linha é um item de um pedido de compra (PO) a um fornecedor do exterior, ligado ao PV, com data do PO, confirmação do fornecedor e data prevista para o material ficar pronto na origem |
| **Lista de materiais nacionais** | Compras de fornecedores nacionais por PV, com a previsão de chegada de cada item |
| **Planilha de manufatura** | Cronograma da fábrica, com o prazo de montagem de cada PV |
| **Gerenciamento de projetos** | Cronograma de engenharia e documentação por PV |
| **Planilha de planejamento** | Visão mensal de faturamento. Cada aba é um mês e lista os pedidos firmados e ainda não faturados, com valor, em que etapa cada um está e os dados de compra (PO e fornecedor). A aba CONFIG define qual mês gerar |

---

## 1. Visão geral

```
Lista de materiais nacionais ──► coletaDatasNacional.py     ──► CONTROLE  (Material local)
Follow-up de importados      ──► coletaDatasImportado.py    ──► CONTROLE  (Data do PO)
Follow-up de importados      ──► coletaMaterialImportado.py ──► CONTROLE  (Material importado)
Planilha de manufatura       ──► atualizarFabrica.py        ──► CONTROLE  (Montagem)
Gerenciamento de projetos    ──► atualizarDocs.py           ──► CONTROLE  (Documentação)

CONTROLE + Follow-up         ──► gerarPlanejamento.py       ──► Planilha de planejamento, aba "Planej. Mmm - AA"
```

| Script | Como roda |
|---|---|
| Scripts da CONTROLE | Manualmente, pelo `executarTodos.py` (gera também um relatório PDF) |
| `gerarPlanejamento.py` | Automaticamente, por um loop de monitoramento (ver seção 5) |

---

## 2. Arquivos da pasta

| Arquivo | Função |
|---|---|
| `executarTodos.py` | Roda os scripts da CONTROLE em ordem e gera o relatório PDF |
| `coletaDatasNacional.py` | Previsão do material nacional → coluna de Material local |
| `coletaDatasImportado.py` | Data do PO → coluna de Data do PO |
| `coletaMaterialImportado.py` | Data prevista do fornecedor → coluna de Material importado |
| `atualizarFabrica.py` | Prazo de montagem → coluna de Montagem |
| `atualizarDocs.py` | Datas de documentação → colunas de Documentação |
| `gerarPlanejamento.py` | Cria ou atualiza a aba de planejamento do mês |
| `backup.py` | Backup antes de alterar: no máximo 10 por arquivo |
| `relatorio.py` | Registro das alterações e geração do PDF |

---

## 3. Regras de negócio

### 3.1 Material importado
Origem: planilha de follow-up de importados, coluna **Data prevista do fornecedor**.
A ligação com a CONTROLE é pelo **número do pedido (PV)**.

- Um pedido pode ter vários POs.
- Se **algum** PO estiver vazio ou "Pendente", a célula fica **em branco**.
- Linhas com **"NA"** (não se aplica) são ignoradas.
- Se **todos** os POs tiverem data, a célula recebe a **data crítica**, que é a data mais próxima de hoje.
- Células com fórmula nunca são sobrescritas.

### 3.2 Planejamento mensal

**Aba CONFIG:** **B1** = mês (`5` ou `Mai`) e **B2** = ano (`2027` ou `27`).

**Quem entra na aba:** pedidos da CONTROLE com data **Firmado** dentro do mês e coluna **Realizado** vazia,
ou seja, firmados e ainda não faturados. Se o mesmo pedido tiver a mesma data em várias linhas,
os valores são somados.

**Colunas preenchidas:**

| Coluna do planejamento | Origem |
|---|---|
| Cliente, Número de PV, Contratual, Valor, Equipamento | CONTROLE |
| Data PO, Pronto origem, Mat. local | CONTROLE (colunas de etapas) |
| **Atividade** | Primeira etapa pendente da CONTROLE (ver abaixo) |
| **N PO** / **Fornecedor** | Follow-up, todos os POs e fornecedores do pedido separados por " / " |
| Status e coluna de marcação | **Manuais**: são preservados a cada atualização |

**Atividade:** o script percorre as etapas na ordem abaixo. A primeira com data e **sem OK marcado** vira
`AGUARDANDO <ETAPA> - dd/mm/aa`.

1. Documentação
2. Material local
3. Material importado
4. Logística
5. Montagem
6. Teste
7. Entrega

Etapas com "-" ou vazias são tratadas como "não se aplica". Se todas estiverem OK, a Atividade fica
**AGUARDANDO FATURAMENTO**. A ordem e as colunas ficam na lista `ETAPAS` do script.

**Aba nova:** é criada copiando o layout de uma aba modelo (`ABA_MODELO`), com a tabela, o total e a média.
Campos fixos do modelo, como numerário e resumo, devem ser ajustados à mão.

**Aba existente:** entram os pedidos novos e saem os que já foram faturados; os campos manuais são mantidos.
Se nada mudou, o arquivo **não é salvo** e não gera backup.

---

## 4. Como usar

### Planejamento (automático)
1. Abra a planilha de planejamento e preencha a **CONFIG** (B1 = mês, B2 = ano).
2. **Salve e feche** o arquivo.
3. Em poucos segundos a aba `Planej. Mmm - AA` aparece. O terminal de monitoramento mostra:
   ```
   Planejamento: Aba 'Planej. Mai - 27' criada
   Planejamento: PVs firmados e não faturados: NN  |  Total: R$ X.XXX,XX
   ```

A aba também é atualizada sozinha sempre que a planilha de controle é salva.

### CONTROLE (manual)
```powershell
python executarTodos.py
```

### Simular sem gravar
```powershell
python coletaMaterialImportado.py --simular
python gerarPlanejamento.py --simular
```

---

## 5. Execução automática (loop)

- Um script de monitoramento (`atualizar_dashboards.py --loop`) roda em segundo plano por uma **tarefa agendada do Windows**.
- Confere a cada **1 segundo** a assinatura (data de modificação + tamanho) da planilha de controle e da planilha de planejamento.
- Só abre o Excel quando uma das duas mudou. A assinatura é relida depois de rodar, para o próprio salvamento
  não disparar outra execução.
- Se der erro (por exemplo, arquivo aberto), registra uma vez no log e tenta de novo na próxima mudança.
- O log é exibido em tempo real por um monitor no terminal (`monitor_log.py`).

> Depois de alterar o script de monitoramento, reinicie o loop: encerre o `pythonw.exe` e execute a tarefa agendada de novo.
> Mudanças nos scripts desta pasta valem na hora, porque o loop chama o script a cada execução.

---

## 6. Backups

- Pasta **`backups`**, criada ao lado da planilha alterada.
- Criados **somente quando algo vai mudar**.
- No máximo **10 por arquivo**: ao criar o 11º, o mais antigo é apagado (`MAXIMO` em `backup.py`).

---

## 7. Problemas comuns

| Sintoma | Causa / solução |
|---|---|
| "arquivo aberto por …" no log | A planilha está aberta. Salve e feche: o script só grava com o arquivo fechado |
| Mudei o mês e nada aconteceu | A CONFIG não foi salva ou o arquivo ficou aberto. Confira B1/B2, salve e feche |
| Data aparece como `15/03/yyyy` | Formato gravado em inglês no Excel em português. Os scripts já usam `dd/mm/aaaa`; células antigas: Ctrl+1 → `dd/mm/aaaa` |
| Excel "fantasma" travando o arquivo | Gerenciador de Tarefas → Detalhes → encerre o `EXCEL.EXE` sem janela |
| Mudança no loop não fez efeito | Reinicie o `pythonw.exe` da tarefa agendada |
| Mudou a pasta do mês | Atualize `ARQ_PLANEJAMENTO` em `gerarPlanejamento.py` e `PLANEJAMENTO` no script de monitoramento |

---

## 8. Requisitos

- Windows com Microsoft Excel (em português).
- Python 3 com `openpyxl`, `pywin32` e `pandas`:
  ```powershell
  pip install openpyxl pywin32 pandas
  ```
