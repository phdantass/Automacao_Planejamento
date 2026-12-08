# Automação do Planejamento Mensal

Gera e mantém atualizada, de forma automática, a **aba de planejamento de cada mês**: a lista dos
pedidos firmados para o mês que ainda não foram faturados, com valor, etapa atual e dados de compra.

Script: `gerarPlanejamento.py`

> Nesta documentação, nomes de arquivos, caminhos e valores são **genéricos**.
> Os caminhos reais ficam nas constantes de configuração, no início do script.

---

## 1. Planilhas envolvidas

| Planilha | Papel | O que é |
|---|---|---|
| **Planilha de controle de contratos** | Origem | Base central da carteira de pedidos. Cada linha é um pedido de venda (PV), com cliente, equipamento, valor, data de entrega firmada, data de faturamento e o cronograma de etapas internas, cada uma com data prevista e uma caixa de OK |
| **Follow-up de importados** | Origem | Acompanhamento das compras internacionais: cada linha é um item de um pedido de compra (PO) a um fornecedor, ligado ao PV |
| **Planilha de planejamento** | Destino | Visão mensal de faturamento. Cada aba é um mês. A aba **CONFIG** define qual mês gerar |

---

## 2. Como funciona

```
Planilha de controle  ─┐
                       ├──► gerarPlanejamento.py ──► Planilha de planejamento
Follow-up importados  ─┘                              aba "Planej. Mmm - AA"
                                ▲
                       aba CONFIG (mês e ano)
```

1. O script lê o **mês e o ano** na aba CONFIG da planilha de planejamento.
2. Busca na planilha de controle os pedidos com data **firmada** naquele mês e **ainda não faturados**.
3. Completa cada pedido com **PO e fornecedor** (follow-up) e com a **atividade atual** (etapa pendente).
4. Cria a aba do mês ou, se ela já existir, atualiza.

---

## 3. Regras

### Quem entra
- Data **Firmado** dentro do mês e ano da CONFIG.
- Coluna **Realizado** vazia, ou seja, ainda não faturado.
- Se o mesmo pedido tiver a mesma data em várias linhas, os valores são somados.

### Colunas da aba

| Coluna | Origem |
|---|---|
| Cliente, Número de PV, Contratual, Valor, Equipamento | Planilha de controle |
| Data PO, Pronto origem, Mat. local | Planilha de controle (datas das etapas) |
| **Atividade** | Primeira etapa pendente (ver abaixo) |
| **N PO** / **Fornecedor** | Follow-up, todos os POs e fornecedores do pedido separados por " / " |
| Status e coluna de marcação | **Manuais**: preservados a cada atualização |

### Atividade
O script percorre as etapas na ordem abaixo. A primeira com data e **sem OK marcado** vira
`AGUARDANDO <ETAPA> - dd/mm/aa`.

1. Documentação
2. Material local
3. Material importado
4. Logística
5. Montagem
6. Teste
7. Entrega

- Etapas com "-" ou vazias são tratadas como "não se aplica".
- Se todas estiverem OK, a Atividade fica **AGUARDANDO FATURAMENTO**.
- A ordem e as colunas ficam na lista `ETAPAS` do script.

### Aba nova × aba existente
- **Aba nova:** é criada copiando o layout de uma aba modelo (`ABA_MODELO`), com a tabela, o total e a média.
  Campos fixos do modelo, como numerário e resumo, devem ser ajustados à mão.
- **Aba existente:** entram os pedidos novos e saem os que já foram faturados; os campos manuais são mantidos.
- **Sem mudança:** se nada mudou, o arquivo **não é salvo** e não gera backup.

---

## 4. Como usar

1. Abra a planilha de planejamento e vá na aba **CONFIG**:
   - **B1** = mês (`5` ou `Mai`)
   - **B2** = ano (`2027` ou `27`)
2. **Salve e feche** o arquivo.
3. Em poucos segundos a aba `Planej. Mmm - AA` aparece, e o terminal de monitoramento mostra:
   ```
   Planejamento: Aba 'Planej. Mai - 27' criada
   Planejamento: PVs firmados e não faturados: NN  |  Total: R$ X.XXX,XX
   ```

A aba do mês da CONFIG também é atualizada sozinha sempre que a planilha de controle é salva.

**Rodar manualmente ou simular:**
```powershell
python gerarPlanejamento.py            # gera ou atualiza a aba
python gerarPlanejamento.py --simular  # só mostra o que entraria, sem gravar
```

---

## 5. Execução automática

- Um script de monitoramento roda em segundo plano por uma **tarefa agendada do Windows**.
- A cada **1 segundo**, confere se a planilha de controle ou a de planejamento mudou (data de modificação + tamanho).
- Só abre o Excel quando houve mudança. A conferência é refeita depois de rodar, para o próprio salvamento
  não disparar uma nova execução.
- Se der erro (por exemplo, arquivo aberto), registra uma vez no log e tenta de novo na próxima mudança.
- O log aparece em tempo real no terminal de monitoramento.

A gravação é feita pelo próprio Excel (`pywin32`), preservando tabelas, fórmulas e formatações.

---

## 6. Backups

- Pasta **`backups`**, ao lado da planilha de planejamento.
- Criados **somente quando a aba vai mudar**.
- No máximo **10**: ao criar o 11º, o mais antigo é apagado (`MAXIMO` em `backup.py`).

---

## 7. Problemas comuns

| Sintoma | Causa / solução |
|---|---|
| "arquivo aberto por …" no log | A planilha de planejamento está aberta. Salve e feche: o script só grava com o arquivo fechado |
| Mudei o mês e nada aconteceu | A CONFIG não foi salva ou o arquivo ficou aberto. Confira B1/B2, salve e feche |
| Aba nova com numerário/resumo errados | Esses campos vêm da aba modelo; ajuste à mão |
| Mudou a pasta do mês | Atualize `ARQ_PLANEJAMENTO` no script e o caminho do planejamento no script de monitoramento |

---

## 8. Requisitos

- Windows com Microsoft Excel (em português).
- Python 3 com `openpyxl` e `pywin32`:
  ```powershell
  pip install openpyxl pywin32
  ```
