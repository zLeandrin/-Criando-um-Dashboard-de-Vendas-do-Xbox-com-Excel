# Dashboard de Vendas — Xbox Game Pass (2024)

Dashboard executivo interativo desenvolvido no Microsoft Excel ([`Dashboard_Vendas_Xbox.xlsx`](./Dashboard_Vendas_Xbox.xlsx)) com foco na organização, tratamento e visualização de dados de vendas de assinaturas e *Season Passes* do **Xbox Game Pass** referentes ao ano de **2024**.

O objetivo do projeto é transformar dados brutos em informações visuais claras e acionáveis, apoiando a análise de desempenho comercial e a tomada de decisões baseadas em dados.

---

## Estrutura da Pasta de Trabalho

A pasta de trabalho é organizada em **4 abas**, utilizando uma arquitetura com **`PivotCache` único compartilhado** para garantir filtragem sincronizada em todo o dashboard:

| Aba | Função |
|---|---|
| `A̳ssets` | Recursos visuais da marca (logos Xbox, EA Play e Minecraft), ícones e paleta de cores oficial. |
| `B̳ases` | Base de dados estruturada na tabela `Tabela1` (`A1:O296`), contendo **295 registros de vendas** (Jan–Dez/2024) e colunas calculadas. |
| `C̳álculos` | Camada analítica com 5 Tabelas Dinâmicas, blocos de fórmulas dinâmicas protegidos com `IFERROR`, séries auxiliares para gráficos e auditoria estática. |
| `D̳ashboard` | Painel executivo interativo com menu lateral de filtros, KPIs, gráficos nativos e tabela resumo por plano (configurado para impressão em 1 página Paisagem). |

### Paleta de Cores

Identidade visual fiel aos ativos da aba `A̳ssets`, combinada com tons neutros de alto contraste:

- **Verde Principal (Xbox):** `#22C55E`
- **Verde Lima:** `#9BC848`
- **Verde Menta:** `#2AE6B1`
- **Menta Claro (destaques):** `#5BF6A8`
- **Fundo Neutro (*negative zone*):** `#E8E6E9`
- **Menu Lateral / Cabeçalhos:** `#0F1F17`

---

## Tratamento de Dados e Camada Analítica

### Aba `B̳ases` (`Tabela1`)
- Remoção do filtro automático residual que ocultava 197 registros, garantindo que todos os **295 registros** estejam visíveis e ativos.
- Expansão da `Tabela1` de `A1:M296` para `A1:O296` com duas colunas calculadas:
  - **`Mês` (coluna N):** chave cronológica no formato `01 - Jan` a `12 - Dez`, independente de idioma do Excel:
    ```excel
    =RIGHT("0"&MONTH(D2),2)&" - "&CHOOSE(MONTH(D2),"Jan","Fev","Mar","Abr","Mai","Jun","Jul","Ago","Set","Out","Nov","Dez")
    ```
  - **`Receita Bruta` (coluna O):** soma dos valores da assinatura base e dos *Season Passes* (`EA Play` e `Minecraft`), tratando com segurança textos `" - "` quando o add-on não é contratado:
    ```excel
    =SUM(F2,I2,K2)
    ```

### Aba `C̳álculos`
- **5 Tabelas Dinâmicas** (mesmo `PivotCache`):
  - `PT_Resumo` — Consolidado geral de receita líquida, assinantes, receita bruta, cupons, assinatura base, EA Play e Minecraft.
  - `PT_Mensal` — Evolução mensal de receita líquida e volume de assinantes.
  - `PT_Planos` — Receita líquida, assinantes e cupons por plano (ordenado por receita decrescente).
  - `PT_Tipo` — Desempenho por periodicidade (`Monthly`, `Quarterly`, `Annual`).
  - `PT_Renovacao` — Distribuição de assinantes e receita por status de renovação automática (`Yes` / `No`).
- **Blocos de Fórmulas Dinâmicas:** KPIs, subtítulos dinâmicos com `FIXED()`, composição da receita, séries fixas de 12 meses (chaves protegidas como texto `@`), tipo de assinatura, renovação automática e resumo executivo por plano — todos protegidos com `IFERROR`.
- **Auditoria Estática:** 7 validações diretas contra `B̳ases` (`SUM`, `COUNTA`, checagem `Receita Bruta - Cupons = Receita Líquida`). Resultado: **7/7 `OK` e 0 erros de fórmula**.

---

## Recursos Visuais e Interatividade (`D̳ashboard`)

### Filtros Sincronizados (Menu Lateral)
4 Segmentações de Dados (*Slicers*) conectadas simultaneamente às 5 Tabelas Dinâmicas:
- **Plano** (`Ultimate`, `Standard`, `Core`)
- **Tipo de Assinatura** (`Monthly`, `Quarterly`, `Annual`)
- **Renovação Automática** (`Yes`, `No`)
- **Mês (2024)** (`01 - Jan` a `12 - Dez`)

### Cartões de KPI Dinâmicos
1. **Receita Líquida** (com `%` sobre a Receita Bruta)
2. **Total de Assinantes** (com taxa de Renovação Automática)
3. **Ticket Médio** (Receita Líquida por assinante)
4. **Receita de Add-ons** (EA Play + Minecraft e `%` sobre a Receita Bruta)
5. **Descontos (Cupons)** (com `%` de impacto sobre a Receita Bruta)

### Gráficos e Tabela Executiva
1. **Evolução Mensal (Combo Coluna + Linha):** Receita Líquida (R$) no eixo primário e volume de Assinantes no eixo secundário, com rótulos com fundo branco para evitar sobreposição.
2. **Receita Líquida por Plano (Barras Horizontais):** comparação direta entre `Ultimate`, `Standard` e `Core`.
3. **Composição da Receita (Barras Horizontais):** contraste visual entre Minecraft Pass, EA Play Pass, Assinatura Base e Cupons (negativo).
4. **Receita por Tipo de Assinatura (Rosca):** participação de Mensal, Trimestral e Anual.
5. **Renovação Automática (Rosca):** proporção de assinantes com renovação ativa (`Sim` vs. `Não`).
6. **Resumo Executivo por Plano (Tabela Dinâmica no rodapé):** assinantes, receita líquida, `%` de receita, ticket médio, cupons e impacto de cupons por plano + total.

---

## Principais Indicadores e Insights (2024)

### Resumo Geral

| Indicador | Valor |
|---|---:|
| Receita Líquida (`Total Value`) | R$ 7.633,00 |
| Receita Bruta (Base + Add-ons) | R$ 9.755,00 |
| Total de Assinantes | 295 |
| Ticket Médio | R$ 25,87 |
| Receita Assinatura Base | R$ 2.935,00 (30,1% da bruta) |
| Receita Add-ons (EA Play + Minecraft) | R$ 6.820,00 (69,9% da bruta) |
| — Minecraft Season Pass | R$ 3.880,00 (39,8% da bruta) |
| — EA Play Season Pass | R$ 2.940,00 (30,1% da bruta) |
| Descontos em Cupons | R$ 2.122,00 (21,8% da bruta) |
| Renovação Automática Ativa | 148 assinantes (50,2%) |

### Desempenho por Plano

| Plano | Assinantes | Receita Líquida | % Receita | Ticket Médio | Cupons | Impacto Cupons |
|---|---:|---:|---:|---:|---:|---:|
| **Ultimate** | 98 | R$ 5.388,00 | 70,6% | R$ 54,98 | R$ 982,00 | 15,4% |
| **Standard** | 96 | R$ 1.801,00 | 23,6% | R$ 18,76 | R$ 1.079,00 | 37,5% |
| **Core** | 101 | R$ 444,00 | 5,8% | R$ 4,40 | R$ 61,00 | 12,1% |
| **Total** | **295** | **R$ 7.633,00** | **100,0%** | **R$ 25,87** | **R$ 2.122,00** | **21,8%** |

### Distribuição por Periodicidade e Renovação

| Dimensão | Categoria | Assinantes | Receita Líquida |
|---|---|---:|---:|
| **Tipo de Assinatura** | Mensal (`Monthly`) | 139 | R$ 3.571,00 (46,8%) |
| **Tipo de Assinatura** | Trimestral (`Quarterly`) | 85 | R$ 2.308,00 (30,2%) |
| **Tipo de Assinatura** | Anual (`Annual`) | 71 | R$ 1.754,00 (23,0%) |
| **Renovação Automática** | Sim (`Yes`) | 148 (50,2%) | R$ 3.786,00 |
| **Renovação Automática** | Não (`No`) | 147 (49,8%) | R$ 3.847,00 |

### Recomendações de Negócio
1. **Expandir o *upsell* no plano Core:** o plano `Core` concentra a maior base de assinantes (101), mas gera apenas **5,8% da receita líquida** por não incluir add-ons. Ofertas de migração para `Standard` ou `Ultimate` têm alto potencial de retorno.
2. **Revisar a política de cupons no plano Standard:** os descontos consomem **37,5%** da receita bruta do plano `Standard` (R$ 1.079,00 em cupons — mais da metade do total de descontos da operação).
3. **Ações de retenção para renovação automática:** **49,8% da base** (147 assinantes, equivalentes a **R$ 3.847,00**) está sem renovação automática, representando risco direto de *churn*.
4. **Valorizar os Season Passes:** `EA Play` e `Minecraft` respondem por **69,9% da receita bruta**, consolidando-se como principal alavanca de faturamento.
5. **Sazonalidade / Consistência:** após o início gradual em Jan–Fev, a receita manteve estabilidade entre Mar e Nov (R$ 770 a R$ 832/mês, com pico em **Out/2024: R$ 832,00**). Dezembro apresenta dados parciais até o dia 16 (R$ 389,00).

---

## Como Utilizar

1. Abra o arquivo [`Dashboard_Vendas_Xbox.xlsx`](./Dashboard_Vendas_Xbox.xlsx) no **Microsoft Excel** (recomendado Excel 2016+ ou Microsoft 365).
2. Navegue até a aba **`D̳ashboard`** para visualizar o painel completo.
3. Clique nos botões do menu lateral (**Plano**, **Tipo de Assinatura**, **Renovação Automática** ou **Mês (2024)**) para filtrar dinamicamente todos os KPIs, gráficos e a tabela resumo. Use `Ctrl` + clique para seleções múltiplas ou o ícone de filtro com "X" no cabeçalho da segmentação para limpar o filtro.
4. Para atualizar com novos registros:
   - Adicione as novas linhas diretamente na tabela `Tabela1` da aba **`B̳ases`** (as colunas calculadas `Mês` e `Receita Bruta` se expandem automaticamente).
   - Acesse **Dados → Atualizar Tudo** (`Ctrl + Alt + F5`) para recalcular todas as Tabelas Dinâmicas, indicadores e gráficos.
5. Para auditar os dados e fórmulas, consulte a aba **`C̳álculos`**.
