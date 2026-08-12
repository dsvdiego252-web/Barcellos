# Dashboard Casa de Carne Barcellos

Mesma dinâmica usada no dashboard da Farmácia Polo e Polo: você atualiza a planilha
na pasta do projeto, roda o atualizador, e o dashboard publicado no Vercel já sobe
com os dados novos.

Diferença importante: a Barcellos é uma casa de carne, então este projeto **não**
aplica nenhuma regra de PIS/Cofins monofásico nem tabela de NCM de medicamentos
(isso é específico de farmácia). O CST e a alíquota usados são sempre os que já
constam na própria planilha.

## Como atualizar o dashboard

1. Abra `Resumo_Barcellos.xlsx` (use `Modelo_Resumo_Barcellos.xlsx` como ponto de
   partida na primeira vez) e lance as vendas na aba **Saidas** e as compras na aba
   **Entradas** — uma linha por lançamento.
2. Salve e feche a planilha no Excel (o script não consegue ler o arquivo se ele
   estiver aberto).
3. Rode `Atualizar_Dashboard_Barcellos.bat` (duplo clique) ou, no terminal:
   ```
   python atualizar_barcellos.py
   ```
4. O script lê a planilha, gera `dados/dashboard_dados.js` e `dados/resumo_dados.js`,
   e já faz commit + push para a branch `main` do GitHub. O Vercel publica a nova
   versão automaticamente em 1-2 minutos.

Na primeira vez, ajuste em `Atualizar_Dashboard_Barcellos.bat` o caminho da pasta
(`set "PROJETO=..."`) para onde a planilha realmente fica no seu computador, e em
`atualizar_barcellos.py` confirme o nome do arquivo em `PLANILHA` caso use um nome
diferente de `Resumo_Barcellos.xlsx`.

## Colunas da planilha

Abas **Saidas** e **Entradas**, mesmas colunas nas duas:

| Coluna | O que é |
|---|---|
| `Periodo` | Data usada para agrupar por mês |
| `data_ent` | Data do documento |
| `entrada` | Número do documento/nota fiscal |
| `produto` | Código interno do produto |
| `descricao_produto` | Descrição do produto |
| `cfop` | CFOP da operação |
| `quantidade` | Quantidade (kg ou unidades) |
| `valor_liq` | Valor líquido da operação |
| `base_icms`, `aliq_icms`, `valor_icms`, `cst_icms` | Dados de ICMS |
| `ncm_produto` | NCM do produto (formate a coluna como **Texto** no Excel para não perder o zero à esquerda dos NCMs do capítulo 02 — carnes) |
| `base_pis`, `aliq_pis`, `valor_pis`, `cst_pis` | Dados de PIS |
| `base_cofins`, `aliq_cofins`, `valor_cofins`, `cst_cofins` | Dados de Cofins |

## O que o dashboard mostra

**Comercial**
- Resumo: vendas × compras por período, margem bruta, top produtos.
- Saídas / Entradas: filtros por período, CFOP e NCM, gráfico diário, produtos e lançamentos.

**Fiscal**
- ICMS e PIS/Cofins: débito × crédito por período e valor a recolher.
- Sequência de Notas: identifica números de nota faltando na numeração das vendas.
- Reforma Tributária: cruza cada NCM vendido/comprado com a tabela oficial dos
  Anexos da LC 214/2025 (Cesta Básica Nacional = alíquota zero de IBS/CBS; Anexo
  VII = redução de 60%) — útil porque a maior parte das carnes in natura entra na
  Cesta Básica Nacional, enquanto embutidos/industrializados costumam ficar fora.
- Conferência: como não existe uma tabela oficial de regras fiscais por NCM para
  carnes (diferente da farmácia), esta aba compara os próprios lançamentos entre
  si e aponta quando o mesmo NCM aparece com mais de uma combinação de CST/alíquota
  — sinal de possível erro de digitação ou classificação a revisar.

## Estrutura do projeto

```
index.html                        dashboard (abre direto ou via Vercel)
atualizar_barcellos.py            lê a planilha e gera os dados
Atualizar_Dashboard_Barcellos.bat atalho para rodar tudo no Windows
Modelo_Resumo_Barcellos.xlsx      planilha modelo com 1 aba "Leia-me"
dados/dashboard_dados.js          dados completos (gerado, não editar)
dados/resumo_dados.js             resumo leve para carregamento rápido (gerado)
dados/tipi_data.js                tabela oficial NCM × Reforma Tributária (estática)
```
