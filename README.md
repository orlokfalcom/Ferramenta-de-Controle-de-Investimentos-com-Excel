# 📊 Simulador Premium de Investimentos em Fundos Imobiliários (FIIs)

![Banner de Capa](images/fii_simulator_banner.png)

> **Desafio de Projeto DIO** - Desenvolvimento de uma ferramenta avançada de simulação de juros compostos e análise comparativa de investimentos em Fundos Imobiliários (FIIs) utilizando Excel e automação em Python.

---

## 📌 Apresentação do Projeto

Este repositório contém uma solução de nível **Premium** para a simulação de investimentos em FIIs. A planilha foi criada programaticamente via Python (`openpyxl`), aplicando conceitos modernos de UI/UX para planilhas (paleta *Navy Blue & Mint Green*, linhas de grade visíveis, fontes limpas e larguras de coluna autoajustadas).

O grande diferencial deste simulador é a **análise comparativa em tempo real entre dois cenários**:
1.  **Com Reinvestimento de Dividendos (Bola de Neve Ativa)**: Os aluguéis recebidos compram novas cotas mensalmente, gerando juros compostos.
2.  **Sem Reinvestimento de Dividendos**: Os dividendos são sacados e o patrimônio cresce apenas com a valorização de mercado e aportes do bolso.

---

## 🚀 Funcionalidades Premium

*   **Dashboard com 5 Cards de KPI (Simétrico)**:
    *   *Total Investido*: Capital total aportado diretamente do bolso do investidor.
    *   *Patrimônio C/ Reinvestimento*: Patrimônio acumulado no período final com reinvestimento ativo.
    *   *Patrimônio S/ Reinvestimento*: Patrimônio acumulado se todos os dividendos fossem sacados.
    *   *Diferença (Bola de Neve)*: Lucro líquido adicional gerado **exclusivamente** pelo efeito dos juros compostos dos dividendos.
    *   *Renda Mensal Final*: O valor da renda passiva mensal gerada no último mês da simulação.
*   **Gráfico Comparativo de Três Linhas**:
    *   📈 **Linha Verde (Patrimônio C/ Reinvestimento)**: Mostra o crescimento exponencial clássico.
    *   🔸 **Linha Laranja (Patrimônio S/ Reinvestimento)**: Mostra o crescimento linear/sub-exponencial.
    *   ⚪ **Linha Cinza (Total Investido)**: Representa o custo de aquisição (dinheiro do bolso).
*   **Marcadores de Conquistas (Formatatação Condicional)**:
    *   🟢 **Efeito Magic Number**: A coluna de *Cotas Reinvestidas* fica destacada em verde suave quando os dividendos mensais atingem o valor para comprar pelo menos **1 cota adicional** sozinhos (`Cotas >= 1.0`).
    *   🔵 **Independência de Aportes**: A coluna de *Rendimentos* é destacada em azul suave no mês exato em que a sua renda passiva mensal passa a ser **igual ou maior** que o seu aporte mensal (`Rendimentos >= Aporte`).
*   **Aba Explicativa de Glossário**: Uma guia com definições e exemplos de mercado para conceitos como FIIs, Dividend Yield e Efeito Bola de Neve.

---

## 📂 Estrutura da Planilha Excel

A planilha `Simulador_Investimentos_FIIs.xlsx` é composta por duas abas:

### 1. 📈 Aba "Simulador Dinâmico"
Espaço interativo de cálculo. Contém:
1.  **Parâmetros de Entrada (Colunas B-C)**:
    *   *Aporte Inicial (R$)*: Capital de partida.
    *   *Aporte Mensal (R$)*: Poupança recorrente mensal.
    *   *Rendimento Mensal (%)*: Dividend Yield médio esperado.
    *   *Preço Médio da Cota (R$)*: Cotação das cotas.
    *   *Valorização da Cota (% a.m.)*: Estimativa de crescimento inflacionário da cotação.
    *   *Período da Simulação (Meses)*: Duração total (1 a 240 meses).
    *   *Reinvestir Dividendos?*: Menu interativo (Sim/Não).
2.  **Dashboard de KPIs (Colunas E-R, Linhas 3-5)**: Cards dinâmicos que se adaptam imediatamente ao período digitado.
3.  **Tabela Mês a Mês (Colunas E-Q, Linha 11 em diante)**: 240 meses de projeção matemática de fluxo de caixa.
4.  **Gráfico Interativo (Colunas B-C, Linha 12 em diante)**: Gráfico de linhas estilizado que exibe o poder dos juros compostos.

### 2. 📖 Aba "Guia e Conceitos"
Guia educacional detalhando conceitos essenciais do mercado de renda passiva imobiliária.

---

## 🧮 Lógica de Fórmulas e Dinâmica Excel

Para manter o arquivo leve e compatível com qualquer software de planilhas (Microsoft Excel, Google Sheets, LibreOffice Calc) sem depender de macros (VBA), todas as automações foram feitas com fórmulas de matriz dinâmicas:

1.  **Busca Dinâmica por Período**:
    Os Cards de KPI utilizam a função `=INDEX()` para buscar na tabela o valor exato correspondente ao mês digitado pelo usuário na célula `C8`.
    *   *Exemplo (Patrimônio C/ Reinvestimento)*: `=INDEX(M13:M252, $C$8)`
    *   *Exemplo (Diferença Bola de Neve)*: `=H4-K4` (Diferença entre os valores calculados nos cards de Patrimônio Com e Sem Reinvestimento).
2.  **Crescimento Comparativo**:
    *   A cota do aporte do mês é calculada dividindo o Aporte Recorrente pelo Preço da Cota do respectivo mês (`H13/F13`).
    *   No cenário **Com Reinvestimento**, as cotas se acumulam somando as adquiridas por aportes e por dividendos (`G13+I13+K13`).
    *   No cenário **Sem Reinvestimento**, as cotas acumulam apenas via novos aportes do bolso do investidor (`N12+I13`).

---

## 🛠️ Como Usar ou Regenerar a Planilha

### Apenas Usar a Planilha (Excel / Google Sheets)
1.  Baixe o arquivo [Simulador_Investimentos_FIIs.xlsx](Simulador_Investimentos_FIIs.xlsx).
2.  Abra no seu software de preferência.
3.  Altere os parâmetros nas células de `C3` a `C9` para ver todo o painel, cards e gráfico mudarem em tempo real!

### Regenerar a Planilha via Python
Se desejar modificar o motor de regras, cores ou temas do arquivo de forma programática:
1.  Certifique-se de possuir o Python 3 instalado.
2.  Instale a biblioteca `openpyxl`:
    ```bash
    pip install openpyxl
    ```
3.  Execute o script gerador:
    ```bash
    python generate_sheet.py
    ```
4.  O arquivo `.xlsx` será recriado no diretório atual.

---

## 📊 Análise Financeira Prática

Realizando uma simulação com os valores padrão da ferramenta:
*   **Aporte Inicial**: R$ 10.000,00
*   **Aporte Mensal**: R$ 500,00
*   **Dividend Yield**: 0,80% a.m.
*   **Período**: 120 meses (10 anos)

**Resultados no Dashboard**:
*   *Total Investido*: R$ 70.000,00
*   *Patrimônio Sem Reinvestimento*: R$ 93.992,30
*   *Patrimônio Com Reinvestimento*: **R$ 139.771,94**
*   *Diferença (Bola de Neve)*: **+ R$ 45.779,64** (Mais de **65% de ganho adicional** obtido exclusivamente pelo reinvestimento dos dividendos!)
*   *Renda Passiva Mensal*: **R$ 1.077,05** (Passando a pagar o dobro do próprio aporte mensal!)

Isso ilustra de forma clara o poder da disciplina e da paciência nos investimentos de longo prazo.

---
*Desenvolvido como atividade educacional para o Desafio de Projeto da Digital Innovation One (DIO).*
