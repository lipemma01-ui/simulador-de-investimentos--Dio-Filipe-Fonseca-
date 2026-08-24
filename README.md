# 🏢 Simulador de Investimentos em Fundos Imobiliários (FIIs)

Projeto desenvolvido como **desafio de projeto da [DIO](https://www.dio.me/)**, aplicando conceitos de Excel na construção de uma ferramenta prática de simulação de investimentos em Fundos de Investimento Imobiliário.

## 🎯 Objetivo

Investidores iniciantes em FIIs costumam ter as mesmas dúvidas: *quanto investir por mês? por quanto tempo? quanto isso vira de patrimônio? quanto vou receber de dividendos? e como dividir esse dinheiro entre os tipos de fundo?*

Esta planilha responde a todas essas perguntas automaticamente, a partir de poucos parâmetros informados pelo usuário.

## 🧰 Conceitos e recursos aplicados

- Função financeira **`VF` / `FV`** (Valor Futuro) para projeção de patrimônio
- **Intervalos nomeados** para deixar as fórmulas legíveis
- **`PROCV` / `VLOOKUP`** com chave concatenada (`PERFIL & "-" & TIPO`)
- **`SOMASE` / `SUMIF`** para validação dos percentuais por perfil
- **`SEERRO` / `IFERROR`** para tratamento de falhas na busca
- **Validação de dados** (lista suspensa de perfis)
- Formatação de moeda e percentual, formatação condicional visual (azul = input, verde = resultado)
- **Gráficos** de colunas e barras
- Separação clara entre **entradas, cálculos e resultados**

## 📊 Estrutura da planilha

O arquivo [`Simulador_Investimentos_FII.xlsx`](./Simulador_Investimentos_FII.xlsx) tem três abas:

### Aba `APP` — a interface do simulador

**1. Configurações**

| Campo | Descrição |
|---|---|
| Salário Mensal | Renda bruta mensal do usuário |
| Rendimento da Carteira | Dividend yield médio mensal dos FIIs (ex.: 0,600% a.m.) |
| Sugestão de Investimento | `=salario*30%` — regra prática de 30% da renda |

**2. Investimento Mensal**

| Campo | Fórmula |
|---|---|
| Quanto investir por mês? | *input* |
| Por quantos anos? | *input* |
| Taxa de rendimento mensal | *input* |
| **Patrimônio acumulado** | `=VF(taxa_mensal; qtd_anos*12; aporte*-1)` |
| **Dividendos mensais** | `=patrimonio * rendimento_carteira` |
| Total aportado no período | `=aporte * qtd_anos * 12` |
| Rendimento acumulado | `=patrimonio - total_aportado` |

**3. Cenários de Longo Prazo**

Tabela comparando patrimônio e dividendo mensal em **2, 5, 10, 20 e 30 anos**, com gráfico de colunas. Os anos são editáveis.

**4. Alocação por Perfil de Investidor**

Escolhendo o perfil (**Conservador**, **Moderado** ou **Agressivo**), a planilha distribui o aporte mensal entre os seis tipos de FII — PAPEL, TIJOLO, HÍBRIDOS, FOFs, DESENVOLVIMENTO e HOTELARIAS — usando:

```excel
=SEERRO(PROCV($D$29&"-"&B33; Perfis!$A:$D; 4; FALSO); 0)
```

Também mostra quanto do patrimônio final ficaria alocado em cada tipo, com gráfico de barras.

### Aba `Perfis` — a matriz de alocação

Tabela com os percentuais de cada tipo de FII por perfil, e uma **chave concatenada** (`=B3&"-"&C3`) que permite o `PROCV` fazer uma busca com dois critérios usando apenas uma coluna.

Uma coluna de conferência usa `SOMASE` para validar que **cada perfil soma exatamente 100%**.

| Tipo | Conservador | Moderado | Agressivo |
|---|---|---|---|
| PAPEL | 30% | 32% | 50% |
| TIJOLO | 50% | 35% | 10% |
| HÍBRIDOS | 10% | 8% | 5% |
| FOFs | 10% | 5% | 5% |
| DESENVOLVIMENTO | 0% | 10% | 20% |
| HOTELARIAS | 0% | 10% | 10% |

### Aba `Instruções`

Passo a passo de uso, lista dos intervalos nomeados e premissas de cálculo.

## 🔤 Intervalos nomeados

Em vez de fórmulas cheias de referências como `=VF($D$13;$D$12*12;$D$11*-1)`, a planilha usa nomes:

| Nome | Célula |
|---|---|
| `salario` | `APP!$D$6` |
| `rendimento_carteira` | `APP!$D$7` |
| `sugestao_investimento` | `APP!$D$8` |
| `aporte` | `APP!$D$11` |
| `qtd_anos` | `APP!$D$12` |
| `taxa_mensal` | `APP!$D$13` |
| `patrimonio` | `APP!$D$14` |

Resultado: `=VF(taxa_mensal; qtd_anos*12; aporte*-1)` — autoexplicativo.

## 🧮 Exemplo de simulação

Com aporte de **R$ 200/mês**, taxa de **1,079% a.m.** e yield de **0,60% a.m.**:

| Prazo | Patrimônio Acumulado | Dividendo Mensal |
|---|---|---|
| 2 anos | R$ 5.445,53 | R$ 32,67 |
| 5 anos | R$ 16.755,38 | R$ 100,53 |
| 10 anos | R$ 48.656,84 | R$ 291,94 |
| 20 anos | R$ 225.039,68 | R$ 1.350,24 |
| 30 anos | R$ 864.433,93 | R$ 5.186,60 |

O efeito dos juros compostos fica evidente: **o aporte é o mesmo, mas o patrimônio de 30 anos é quase 4x o de 20 anos.**

## ⚠️ Premissas e limitações

- **Duas taxas distintas**: a *taxa de rendimento mensal* faz o patrimônio crescer (valorização + reinvestimento), enquanto o *rendimento da carteira* representa o dividendo distribuído. São premissas independentes.
- A função `VF` assume aportes constantes ao final de cada período.
- Não considera inflação, imposto de renda, taxas de corretagem ou variação real dos dividendos.
- Ferramenta **educacional** de simulação — **não constitui recomendação de investimento**.

## 🖼️ Capturas de tela

_(salve suas imagens na pasta `/images` e referencie aqui)_

```md
![Aba APP](./images/app.png)
![Cenários](./images/cenarios.png)
![Alocação por perfil](./images/perfil.png)
```

## 📚 Aprendizados

- Uso da função `VF` para projeções financeiras sem precisar montar tabela mês a mês.
- **Intervalos nomeados** como técnica de legibilidade e manutenção de planilhas.
- `PROCV` com **chave concatenada** para resolver buscas com múltiplos critérios.
- Importância de separar visualmente **entradas** (o que o usuário edita) de **saídas** (o que a planilha calcula).
- Documentar premissas na própria planilha evita interpretações erradas dos resultados.

## 👤 Autor

Desenvolvido por **Filipe** como parte da trilha de Excel da [Digital Innovation One (DIO)](https://www.dio.me/).
