# Organizador de Declaração de Imposto de Renda (Excel)

Projeto desenvolvido para o desafio **Criando Um Organizador de Declaração de Imposto de Renda**, da **DIO** (especialista Felipe Aguiar), com foco em organização documental, navegação estilo sistema, validações automáticas e análise visual de dados fiscais no Excel.

> **Aviso de Privacidade:** Todos os dados preenchidos na planilha (nome, CPF, CNPJs, valores, banco e notas) são **100% fictícios**, apenas para demonstração das fórmulas e validações. O CPF `123.456.789-09` é utilizado exclusivamente como exemplo matemático válido no cálculo do Módulo 11.

---

## Objetivo do Projeto

Centralizar em uma única pasta de trabalho Excel todas as informações necessárias antes do preenchimento oficial da Declaração do IRPF, permitindo:

- Navegar entre módulos por meio de um **Menu Principal** interativo (`HIPERLINK`);
- Validar dados cadastrais automaticamente (incluindo **validação matemática do CPF via Módulo 11**, sem macros);
- Padronizar entradas com **Listas Suspensas** alimentadas pela aba `Bancos_Apoio`;
- Controlar status de **Informes de Rendimentos** e **Notas/Recibos Dedutíveis** com formatação condicional e filtros;
- Acompanhar indicadores e gráficos consolidados em um **Painel Analítico**.

---

## Estrutura das Abas

| Aba | Finalidade | Principais Recursos |
| --- | --- | --- |
| **Menu** | Tela inicial e central de navegação | Cards clicáveis (`HIPERLINK`), resumo executivo, checklist de preparação e links externos oficiais (Receita Federal / e-CAC) |
| **Titular** | Ficha cadastral e conta para restituição | Campos editáveis destacados, máscaras personalizadas (CPF, CEP, telefone, data), validação de e-mail, `PROCV` bancário e indicador de completude (`0%` a `100%`) |
| **Informes** | Controle de informes de bancos, corretoras e empregador | ID automático (`INF-01`...), `PROCV` do código COMPE, CNPJ formatado, totais, filtros e status visual |
| **Notas** | Registro de recibos e notas fiscais | ID automático (`NOT-01`...), `PROCV` automático para indicar dedutibilidade, subtotal dedutível separado e status de comprovantes |
| **Bancos_Apoio** | Tabelas auxiliares de referência | 18 instituições financeiras/fontes com código COMPE e links, tipos de informe, categorias de despesas, status, estado civil e 27 UFs |
| **Resumo_Dashboard** | Painel consolidado e motor de validação | KPIs gerais, tabelas via `SOMASE`/`CONT.SES`, 2 gráficos nativos e demonstração passo a passo do cálculo de CPF (Módulo 11) |

---

## Demonstração Visual

### Menu Principal
![Menu Principal](images/menu-principal.png)

### Formulário do Titular
![Formulário do Titular](images/formulario-titular.png)

### Tela de Informes
![Tela de Informes](images/tela-informes.png)

### Tela de Notas e Recibos
![Tela de Notas e Recibos](images/tela-notas.png)

### Painel Analítico e Validação do CPF
![Painel Analítico e Validação do CPF](images/resumo-dashboard.png)

---

## Formatações Personalizadas Aplicadas

| Campo | Máscara no Excel | Exemplo exibido |
| --- | --- | --- |
| CPF | `000"."000"."000"-"00` | `123.456.789-09` |
| CNPJ | `00"."000"."000"/"0000"-"00` | `10.000.001/0001-00` |
| CEP | `00000"-"000` | `01001-000` |
| Telefone | `"("00") "00000"-"0000` | `(11) 90000-0000` |
| Data | `dd/mm/yyyy` | `15/08/1992` |
| Moeda | `"R$ "#,##0.00` | `R$ 48.500,00` |

---

## Principais Fórmulas Utilizadas (Equivalentes em PT-BR)

- **Navegação interna e links externos:** `=HIPERLINK("#Titular!A1"; "1. FORMULÁRIO DO TITULAR →")`
- **Busca automática de código COMPE e dedutibilidade:** `=SEERRO(PROCV(D10; Bancos_Apoio!$B$8:$F$25; 2; FALSO); "---")`
- **Identificação automática de registros:** `=SE(E(C10=""; D10=""); ""; "INF-" & TEXTO(LIN()-9; "00"))`
- **Totais e contagens condicionais:** `SOMA`, `SOMASE`, `CONT.SE`, `CONT.SES`, `CONT.VALORES`
- **Validação nativa de CPF (Módulo 11 — sem VBA):** normalização com `SUBSTITUIR`, `VALOR` e `TEXTO`; cálculo dos dígitos verificadores `DV1` e `DV2` com `EXT.TEXTO` e `MOD`; e bloqueio de sequências repetidas com `REPT` e `ESQUERDA`.

> A opção por fórmulas nativas (arquivo `.xlsx`, sem macros `.xlsm`) garante funcionamento multiplataforma no Excel Desktop, Excel Web, Excel Mobile e Google Sheets.

---

## Resumo dos Dados Fictícios de Exemplo

- **Informes (6 registros):** R$ 48.500,00 tributáveis | R$ 10.385,55 isentos + tributação exclusiva | R$ 2.971,30 de IRRF retido | 3 conferidos (50,0%) e 2 pendentes
- **Notas e Recibos (7 registros):** R$ 8.740,00 totais | R$ 8.450,00 com indicação dedutível (96,7%) | 4 com comprovante OK (57,1%) e 1 pendente
- **Pendências abertas:** 3 itens | **Prontidão geral:** 69,0%

---

## Como Usar

1. Baixe o arquivo `organizador-imposto-de-renda.xlsx`.
2. Comece pela aba **Titular**, substituindo os campos em azul claro pelos seus dados (mantenha as células brancas/cinzas intactas, pois contêm fórmulas).
3. Cadastre seus documentos nas abas **Informes** e **Notas** usando as listas suspensas.
4. Acompanhe o que falta pelo **Menu** e pelos gráficos do **Resumo_Dashboard**.
5. Antes da transmissão, sempre confira os tetos e regras oficiais vigentes no portal da Receita Federal (`gov.br/receitafederal`).

---

## Tecnologias e Conceitos

- Microsoft Excel (`.xlsx`)
- Validação de Dados e Listas Dependentes
- Formatação Personalizada e Formatação Condicional
- `PROCV`, `SOMASE`, `CONT.SES`, `HIPERLINK` e Lógica de Módulo 11
- Gráficos Nativos (Barras Horizontais e Rosca)
- Documentação Técnica em Markdown no GitHub

---

## Autor

**Kauan de Morais Reis**  
[LinkedIn](https://www.linkedin.com/in/kauan-de-morais-reis) · [GitHub](https://github.com/kauan-beep)
