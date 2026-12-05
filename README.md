# Organizador do Imposto de Renda no Excel

Uma ferramenta no Excel que reúne, num só lugar, as informações necessárias para a declaração do Imposto de Renda: dados do contribuinte, rendimentos, dependentes, despesas, bens e dívidas. Ela tem **menu de navegação**, **validações automáticas**, **resumo com pendências** e **links rápidos** para os serviços da Receita Federal.

Projeto do Desafio de Projeto da DIO. A planilha é o arquivo [`organizador_imposto_de_renda.xlsx`](organizador_imposto_de_renda.xlsx).

> ⚠️ Os dados que vêm preenchidos (nome, CPF, valores) são um **exemplo fictício**. A ferramenta serve para **organizar** as informações e **não substitui** o programa oficial da Receita Federal.

![Menu](images/01_menu.png)

## O problema

Na hora de declarar, as informações estão espalhadas em informes de rendimento, recibos médicos, boletos da escola, extratos e contratos. Esta planilha funciona como um **agregador**: ao longo do ano, ou na época da declaração, cada informação vai para a aba certa, já validada. No fim, o Menu mostra os totais e o que ainda está pendente.

## Estrutura da planilha

| Aba | O que guarda | Destaques |
|---|---|---|
| **Menu** | Navegação, resumo, pendências e links rápidos | Botões para cada aba, totais automáticos e semáforo de pendências |
| **Contribuinte** | Nome, CPF, nascimento, UF, ano-calendário e conta para restituição | O exercício é calculado a partir do ano-calendário |
| **Rendimentos** | Fontes pagadoras, valores, IR retido e 13º | O tipo de rendimento vem de uma lista. Informe não recebido fica em amarelo |
| **Dependentes** | Nome, CPF, nascimento e parentesco | A idade em 31/12 do ano-calendário é calculada |
| **Despesas** | Saúde, educação, previdência, pensão... | Mostra **sozinha** se a despesa é dedutível, com a regra resumida |
| **Bens e Direitos** | Imóveis, veículos, contas e investimentos | Situação nos dois anos e variação calculada |
| **Dívidas** | Financiamentos e empréstimos | Situação nos dois anos e variação calculada |
| **Apoio** | Listas dos menus suspensos e tabela de regras das despesas | Bancos com código, UFs, grupos de bens e parentesco |

## Recursos usados

### Menus de navegação
- **Botões no Menu** com hiperlinks internos para cada aba.
- **"← Voltar ao Menu"** em todas as abas.
- Os itens de **Pendências** têm um link "Resolver →" que leva direto à aba do problema.

### Validações automáticas (Dados → Validação de Dados)

| Campo | Regra | Mensagem de erro |
|---|---|---|
| CPF (contribuinte e dependentes) | Exatamente 11 números: `=E(NÚM.CARACT(C7)=11;ÉNÚM(VALOR(C7)))` | "Digite só os 11 números, sem pontos, traços ou barras." |
| CPF/CNPJ de fontes, prestadores e credores | 11 **ou** 14 números | "Digite só números: 11 para CPF ou 14 para CNPJ." |
| Valores em R$ | Decimal maior ou igual a zero | "Informe um valor em reais maior ou igual a zero." |
| Datas | Entre 01/01/1900 e hoje | "Informe uma data válida, no passado." |
| E-mail | Precisa conter "@" | "O e-mail precisa ter @." |
| Ano-calendário | Inteiro entre 2015 e 2035 | "Informe um ano entre 2015 e 2035." |
| Tipo de rendimento, tipo de despesa, parentesco, grupo de bens, banco, UF, Sim/Não | **Lista suspensa** com intervalo nomeado da aba Apoio | "Escolha uma opção da lista." |

As colunas de CPF e CNPJ estão em **formato texto**, para não perder os zeros à esquerda.

### Fórmulas principais

| Onde | Fórmula (Excel em português) | O que faz |
|---|---|---|
| Despesas → Dedutível? | `=SE(B6="";"";SEERRO(PROCV(B6;tabela_despesas;2;FALSO);"?"))` | Busca na aba Apoio se o tipo de despesa é dedutível |
| Despesas → Regra resumida | `=SE(B6="";"";SEERRO(PROCV(B6;tabela_despesas;3;FALSO);"..."))` | Traz a regra, por exemplo "até 12% da renda tributável" |
| Dependentes → Idade | `=SE(D6="";"";DATADIF(D6;DATA(ano_base;12;31);"Y"))` | Idade em 31/12 do ano-calendário |
| Menu → Rendimentos tributáveis | `=SOMASES(Rendimentos!E6:E55;Rendimentos!D6:D55;"Tributável")` | Soma por tipo de rendimento |
| Menu → Despesas dedutíveis | `=SOMASES(Despesas!F6:F55;Despesas!H6:H55;"Sim")` | Soma só o que é dedutível |
| Menu → Pendências | `=CONT.SES(Despesas!G6:G55;"Não")` | Conta as despesas sem comprovante |
| Bens/Dívidas → cabeçalhos | `="Situação em 31/12/"&ano_base` | Os títulos acompanham o ano-calendário |

### Intervalos nomeados
`ano_base`, `tabela_despesas`, `lista_tipo_despesa`, `lista_tipo_rend`, `lista_parentesco`, `lista_grupos_bens`, `lista_bancos`, `lista_uf`, `lista_sim_nao` e `lista_tipo_decl`. Para vê-los, use **Fórmulas → Gerenciador de Nomes**.

### Formatação condicional
- **Linha amarela** em Rendimentos quando o informe não foi recebido, e em Despesas quando o comprovante não foi guardado.
- **Linha amarela** em Dependentes quando o nome está preenchido e o CPF não.
- **Verde/amarelo** no semáforo de pendências do Menu.

### Links rápidos
No Menu, há links para o **Meu Imposto de Renda** (Receita Federal), o **e-CAC** e a página inicial da Receita Federal.

### Interface amigável
- Linhas de grade e títulos de linha e coluna escondidos.
- Cabeçalhos congelados nas tabelas e filtros nas colunas.
- **Texto azul com borda** para o que o usuário preenche e **cinza** para o que é calculado.
- **Abas protegidas, sem senha:** só os campos de preenchimento aceitam digitação, e as fórmulas ficam a salvo. Para alterar a estrutura, use **Revisão → Desproteger Planilha**.

## Prints

| Contribuinte | Rendimentos |
|---|---|
| ![Contribuinte](images/02_contribuinte.png) | ![Rendimentos](images/03_rendimentos.png) |

| Despesas, com a dedutibilidade automática | Bens e Direitos |
|---|---|
| ![Despesas](images/05_despesas.png) | ![Bens e Direitos](images/06_bens_e_direitos.png) |

| Dependentes | Dívidas |
|---|---|
| ![Dependentes](images/04_dependentes.png) | ![Dívidas](images/07_dividas.png) |

![Apoio](images/08_apoio.png)

> Os prints foram gerados exportando a planilha para PDF no LibreOffice. No Excel, os botões do Menu aparecem com o texto branco. O LibreOffice pinta todo hiperlink de azul.

## Como usar

1. Abra a planilha e comece pelo **Menu**.
2. Em **Contribuinte**, troque os dados de exemplo pelos seus e ajuste o **ano-calendário**.
3. Apague as linhas de exemplo de cada aba e cadastre as suas informações. Os menus suspensos mostram as opções válidas.
4. Volte ao **Menu** para ver os totais e resolver as **pendências** em amarelo.
5. Na época da declaração, use os totais e as listas para preencher o programa da Receita Federal.

## Minha experiência

- **Validar na entrada é melhor do que corrigir depois.** As regras de CPF com 11 dígitos, CNPJ com 14 e valores positivos impedem erros que só apareceriam na hora de declarar.
- **Uma aba de Apoio deixa a planilha fácil de manter.** Todas as listas e a tabela de regras ficam num lugar só. Para incluir um banco ou um tipo de despesa, basta editar ali.
- **O PROCV também serve para regras de negócio**, e não só para buscar dados. Ele diz se uma despesa é dedutível e por quê.
- **CPF precisa ser texto.** Guardado como número, o CPF perde os zeros à esquerda.
- **O Menu com pendências** transforma a planilha numa lista de tarefas: dá para ver na hora o que ainda falta resolver.

## Limitações

- As regras de dedução da aba Apoio são **resumidas**. Limites e valores mudam de um ano para outro, então sempre confira no programa oficial.
- A planilha **não calcula o imposto devido**. Ela organiza as informações para a declaração.
- A validação de CPF confere o tamanho e se são só números, mas **não os dígitos verificadores**.

## Estrutura do repositório

```
├── organizador_imposto_de_renda.xlsx   a planilha
├── images/                             prints de cada aba
└── README.md
```
