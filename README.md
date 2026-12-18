# Agregador IRPF no Excel

Planilha em Excel para **organizar e reunir as informações da declaração de Imposto de Renda Pessoa Física (IRPF)**: rendimentos, despesas dedutíveis, dependentes, bens, dívidas e comprovantes. Ela tem menu de navegação, validação automática dos dados, listas suspensas, checklist de documentos e links rápidos.

> Projeto feito para o desafio **"Agregador de dados para declaração de imposto de renda"** da [DIO](https://www.dio.me/).

![Menu principal](images/01_menu.png)

---

## Sumário

- [Objetivo](#objetivo)
- [Estrutura da planilha](#estrutura-da-planilha)
- [Recursos do Excel utilizados](#recursos-do-excel-utilizados)
- [Validações implementadas](#validações-implementadas)
- [Como usar](#como-usar)
- [Capturas de tela](#capturas-de-tela)
- [Aprendizados e dificuldades](#aprendizados-e-dificuldades)
- [Próximos passos](#próximos-passos)
- [Aviso](#aviso)

---

## Objetivo

Na época da declaração, o difícil é **juntar tudo**: informes de várias fontes pagadoras, recibos médicos, mensalidades, saldos bancários, documentos dos dependentes. Este agregador reúne essas informações em um só lugar e no mesmo formato das fichas do programa da Receita Federal, com:

- **Entrada de dados controlada**: listas suspensas, datas e valores validados;
- **Navegação simples**: um menu com links para todas as abas e um link de volta em cada aba;
- **Conferência automática**: status por linha, alertas e um resumo com totais e pendências;
- **Links rápidos**: para os serviços da Receita e para cada comprovante salvo no computador ou na nuvem.

## Estrutura da planilha

Arquivo: [`Agregador_IRPF.xlsx`](Agregador_IRPF.xlsx)

| Aba | Conteúdo | Destaques |
|---|---|---|
| **Menu** | Página inicial | Ano-calendário (parâmetro global), botões de navegação, painel rápido, links úteis, legenda e passo a passo |
| **Contribuinte** | Dados cadastrais do titular | Validação dos dígitos do CPF, CEP, e-mail, UF em lista |
| **Dependentes** | Até 30 dependentes | CPF validado, idade em 31/12 calculada, alerta de idade acima do limite do tipo de dependência |
| **Rendimentos** | Informes de rendimentos | Classificação automática (Tributável / Exclusivo / Isento), IR retido, previdência oficial, link do comprovante |
| **Despesas** | Pagamentos dedutíveis | Saúde, educação, PGBL, pensão, carnê do INSS; desconta reembolsos; exige CPF/CNPJ para saúde e educação |
| **Bens** | Bens e direitos | Grupos da ficha oficial (01 a 08 e 99), situação em 31/12 dos dois anos, variação |
| **Dividas** | Dívidas e ônus reais | Saldos nos dois anos e valor pago no ano |
| **Documentos** | Checklist de comprovantes | 15 documentos comuns já listados, status com cores (Pendente / Recebido / Conferido / Não se aplica) |
| **Resumo** | Consolidação | Totais por tipo de rendimento, deduções estimadas com limites legais, patrimônio líquido, controle de qualidade e gráfico |
| **Listas** | Apoio | Itens das listas suspensas, lista dinâmica de beneficiários e parâmetros legais (limites de educação, dependente e PGBL) |

**Legenda de cores**

| Cor | Significado |
|---|---|
| 🟨 Amarelo | Célula para preencher |
| ⬜ Cinza | Fórmula automática (não digitar) |
| 🟩 Verde | Verificação OK / CPF válido |
| 🟥 Vermelho | Dado incompleto, inválido ou inconsistente |
| 🟧 Laranja | Ponto de atenção (documento pendente, gasto acima do limite) |

A **linha 5** de cada aba traz um **exemplo fictício** que mostra o formato esperado. Substitua ou apague.

## Recursos do Excel utilizados

- **Validação de dados**: listas (`Dados > Validação de Dados > Lista`) ligadas a **intervalos nomeados**, números decimais ≥ 0, datas dentro do ano-calendário e fórmulas personalizadas (tamanho do CPF/CNPJ);
- **Intervalos nomeados** (`Fórmulas > Gerenciador de Nomes`): `AnoCalendario`, `DataIni`, `DataFim`, `LimiteEducacao`, `DeducaoDependente`, `LimitePGBL`, `lst_TipoRend`, `lst_Benef`…;
- **Lista suspensa dinâmica**: a lista de beneficiários junta "Titular" com os nomes cadastrados em *Dependentes*;
- **Hiperlinks**: `HYPERLINK("#Aba!A1"; …)` para navegar entre abas e `HYPERLINK(célula; "Abrir")` para abrir comprovantes;
- **Fórmulas**: `SOMASES` (`SUMIFS`), `ÍNDICE`/`CORRESP` (`INDEX`/`MATCH`), `SOMARPRODUTO`, `DATADIF`, `SEERRO`, `MÍNIMO`, `CONT.SE`;
- **Formatação condicional**: status, CPF válido ou inválido, documentos por cor, barra de dados no percentual conferido;
- **Painéis congelados, filtros automáticos, comentários de célula e gráfico** no Resumo.

## Validações implementadas

| Onde | Regra |
|---|---|
| Ano-calendário (Menu) | Número inteiro entre 2015 e 2050 |
| Datas de rendimentos e despesas | Entre 01/01 e 31/12 do ano-calendário escolhido |
| Valores (R$) | Decimal maior ou igual a zero |
| CPF | 11 dígitos na entrada. Os **dígitos verificadores** são conferidos por fórmula (algoritmo módulo 11 com `SOMARPRODUTO`) e CPFs com todos os dígitos iguais são rejeitados |
| CPF/CNPJ de fontes, prestadores e instituições | 11 ou 14 dígitos, somente números |
| CEP | 8 dígitos |
| Rendimentos | Status "Incompleto" se faltar campo obrigatório, "IR maior que bruto" se o imposto retido passar do valor bruto |
| Despesas | Status "Falta CPF/CNPJ" para saúde e educação, "Reembolso > pago" |
| Dependentes | "Idade acima do limite" para filho até 21 anos ou universitário até 24 anos |
| Educação (Resumo) | Gasto por beneficiário comparado ao limite anual e destacado quando passa dele |

Exemplo da fórmula que valida o CPF (em inglês, como o Excel a guarda):

```excel
=IF(B5="","",IFERROR(IF(AND(LEN(B5)=11, B5<>REPT(LEFT(B5,1),11),
  MOD(MOD(SUMPRODUCT(--MID(B5,{1,2,3,4,5,6,7,8,9},1),{10,9,8,7,6,5,4,3,2})*10,11),10)=--MID(B5,10,1),
  MOD(MOD(SUMPRODUCT(--MID(B5,{1,2,3,4,5,6,7,8,9,10},1),{11,10,9,8,7,6,5,4,3,2})*10,11),10)=--MID(B5,11,1)),
  "Válido","Inválido"),"Inválido"))
```

## Como usar

1. Baixe o arquivo [`Agregador_IRPF.xlsx`](Agregador_IRPF.xlsx) e abra no Excel (2010 ou mais recente).
2. No **Menu**, informe o **ano-calendário** (exemplo: 2026 para a declaração entregue em 2027).
3. Preencha **Contribuinte** e **Dependentes**.
4. Lance cada informe em **Rendimentos** e cada pagamento em **Despesas**, escolhendo tipo, categoria e beneficiário nas listas.
5. Atualize **Bens** e **Dívidas** com os saldos em 31/12.
6. Cole o caminho ou a URL de cada comprovante na coluna **Link** e use **Abrir** para acessá-lo.
7. Marque o status no **Checklist de documentos** e confira o **Resumo**: a meta é zero pendências e 100% dos documentos conferidos.

## Capturas de tela

| Rendimentos | Despesas |
|---|---|
| ![Rendimentos](images/02_rendimentos.png) | ![Despesas](images/03_despesas.png) |

| Dependentes | Checklist de documentos |
|---|---|
| ![Dependentes](images/04_dependentes.png) | ![Documentos](images/05_documentos.png) |

**Resumo consolidado**

![Resumo](images/06_resumo.png)

## Aprendizados e dificuldades

- **Planejar antes de construir**: desenhar as abas a partir das fichas do programa da Receita deixou o resumo direto, porque cada total corresponde a uma ficha.
- **Intervalos nomeados** deixam as validações e fórmulas legíveis (`=MIN(G6;LimiteEducacao)` em vez de `=MIN(G6;Listas!$P$7)`). Também centralizam parâmetros que mudam com a legislação.
- **Separar entrada de cálculo** (cores amarela e cinza) evita que o usuário apague fórmulas sem querer.
- **CPF como texto**: com o formato de número, o Excel corta zeros à esquerda. Por isso as colunas de CPF e CNPJ usam formato texto.
- **Lista suspensa dinâmica** de beneficiários: exigiu uma coluna auxiliar na aba *Listas*, já que a validação aceita só um intervalo.
- **Validação por fórmula** (dígitos do CPF) não cabe direto na Validação de Dados. A solução foi validar o tamanho na entrada e conferir os dígitos numa coluna de verificação com formatação condicional.

## Próximos passos

- Converter os intervalos em **Tabelas do Excel** (`Ctrl + T`) para expandir automaticamente;
- Adicionar **simulação do imposto** (modelo simplificado × completo) com a tabela progressiva do ano;
- Criar **macros (VBA)** para gerar um relatório em PDF por ficha;
- Proteger as colunas de fórmulas com **Proteger Planilha**.

## Aviso

- Esta ferramenta **organiza** informações. Ela **não substitui** o programa oficial da Receita Federal nem a orientação de um contador. As deduções são **estimativas** para conferência.
- Os limites legais (educação R$ 3.561,50 por pessoa, R$ 2.275,08 por dependente, PGBL até 12% dos rendimentos tributáveis) estão na aba **Listas** com a fonte. **Confira se houve atualização** no ano da sua declaração.
- Todos os dados de exemplo são **fictícios**. **Não publique a planilha preenchida com seus dados reais.**

---

Feito como parte da formação da [DIO](https://www.dio.me/).
