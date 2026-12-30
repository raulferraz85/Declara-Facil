# Declara Fácil

Ferramenta em Excel que reúne em um só lugar as informações necessárias para a declaração do imposto de renda. Ela tem menu de navegação, validação automática dos dados, links rápidos e uma tela que mostra o que ainda falta preencher.

![Tela de resumo do Declara Fácil](images/resumo.png)

Projeto do desafio de Excel da [DIO](https://www.dio.me/), inspirado no Lion App apresentado nas aulas.

> A ferramenta organiza e soma informações. Ela não calcula o imposto nem substitui o programa da Receita Federal. Todos os dados do exemplo são fictícios.

## Arquivos

| Arquivo | Para que serve |
|---|---|
| [declara-facil-exemplo.xlsx](declara-facil-exemplo.xlsx) | Versão preenchida com dados fictícios, para ver a ferramenta funcionando |
| [declara-facil-em-branco.xlsx](declara-facil-em-branco.xlsx) | Versão limpa, para usar |
| [comprovantes/](comprovantes) | Pasta onde ficam os PDFs que a planilha abre |
| [images/](images) | Capturas das telas |
| [extras/alinhar-icone.bas](extras/alinhar-icone.bas) | Macro de apoio da aula, usada só durante a montagem |

## Como usar

1. Baixe o repositório em **Code > Download ZIP** e extraia. Assim a planilha e a pasta `comprovantes` continuam juntas.
2. Abra `declara-facil-em-branco.xlsx`. Se aparecer o Modo de Exibição Protegido, clique em **Habilitar Edição**.
3. Comece pela tela **Titular** e confira o ano-calendário, porque as datas aceitas dependem dele.
4. Preencha **Informes**, **Entradas** e **Bens**. Os campos com fundo branco são seus; os de fundo cinza são calculados.
5. Volte ao **Resumo** e veja o que ainda falta.

## As telas

### Resumo

Mostra o total de entradas, o imposto retido, o saldo bancário e o valor dos bens no fim do ano. O quadro **O que falta** conta campos vazios, linhas com erro, meses sem entrada e comprovantes ausentes. Cada item leva à tela correspondente.

Os links rápidos abrem o Meu Imposto de Renda, o e-CAC, o Registrato e o portal gov.br.

### Titular

![Tela com os dados do titular](images/titular.png)

### Informes

Uma linha por conta ou aplicação, com o saldo no fim dos dois anos e os rendimentos. O link **Abrir** mostra o arquivo salvo na pasta `comprovantes`.

![Tela de informes bancários](images/informes.png)

### Entradas

Holerites, trabalhos autônomos, aluguéis e outros recebimentos, com espaço para 100 lançamentos.

![Tela de entradas do ano](images/entradas.png)

### Bens

![Tela de bens e direitos](images/bens.png)

### Listas

Alimenta as listas suspensas. Para incluir um banco ou uma categoria, basta escrever na primeira célula vazia da coluna.

![Tela de listas de apoio](images/listas.png)

## Validações

| Campo | O que é aceito |
|---|---|
| CPF | Só números, com os dois dígitos verificadores corretos |
| Datas das entradas | Apenas dentro do ano-calendário informado |
| Banco, categoria, tipo, UF e Sim/Não | Apenas itens da lista |
| CEP, celular e título de eleitor | Só números, no tamanho esperado |
| E-mail | Precisa ter `@`, domínio com ponto e nenhum espaço |
| Valor bruto | Maior que zero |
| IR retido | Entre zero e o valor bruto da mesma linha |

Colar um valor pode passar por cima da validação do Excel. Por isso cada linha também tem uma coluna **Situação**:

| Situação | Significado |
|---|---|
| OK | Tudo preenchido |
| Completar | Falta algum campo |
| Conferir | Há um valor inválido |
| Sem anexo | Falta o nome do comprovante |

## Como funciona por dentro

**CPF.** Os dígitos verificadores são recalculados com `SOMARPRODUTO`, `EXT.TEXTO` e `MOD`. Cada número é multiplicado pelo seu peso, e o resto da divisão por 11 define o dígito. Este é o cálculo do primeiro:

```excel
=MOD(MOD(SOMARPRODUTO(EXT.TEXTO(TEXTO(C8;REPT(0;11));LIN($1:$9);1)*(11-LIN($1:$9)))*10;11);10)
```

**Entradas por mês.** `SOMASES` soma os valores entre o primeiro dia de um mês e o primeiro dia do mês seguinte:

```excel
=SOMASES(Entradas!$E$6:$E$105;Entradas!$B$6:$B$105;">="&DATA(ano_calendario;1;1);Entradas!$B$6:$B$105;"<"&DATA(ano_calendario;2;1))
```

**Comprovantes.** `HIPERLINK` junta o nome da pasta com o nome do arquivo:

```excel
=SE(G6="";"";HIPERLINK("comprovantes\"&G6;"Abrir"))
```

**Listas que crescem.** Os intervalos nomeados terminam no último item preenchido, então um banco novo aparece na lista sem mexer na validação:

```excel
=Listas!$B$6:ÍNDICE(Listas!$B$6:$B$60;MÁXIMO(1;CONT.VALORES(Listas!$B$6:$B$60)))
```

Os nomes criados são `ano_calendario`, `lista_bancos`, `lista_uf`, `lista_contas`, `lista_categorias`, `lista_bens` e `lista_simnao`.

## O que mudou em relação ao projeto da aula

- Telas novas de **Resumo**, **Bens** e **Listas**.
- Menu fixo no topo, que continua visível ao rolar a página.
- Informes em tabela, com 20 linhas em vez de três blocos.
- Entradas com fonte pagadora e imposto retido.
- Coluna de situação por linha e quadro geral de pendências.
- Nome, identidade visual e lista de bancos revista, que o usuário pode completar.

## Sobre a macro

A planilha é `.xlsx`, sem macros, e por isso abre sem o aviso de conteúdo bloqueado. O script `alinhar-icone.bas` veio das aulas e serve para posicionar um ícone em um ponto exato durante a montagem. Aqui os botões do menu já estão posicionados, e o arquivo ficou como material de estudo.

## Privacidade

A versão preenchida guarda CPF, renda e patrimônio. Não publique a sua cópia nem os seus comprovantes. O `.gitignore` deste repositório ignora tudo o que for colocado em `comprovantes`, exceto o PDF de exemplo.

## Para editar a planilha

As telas são protegidas sem senha: use **Revisão > Desproteger Planilha**. As guias ficam ocultas e voltam em **Arquivo > Opções > Avançado > Mostrar guias de planilha**.
