# Dashboard Excel com VBA

Projeto educacional de automação de relatórios e dashboards no Microsoft Excel. Reúne importação de dados, mapeamento de colunas, validações, tabelas dinâmicas, gráficos e filtros interativos em um arquivo com macros.

O projeto evolui os estudos de planilhas e dashboards para uma aplicação em VBA, com exemplos fictícios destinados à prática e à demonstração em portfólio.

**Status: em desenvolvimento, com funcionalidades implementadas e validação final em andamento.**

## O que o projeto oferece

| Recurso | Finalidade |
| --- | --- |
| Importação de arquivos | Ler bases Excel e, no gerador configurável, CSV. |
| Escolha de aba e cabeçalho | Identificar de onde os registros devem ser lidos. |
| Mapeamento de colunas | Relacionar as colunas da origem aos campos do dashboard de vendas. |
| Validação antes da transferência | Identificar campos ausentes e valores incompatíveis. |
| Backup da base central | Manter uma aba `Backup_Dados_centrais` no fluxo de vendas. |
| Dashboard de vendas | Apresentar total vendido, melhor vendedor, cidade de destaque e gráficos. |
| Gerador configurável | Escolher medida, operação, categorias, tipos de gráficos e filtros. |
| Segmentações de Cidade e Vendedor | Filtrar os cartões e os gráficos do gerador em conjunto. |
| Layout automatizado | Organizar cartões, gráficos, moldura e segmentações. |

## Requisitos

- Microsoft Excel para desktop no Windows, com suporte a VBA, tabelas dinâmicas e segmentações de dados.
- Arquivo principal salvo como **Pasta de Trabalho Habilitada para Macro do Excel (`.xlsm`)**.
- Macros habilitadas para executar as rotinas, após conferir a origem do arquivo.
- Uma base tabular com cabeçalhos e registros.

O uso do arquivo principal acontece pelo Excel. O VS Code e o Git servem para consultar, documentar e versionar os módulos exportados.

## Organização do repositório

Organização recomendada para a publicação:

| Caminho | Conteúdo |
| --- | --- |
| `Projeto_Dashboard_VBA.xlsm` | Arquivo principal com as macros incorporadas. |
| `modulos/` | Código VBA exportado, incluindo módulos `.bas` e outros componentes utilizados. |
| `exemplos/` | Base fictícia para reproduzir os testes. |
| `imagens/` | Capturas dos painéis para documentação, quando adicionadas. |
| `README.md` | Instruções de uso, configuração e validação. |
| `.gitignore` | Regras para ignorar arquivos temporários e locais. |

`Projeto_Dashboard_VBA.xlsm` é o nome sugerido para organizar a entrega. Se o arquivo principal tiver outro nome, abra o `.xlsm` disponibilizado na raiz do repositório.

## Permissões da pasta e das macros VBA

A pasta do projeto precisa permitir salvar o `.xlsm` e exportar os módulos. A autorização das macros é configurada no Excel. Confira as etapas abaixo antes do primeiro uso.

### 1. Preparar a pasta do projeto

1. Extraia os arquivos do ZIP para uma pasta local própria do projeto.
2. Use uma pasta em que seu usuário consiga criar e salvar arquivos, por exemplo `Documentos\dashboard-excel-vba`.
3. Abra o `.xlsm` extraído, em vez de abrir uma cópia diretamente de dentro do ZIP.
4. Se o arquivo principal abrir como somente leitura, salve uma cópia de trabalho nessa pasta.

O arquivo **de origem da importação** pode ser aberto somente para leitura; isso é diferente de conseguir salvar as alterações no arquivo principal do projeto.

### 2. Autorizar a pasta como Local Confiável no Excel

Se a origem e o conteúdo do projeto forem conhecidos, é possível autorizar sua pasta:

1. No Excel, acesse **Arquivo → Opções**.
2. Selecione **Central de Confiabilidade**.
3. Clique em **Configurações da Central de Confiabilidade**.
4. Abra **Locais Confiáveis**.
5. Clique em **Adicionar nova localização** ou **Adicionar novo local**.
6. Clique em **Procurar** e escolha somente a pasta do projeto.
7. Confirme em **OK** até fechar as janelas.
8. Feche e abra novamente o arquivo principal a partir dessa pasta.

Os arquivos dessa pasta passam a receber tratamento de confiança pelo Office. Por isso, selecione a pasta específica do projeto, em vez de autorizar toda a pasta Downloads ou todo o disco. Para desfazer a autorização, volte a Locais Confiáveis, selecione a pasta e clique em Remover.

Referência: [Locais confiáveis no Microsoft Office](https://support.microsoft.com/pt-br/office/security-privacy/add-remove-or-change-a-trusted-location-in-microsoft-office).

### 3. Se o arquivo baixado estiver bloqueado pelo Windows

Arquivos obtidos da Internet podem receber uma marca de origem e ter as macros bloqueadas. Para liberar um arquivo específico cuja origem e código você já conferiu:

1. Feche o arquivo no Excel.
2. No Explorador de Arquivos, clique com o botão direito no `.xlsm` e escolha **Propriedades**.
3. Na guia **Geral**, procure **Desbloquear**.
4. Se a opção aparecer, marque-a e clique em **Aplicar → OK**.
5. Abra novamente o arquivo no Excel.

A opção pode não aparecer. Autorizar uma pasta e desbloquear um arquivo são alternativas para cenários diferentes; não é necessário fazer todas as etapas se o arquivo já estiver autorizado. Em computadores gerenciados, as políticas da organização podem continuar impedindo a execução; nesse caso, solicite orientação ao responsável de TI.

Referência: [Bloqueio de macros de arquivos da Internet](https://learn.microsoft.com/pt-br/microsoft-365-apps/security/internet-macros-blocked).

### 4. Permissão para executar macros e acesso ao projeto VBA

Fora de um local confiável, quando o Excel apresentar o aviso de macros desabilitadas com a opção **Habilitar conteúdo**, use essa opção somente para o arquivo cuja origem e funcionalidade você conhece.

As opções ficam em **Arquivo → Opções → Central de Confiabilidade → Configurações da Central de Confiabilidade → Configurações de Macro**. A opção **Desabilitar macros VBA com notificação** permite avaliar arquivos caso a caso. O projeto não exige habilitar todas as macros globalmente.

Existe também a opção **Acesso confiável ao modelo de objeto do projeto VBA**, cujo nome pode variar ligeiramente conforme a versão. Ela permite que programas manipulem o próprio código VBA. As rotinas atuais do dashboard não fazem esse tipo de acesso programático, portanto essa opção não é requisito para executar o projeto ou importar manualmente seus módulos pelo editor.

Referência: [Configurações de macros e acesso ao projeto VBA](https://support.microsoft.com/pt-br/office/vba/enable-or-disable-macros-in-microsoft-365-files).

### 5. Conferir o funcionamento

Depois de autorizar o arquivo ou sua pasta:

1. Abra a cópia de trabalho `.xlsm`.
2. Pressione **Alt + F8** e confira se as macros do projeto aparecem.
3. Execute o fluxo desejado pelos botões da planilha.
4. Salve com **Ctrl + S**.

Se as macros já executam normalmente, não é necessário ampliar permissões. Se um botão continuar falhando, registre a mensagem e confira a macro atribuída a ele.

## Como começar

1. Baixe ou clone o repositório.
2. Abra o arquivo principal `.xlsm` no Excel para desktop.
3. Confira a origem do arquivo e siga a seção [Permissões da pasta e das macros VBA](#permissões-da-pasta-e-das-macros-vba), conforme o aviso apresentado pelo Excel.
4. Escolha um dos dois fluxos descritos abaixo.
5. Ao terminar, salve com **Ctrl + S**, mantendo a extensão `.xlsm`.

Os módulos já devem estar incorporados ao arquivo principal. A pasta `modulos/` permite estudar e acompanhar as alterações do código pelo Git. A importação manual desses módulos é necessária quando houver uma atualização ou reconstrução do projeto; nesse caso, substitua o componente correspondente para evitar nomes duplicados.

## Dois fluxos de trabalho

| Fluxo | Quando usar | Painel resultante |
| --- | --- | --- |
| Dashboard de vendas | Analisar uma base com os campos de vendas definidos pelo projeto. | `Dashboard_Dados` |
| Gerador configurável | Escolher os campos e a operação para analisar uma base tabular. | `Gerador_Painel` |

As bases e configurações desses fluxos são distintas. Importar pelo gerador atualiza `Gerador_Base`; isso não transfere automaticamente os registros para `Dados_centrais`.

### 1. Dashboard de vendas

Na aba **Botão_Macro**, execute os botões na sequência:

1. **Importar Base de Dados:** escolha o arquivo e a aba de origem.
2. **Preparar Base de Dados:** prepare os cabeçalhos e as opções de mapeamento.
3. Na aba **Mapeamento**, relacione os campos do projeto às colunas da base.
4. **Aplicar Mapeamento:** valide e transfira os registros para `Dados_centrais`.
5. **Executar Dashboard:** atualize o relatório e abra `Dashboard_Dados`.

A rotina principal desse fluxo é `Macro1`. O nome da macro e o nome da aba `Macro1` fazem parte de elementos diferentes do projeto.

#### Campos da base de vendas

| Campo | Conteúdo esperado |
| --- | --- |
| `Nome_Cliente` | Identificação do cliente fictício. |
| `Cidade` | Cidade da venda. |
| `TIPO CLIENTE` | Classificação do cliente. |
| `Data Venda` | Data válida da venda. |
| `Nome Produto` | Produto vendido. |
| `Tipo Transacao` | Forma de pagamento ou transação. |
| `Vendedor` | Responsável pela venda. |
| `Quantidade Vendida` | Quantidade numérica. |
| `Valor Unitário` | Valor numérico por unidade. |
| `Total Vendas` | Valor total numérico da venda. |

O mapeamento deve ser conferido quando a ordem ou os nomes das colunas mudarem. O teste de alteração da ordem das colunas foi realizado no desenvolvimento.

A transferência foi projetada para validar os registros antes de substituir a base central. O backup anterior desse fluxo permanece em uma única aba, `Backup_Dados_centrais`.

### 2. Gerador configurável

Abra a aba **Gerador_Inicio**.

Se ela ainda não existir em uma cópia que já contenha os módulos do gerador, pressione **Alt + F8**, selecione `GP_Instalar` e execute para preparar as abas iniciais.

#### Importar Excel ou CSV

1. Clique em **Importar Excel ou CSV**.
2. Escolha o arquivo.
3. Se a origem for Excel, escolha a aba que contém os registros.
4. Informe a **linha dos cabeçalhos**. Na base fictícia de vendas, use **1**.
5. A tabela deve começar na **coluna A** da aba escolhida.
6. Confira a mensagem de importação e a quantidade de registros.
7. Clique em **Configurar análise**.

O arquivo de origem pode ser aberto em modo somente leitura durante o processo de importação.

Também é possível clicar em **Usar Dados_centrais** para levar uma cópia da base central do projeto ao gerador.

#### Configuração de exemplo para vendas

Na aba **Gerador_Config**, use estas opções para reproduzir o painel de exemplo:

| Célula | Configuração | Valor |
| --- | --- | --- |
| `B6` | Operação | `Soma` |
| `B7` | Coluna numérica / medida | `Total Vendas` |
| `B8` | Categoria principal | `Vendedor` |
| `B9` | Tipo do gráfico 1 | `Barras` |
| `B10` | Categoria 2 | `Cidade` |
| `B11` | Tipo do gráfico 2 | `Colunas` |
| `B12` | Categoria 3 | `Nome Produto` |
| `B13` | Tipo do gráfico 3 | `Barras` |
| `B14` | Campo do filtro 1 | `(Nenhum)` |
| `B15` | Valor do filtro 1 | `(Todos)` |
| `B16` | Campo do filtro 2 | `(Nenhum)` |
| `B17` | Valor do filtro 2 | `(Todos)` |
| `B18` | Formato dos valores | `Moeda (R$)` |

Use as listas de seleção das células. Após importar outra base, confira novamente se os campos escolhidos existem nos novos cabeçalhos.

Para usar os filtros de configuração, escolha o campo, clique em **Atualizar opções dos filtros** e então selecione o valor. Esses filtros são combinados com as segmentações visuais.

Clique em **Gerar dashboard** para aplicar as escolhas. O resultado aparece em **Gerador_Painel**.

#### Operações e gráficos

- **Soma:** soma a coluna numérica escolhida.
- **Media:** calcula a média dos valores dos registros filtrados.
- **Contagem:** conta os registros filtrados.
- A categoria principal é obrigatória. As categorias 2 e 3 são opcionais na configuração; os cenários com menos gráficos ainda devem ser incluídos na validação final do layout e das segmentações.
- Cada gráfico apresenta até dez categorias com os maiores resultados. Os indicadores consideram todos os registros filtrados.
- A opção de pizza pode ser convertida em barras quando a análise envolve média, valores negativos ou condições que o gerador trata como inadequadas para pizza.

Soma e média exigem valores numéricos válidos nos registros considerados. Uma célula com aparência de moeda pode ainda conter texto: confira o tipo dos dados na origem.

## Segmentações de Cidade e Vendedor

No **Gerador_Painel**, as segmentações ficam na faixa à esquerda dos gráficos:

- **Cidade**, na parte superior.
- **Vendedor**, abaixo de Cidade, com a mesma largura e estilo.

A criação está integrada à geração do painel quando os campos correspondentes estão disponíveis. O reconhecimento inclui `Cidade`/`Municipio`/`Município` e `Vendedor`/`Representante`/`Responsavel`/`Responsável`.

Para usar:

1. Selecione uma cidade ou um vendedor.
2. Confira os cartões e os três gráficos.
3. Selecione também um item da outra segmentação para combinar os critérios.
4. Use a multisseleção nativa para escolher mais de um item.
5. Use o ícone de limpar filtro de cada segmentação para remover somente aquela seleção.

O botão **Limpar filtros** limpa as seleções previstas no fluxo do gerador e retorna a **Botão_Macro**.

A atualização automática das segmentações depende do evento do arquivo em **EstaPastaDeTrabalho**:

```vba
Private Sub Workbook_SheetPivotTableUpdate(ByVal Sh As Object, ByVal Target As PivotTable)
    GP_AoFiltrarPainel Target
End Sub
```

Ao atualizar os módulos manualmente, preserve esse evento e os outros eventos existentes. Deve haver apenas uma rotina com esse nome em EstaPastaDeTrabalho.

## Valores de referência para o teste

Resultados esperados para a base fictícia de **120 registros**, com operação **Soma**, medida **Total Vendas** e filtros de Gerador_Config em **(Todos)**:

| Seleção nas segmentações | Registros | Total exato | Exibição sem centavos |
| --- | ---: | ---: | ---: |
| Cidade e Vendedor limpos | 120 | R$ 570.234,00 | R$ 570.234 |
| Somente Ana | 21 | R$ 239.464,00 | R$ 239.464 |
| Somente Salvador | 25 | R$ 245.841,40 | R$ 245.841 |
| Ana e Salvador | 7 | R$ 88.074,00 | R$ 88.074 |

Os centavos permanecem nos cálculos. A formatação sem casas decimais arredonda apenas a apresentação.

### Roteiro de teste combinado

1. Limpe as duas segmentações: confira 120 registros e R$ 570.234.
2. Selecione Ana: confira 21 registros e R$ 239.464.
3. Mantendo Ana, selecione Salvador: confira 7 registros e R$ 88.074.
4. Limpe somente Cidade: Ana deve permanecer selecionada e o total deve voltar a R$ 239.464.
5. Limpe Vendedor: confira novamente 120 registros e R$ 570.234.
6. Repita o teste depois de fechar e reabrir o `.xlsm`.

Esses valores foram conferidos na base de exemplo por cálculo independente. O roteiro completo das duas segmentações após uma nova importação ainda deve ser confirmado no Excel na versão que será publicada.

## Layout e aparência

- O dashboard de vendas utiliza um tema escuro com cores próprias para os gráficos.
- O gerador configurável utiliza fundo cinza, gráficos de vendedores, cidades e produtos e uma moldura retangular.
- A moldura `GP_FundoPainel` serve de referência para distribuir os gráficos.
- As segmentações ocupam uma faixa lateral, com ajuste de altura quando necessário.
- O visual da segmentação utiliza o estilo personalizado já armazenado no arquivo.

A área dos gráficos e a formatação do gerador são reaplicadas pelas rotinas. Alterações manuais em elementos recriados devem ser incorporadas ao código para permanecer nas atualizações.

## Principais módulos

| Módulo / componente | Responsabilidade |
| --- | --- |
| `mod01_Principal` | Rotina `Macro1`, que coordena o dashboard de vendas. |
| `mod02_Dados` | Preparação dos dados desse fluxo. |
| `mod06_Relatorios` | Relatórios, tabelas dinâmicas e atualização do dashboard de vendas. |
| `ModImportacao` | Importação, mapeamento e transferência para a base central. |
| `modTemaDashboard` | Aparência do dashboard de vendas. |
| `modGeradorConfiguravel` | Importação do gerador, configuração, agregações e montagem do painel. |
| `modGP_Cidade` | Segmentação, seleção e aparência de Cidade. |
| `modGP_Vendedor` | Segmentação de Vendedor e integração dos filtros visuais. |
| `EstaPastaDeTrabalho` | Eventos do arquivo, incluindo a reação às segmentações. |

Outros componentes exportados podem complementar esses módulos. O arquivo `.xlsm` deve acompanhar o código correspondente à mesma versão.

## Problemas comuns

| Situação | O que conferir |
| --- | --- |
| “Escolha a coluna numérica e a categoria principal conforme a operação” | Em Gerador_Config, escolha a operação, a medida numérica para soma/média e a categoria principal antes de gerar. |
| Data de venda inválida | Confira a coluna mapeada e se as datas são válidas e foram reconhecidas corretamente. |
| Coluna sem cabeçalho | Verifique a linha informada e os cabeçalhos de todas as colunas do intervalo importado. |
| Cabeçalho não encontrado após nova importação | Selecione novamente os campos da análise ou refaça o mapeamento, conforme o fluxo. |
| O VBA para ao procurar uma tabela ainda inexistente | Em Ferramentas > Opções > Geral, use Interromper em erros não tratados. Rotinas com On Error Resume Next podem prever a ausência de um objeto. Se houver outra mensagem, identifique a linha exata antes de alterar o código. |
| A segmentação aparece, mas o painel não muda ao selecionar | Confira o evento de EstaPastaDeTrabalho e se os módulos de Cidade, Vendedor e gerador pertencem à mesma versão. |
| Rótulos continuam com centavos | Confira o bloco de formato e se outra linha posterior sobrescreve o ajuste. No formato local português, `"R$" #.##0` exibe reais sem centavos. |
| “Nome ambíguo” ou declaração duplicada | Confira se uma atualização criou duas rotinas ou módulos equivalentes. Exporte uma cópia antes de substituir componentes. |

Para diagnosticar um erro persistente, registre a mensagem completa e a linha destacada pelo depurador.

## Estado de validação

| Área | Situação registrada no desenvolvimento |
| --- | --- |
| Importação e transferência da base fictícia de vendas | Confirmadas em testes manuais. |
| Mapeamento com mudança de ordem de colunas | Confirmado em teste manual. |
| Manutenção de uma única aba de backup central | Confirmada após duas execuções. |
| Dashboard de vendas e seleção de Ana | Confirmados visualmente e pelos valores. |
| Preservação e ajustes do visual | Conferidos em etapas por imagens do Excel. |
| Segmentação de Cidade no gerador | Criação visual confirmada. |
| Segmentação de Vendedor e combinação com Cidade | Código integrado e totais de referência conferidos; teste completo no Excel pendente de confirmação. |
| Nova importação seguida de configuração e geração do painel | Validação final em andamento. |
| Cancelamento, bases inválidas, seleção múltipla e reabertura | Incluir na rodada final de testes da versão publicada. |

O projeto é disponibilizado como versão em desenvolvimento. Os testes de cálculo e a revisão do código realizados fora do Excel não substituem a execução das macros no aplicativo.

## Versionamento

Salve o `.xlsm` e exporte os módulos atualizados antes de registrar uma versão no Git. O arquivo Excel é binário; os módulos exportados permitem revisar as mudanças do código em texto.

No editor VBA, abra cada módulo padrão e use **Arquivo > Exportar arquivo** para salvá-lo em `modulos/`. Se houver formulários com arquivos auxiliares, mantenha os componentes associados juntos. Os eventos de EstaPastaDeTrabalho também fazem parte da versão do projeto.

Arquivos temporários do Excel, como os iniciados por `~$`, devem ficar fora dos commits. A pasta de exemplos deve acompanhar a base fictícia utilizada nos testes.

## Próximos passos

- Concluir o teste de Cidade e Vendedor em conjunto após uma nova importação.
- Confirmar limpar filtros e atualizar sem perder a seleção restante.
- Validar cancelamento, dados inválidos e configurações com categorias opcionais.
- Confirmar o comportamento ao fechar e reabrir o arquivo.
- Acrescentar imagens dos dois dashboards ao repositório.
- Registrar uma versão estável após a rodada final de validação.
