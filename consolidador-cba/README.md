# Consolidador CBA

App para Windows que faz o mesmo que a consulta do Power Query da pasta `DadosCBA`:
lê a aba **Data** de todos os `.xlsx`/`.xlsm` de uma pasta (com subpastas), transforma
cada característica (`Internal char no.`) em uma coluna e junta tudo em uma tabela,
uma linha por item de ordem de venda.

Lê também as **listas BoQ** (`Sales BoQ List .xlsm`), que já vêm organizadas, um item por linha: aba **Listas BoQ**
na barra lateral. Os dois são totalmente separados: cada um tem a sua planilha, a sua lista de colunas e as suas
escolhas de gráfico (veja "SAP e listas BoQ separados" abaixo).

Mesmo formato do `mqtt-panel` e do `FatorImportacao`: um executável só, baixado de `dist/`,
sem instalador e sem privilégio de administrador.

## Instalar pelo cmd

No **Prompt de Comando** (cmd, não PowerShell), cole e dê Enter:

```bat
mkdir "%LOCALAPPDATA%\Programs\ConsolidadorCBA" 2>nul & cd /d "%LOCALAPPDATA%\Programs\ConsolidadorCBA" && (taskkill /im ConsolidadorCBA.exe /f >nul 2>&1 & ping -n 3 127.0.0.1 >nul & del /f /q ConsolidadorCBA.antigo.exe ConsolidadorCBA.novo.exe >nul 2>&1 & curl -fL -o ConsolidadorCBA.novo.exe https://github.com/GabrielHG77/service-desk-fullstack/raw/refs/heads/claude/understand-query-code-yv85xs/consolidador-cba/dist/ConsolidadorCBA.exe && (move /y ConsolidadorCBA.novo.exe ConsolidadorCBA.exe >nul 2>&1 || (ren ConsolidadorCBA.exe ConsolidadorCBA.antigo.exe && move /y ConsolidadorCBA.novo.exe ConsolidadorCBA.exe >nul)) && ConsolidadorCBA.exe --instalar && echo Pronto: Consolidador CBA instalado.)
```

O comando fecha o app se ele estiver aberto, baixa a versão nova para `ConsolidadorCBA.novo.exe` e só então
troca pelo `ConsolidadorCBA.exe` (se o Windows ainda segurar o antigo, ele é renomeado para
`ConsolidadorCBA.antigo.exe`, que o app apaga quando abrir). O `--instalar` cria os atalhos no menu Iniciar e na
Área de Trabalho, registra o app em **Configurações > Aplicativos instalados** e abre o app. Só para o seu
usuário, sem administrador. Para atualizar, rode o mesmo comando. A versão aparece no pé da barra lateral.

### Atualização automática (desde a 1.8)

O app se atualiza sozinho **na pasta onde ele está**, seja qual for: ao abrir (e a cada 6 horas aberto) ele lê
`dist/version.txt` deste branch, e se houver versão nova baixa o `.exe` ao lado dele como
`ConsolidadorCBA.atualizacao.exe`, confere o SHA-256 publicado e mostra **A versão X foi baixada · Reiniciar agora**.
Reiniciando, o programa troca de lugar com a versão nova e abre de novo; sem reiniciar, a troca acontece na próxima
vez que ele abrir. Depois, um aviso diz de qual versão para qual foi. Desliga em **Ajustes > Atualização**.

Antes da 1.8 o comando acima atualizava só a cópia que o Windows conhecia (a da instalação); uma cópia aberta de outra
pasta ficava na versão antiga. Para trazer todas as cópias para a versão atual uma vez, sem procurar pasta: deixe o
app aberto, abra o **cmd** (Win+R, `cmd`, Enter), cole e dê Enter:

```bat
cd /d "%TEMP%" & del /f /q ConsolidadorCBA.novo.exe cba-copias.txt >nul 2>&1 & curl -fL -o ConsolidadorCBA.novo.exe https://github.com/GabrielHG77/service-desk-fullstack/raw/refs/heads/claude/understand-query-code-yv85xs/consolidador-cba/dist/ConsolidadorCBA.exe && ((for /f "tokens=2 delims==" %a in ('wmic process where "name='ConsolidadorCBA.exe'" get ExecutablePath /value 2^>nul') do @for /f "delims=" %b in ("%a") do @echo %b) >> cba-copias.txt & (dir /s /b /a-d "%USERPROFILE%\ConsolidadorCBA*.exe" 2>nul | findstr /v /i /c:"antigo.exe" /c:"novo.exe" /c:"atualizacao.exe") >> cba-copias.txt & taskkill /f /im ConsolidadorCBA* >nul 2>&1 & ping -n 3 127.0.0.1 >nul & echo. & (for /f "usebackq delims=" %i in ("cba-copias.txt") do @(copy /y ConsolidadorCBA.novo.exe "%i" >nul 2>&1 || (del /f /q "%~dpiConsolidadorCBA.antigo.exe" >nul 2>&1 & ren "%i" ConsolidadorCBA.antigo.exe >nul 2>&1 & copy /y ConsolidadorCBA.novo.exe "%i" >nul 2>&1)) && echo Atualizado: %i || echo NAO atualizou: %i) & (findstr . cba-copias.txt >nul || echo Nenhuma copia encontrada.) & echo. & echo Pronto. Abra o Consolidador de novo: no pe da barra lateral deve aparecer 1.8.0.)
```

O comando baixa o `.exe` para a pasta temporária, anota a cópia que está aberta (pelo `wmic`, onde existir) e as da
pasta do usuário (OneDrive e a instalada incluídas), fecha o app, troca cada uma e lista o que trocou. Só cmd e curl:
em computador da empresa o PowerShell costuma estar bloqueado. Daí em diante elas se atualizam sozinhas.

O `--instalar` instala o app na pasta onde o `.exe` está. Para outra pasta, por exemplo junto do `mqtt-panel`,
troque o caminho do `cd`:

```bat
cd /d "C:\Users\<você>\OneDrive - Interroll Management SA\Desktop\MQTT" && (taskkill /im ConsolidadorCBA.exe /f >nul 2>&1 & ping -n 3 127.0.0.1 >nul & del /f /q ConsolidadorCBA.antigo.exe ConsolidadorCBA.novo.exe >nul 2>&1 & curl -fL -o ConsolidadorCBA.novo.exe https://github.com/GabrielHG77/service-desk-fullstack/raw/refs/heads/claude/understand-query-code-yv85xs/consolidador-cba/dist/ConsolidadorCBA.exe && (move /y ConsolidadorCBA.novo.exe ConsolidadorCBA.exe >nul 2>&1 || (ren ConsolidadorCBA.exe ConsolidadorCBA.antigo.exe && move /y ConsolidadorCBA.novo.exe ConsolidadorCBA.exe >nul)) && ConsolidadorCBA.exe --instalar && echo Pronto: Consolidador CBA instalado.)
```

O app não grava nada ao lado do `.exe` (os ajustes ficam em `%APPDATA%\ConsolidadorCBA`), então pode morar
numa pasta do OneDrive sem ficar sincronizando a cada uso.

Para desinstalar: **Configurações > Aplicativos instalados > Consolidador CBA > Desinstalar**, ou no cmd,
`ConsolidadorCBA.exe --desinstalar` na pasta onde ele está. Saem os atalhos, o registro, os ajustes e o
`ConsolidadorCBA.exe`; a pasta e os outros arquivos dela ficam.

## Como usar

1. Baixe `dist/ConsolidadorCBA.exe` (no GitHub, abra o arquivo e clique em **Download raw file**),
   ponha numa pasta qualquer, por exemplo `C:\Users\<você>\Apps\ConsolidadorCBA`, e dê dois cliques.
   Para achar fácil depois, clique com o botão direito no ícone da barra de tarefas e em **Fixar na barra de tarefas**.
2. Clique em **Escolher pasta…** e selecione `Y:\...\Dashboard\2026\DadosCBA`.
   Da próxima vez o app já abre nessa pasta.
3. Clique em **Escolher planilha…**, depois em **Gravar N novos** (veja "A planilha consolidada" abaixo).
   Uma cópia avulsa em Excel ou CSV fica no menu **⋯**.

Na faixa preta de cima, **Arquivos do SAP | Listas BoQ** troca o tipo de arquivo. Cada um tem a sua pasta,
que o app lembra, e a sua planilha (veja "Uma planilha para cada aba" abaixo). Na mesma faixa ficam o **Painel** (os gráficos do
Power BI com a planilha de hoje), a versão e os Ajustes.

Em cima da tabela, **Filtrar** funciona como o filtro do Excel: escolha a coluna, busque entre os valores dela e marque
os que ficam (com quantas linhas cada um tem). Dá para filtrar várias colunas; cada filtro vira uma etiqueta ao lado
do botão, que abre de novo com um clique ou sai no ×.

Ao lado do Filtrar, **Ver no gráfico** lista os arquivos da tabela (com busca e quantas linhas cada um tem) e abre o
**Painel** só com os que ficarem marcados. Começa marcado com os arquivos das linhas selecionadas na tabela; sem
seleção, com os das linhas filtradas; sem filtro, com os marcados na barra lateral. No Painel, o filtro **Arquivo
Origem** mostra os escolhidos e tem **Todos os arquivos da aba** para voltar. Como o Painel lê a planilha, um arquivo
que ainda não foi gravado só aparece depois de Gravar (o subtítulo avisa).

O app fica de olho na pasta aberta: a cada 20 segundos, e sempre que a janela volta para a frente, ele confere se
algum arquivo foi alterado, entrou ou saiu. Se sim, relê só os que mudaram, atualiza a tabela e os "Novos para gravar"
e avisa embaixo ("A pasta mudou…"). Ele não grava sozinho: o Gravar continua sendo seu. O arquivo temporário que o
Excel cria enquanto um arquivo está aberto (`~$…`) não conta.

**Selecionar** na tabela, como no Excel: clique numa célula, arraste, Shift+clique (até a célula) ou Ctrl+clique (soma
ou tira). Ctrl+C copia as células selecionadas para colar no Excel.

**Excluir** (botão direito na seleção): os valores das células selecionadas, as linhas (os itens) ou as colunas, de uma
vez; Delete exclui os valores das células selecionadas. Com Filtrar ou a busca ativos, o botão **Excluir as N linhas
filtradas** aparece ao lado do Filtrar (e no botão direito). No cabeçalho, botão direito exclui a coluna. Sai dos
arquivos de origem e da planilha da aba:

- Arquivos do SAP: cada característica é uma linha da aba Data, então a célula apaga a linha daquela característica do
  item, a linha apaga todas as linhas do item, e a coluna apaga a característica de todos os itens. Created On, SOrg.,
  Material e Order Quantity, quando são colunas da aba, ficam em branco (ou a coluna sai).
- Listas BoQ: na aba que o app lê, a linha apaga as linhas da posição (SAP POS Number), a célula deixa em branco a
  coluna da lista de onde o valor vem, e a coluna sai da aba.
- Na planilha: a linha do item sai, a célula fica em branco, a coluna sai. A coluna excluída também sai da lista de
  colunas do processo (Ajustes).
- O item que está em mais de um arquivo (as revisões de uma lista) sai de todos, senão voltaria na próxima leitura.
- Sales Doc., Item e Arquivo Origem não se excluem sozinhas (dizem de qual item é a linha); nas listas, Created On
  também não (vem da Order Date, no alto da aba).
- O app pergunta antes, dizendo os arquivos que mudam, e guarda uma cópia de cada um em
  `%APPDATA%\ConsolidadorCBA\copias\<data e hora>`. Um arquivo aberto no Excel não é mudado: feche e exclua de novo.

**Exportar PDF**: no menu ⋯, a tabela como está na tela (arquivos marcados, Todas/Novas/Já gravadas, Filtrar, busca
e ordem), em paisagem, com as colunas que não cabem continuando na página seguinte (repetindo Sales Doc. e Item). No
Painel e no Conferir sem gravar, o botão **Exportar PDF** salva os gráficos como estão na tela, com os números de cima
e os filtros; o do Conferir traz também, numa segunda página, o que muda em cada gráfico. O PDF é feito com a jsPDF
(MIT, `LICENSE-jspdf.txt`), que vai dentro do programa.

Atalhos: F5 atualiza, Ctrl+S grava na planilha, Ctrl+F busca, Ctrl+E exporta uma cópia, Ctrl+, abre os Ajustes.

Claro ou escuro: **Ajustes > Aparência > Tema**. Automático segue o tema do Windows; Claro e Escuro valem sempre.

Na primeira vez, o Windows pode mostrar "O Windows protegeu o computador", porque o programa
não é assinado. Clique em **Mais informações** e depois em **Executar assim mesmo**.

## A planilha consolidada

Mesma lógica do `ConsolidadoPath.xlsx` do Fator de Importação:

- **Escolher planilha…** (barra lateral ou botão amarelo) define onde o consolidado fica: uma planilha que já existe
  ou um nome novo. O app lembra.
- O botão amarelo mostra **Gravar N novos**: entram os itens (Sales Doc. + Item) que ainda não estão na planilha. Item
  já gravado não duplica, e o que já tem valor nele não muda; mas se ele tem em branco uma coluna da lista que os
  arquivos têm (por exemplo uma coluna que você acabou de pôr na lista, ou as que entraram ao organizar uma planilha
  que não era do app), Gravar preenche essas células. Então o botão diz **Completar N itens** (ou **Gravar N novos e
  completar M**). Com tudo gravado, **Planilha em dia**. Se o mesmo item está em mais de uma linha da planilha (as
  consultas do Power Query às vezes fazem isso), todas as linhas dele recebem os valores; e se um item veio em mais
  de uma linha dos arquivos, cada coluna fica com o valor que alguma delas tem.
- Antes de gravar, para conferir: o filtro **Todas / Novas / Já gravadas** em cima da tabela, o card
  **Novos para gravar** e o **+N** ao lado de cada arquivo.
- O app grava na própria planilha que você escolheu. Antes de cada gravação ela é copiada para `<nome>.bak.xlsx`,
  para voltar atrás se algo der errado. Para gravar direto, sem criar nenhum outro arquivo, desligue
  **Ajustes > Gravação na planilha > Guardar uma cópia .bak antes de gravar**.
- O app escreve só na aba **Consolidado**. Outras abas (dashboard, tabelas dinâmicas) e colunas escritas à mão
  ficam como estão. Coluna nova da lista entra no fim.
- **Regravar este arquivo na planilha…** (com um arquivo selecionado; com vários, ou com todos, **Regravar todos os
  arquivos na planilha…**) troca os valores dos itens que já estão na planilha pelos de agora, depois de confirmar.
  Serve também para preencher, nos itens já gravados, uma coluna que você acabou de pôr na lista.
- Uma característica só existe nos itens daquele tipo de produto: as AT_MCP2_ da lista padrão são dos
  transportadores (materiais AT-RM…); rolos (RD-…) e motores (MC-…) têm outras, como RD_RL_LEN_M ou RD_TU_MAT. Num
  item que não é transportador, essas colunas ficam em branco porque o SAP não tem o valor.
- Com a planilha aberta no Excel, o Windows não deixa gravar: o app avisa para fechar.
- A planilha e a cópia `.bak` são ignoradas se estiverem dentro da pasta DadosCBA.
- Se a aba é a saída de uma **consulta do Power Query** (Dados > Obter Dados, carregada numa tabela), o card avisa.
  O app e a consulta escreveriam um por cima do outro, então, ao gravar ou organizar (depois de confirmar), o app
  desliga a tabela da consulta: a tabela fica com o mesmo nome (o dashboard continua apontando para ela), a consulta
  continua na pasta de trabalho como conexão, mas não escreve mais na aba.

### Conferir sem gravar

O botão **Conferir sem gravar**, ao lado do Gravar, faz tudo o que o Gravar faria (itens novos, completar,
atualizar), mas numa cópia na memória: a planilha não é tocada e nenhuma cópia `.bak` é feita. Abre numa tela própria
os gráficos do Power BI **KPI GHG - 2026** (*DASHBOARD - TECHNICAL FIGURES MCP 2026*) refeitos no app, com o mesmo
campo, filtro, cor e rótulo de cada visual do `.pbix`. Ele também usa os tipos que a consulta do Power BI dá às colunas
da tabela List1: Curve Angle `15,2` vira 15, por exemplo.

- Em cima, os totais de **antes → depois**: linhas, Order Quantity (Qty of Modules nas listas), Total Length, itens
  completados e atualizados.
- **Planilha hoje / Depois de gravar** troca os gráficos entre a planilha como está e como ela ficaria. O gráfico que
  muda ao gravar fica com borda preta, fundo amarelo claro e o quanto muda no título.
- Ao lado, **o que muda** em cada gráfico, categoria por categoria (passar o mouse destaca o gráfico; clicar leva até ele).
- **Gravar** grava de verdade, como o botão amarelo.
- Como no Power BI, o painel conta todas as linhas da aba, então um item em duas linhas conta duas vezes. O Total
  Length é, de começo, a coluna calculada `lenght` do Power BI: AT_MCP2_MOD_LEN_M × CC_VBAP_KWMENG ÷ 1000; nas listas
  BoQ, a soma da **Module Length (ML)** ÷ 1000 (a lista dá em mm). Clicando no gráfico do Total Length você escolhe
  qual coluna ele soma (veja abaixo).
- Ficaram de fora só as partes que não aparecem ou não funcionam no `.pbix`: as três segmentações estão escondidas
  atrás dos gráficos, e alguns filtros apontam para tabelas que não existem mais no modelo (CBA, Sales Orders). O
  "Power Drum Moto" é uma pizza branca sem rótulo também no Power BI: o valor aparece passando o mouse.

### Escolher a coluna de cada gráfico (painel Visualizações)

Como no Power BI, **clicar num gráfico** abre do lado o painel **Visualizações**:

- **Tipo de gráfico**: Pizza, Rosca, Colunas, Barras, Treemap ou Funil.
- **Eixo**: qualquer coluna da planilha da aba. No SAP, primeiro as da List1 (as características AT_MCP2, Material,
  Created On por mês, Arquivo Origem, SOrg., KWMENG, Module Length) e depois as outras; nas listas BoQ, todas as
  colunas da lista, com o nome delas. Na coluna do próprio visual do SAP vale o filtro do `.pbix`; numa outra, o
  gráfico mostra todos os valores, e **Mostrar (Em branco)** inclui as linhas sem valor. Colunas com muitos valores
  mostram os 15 maiores e "Outros".
- **Eixo** lista primeiro as colunas da aba nos Ajustes (as marcadas e as adicionadas, na ordem de lá) e depois as
  outras da planilha; uma que a planilha ainda não tem aparece com "ainda não está na planilha" (entra ao gravar).
- **Valores**: Soma de Order Quantity, como no relatório; nas listas BoQ, Soma de Qty of Modules. Se a planilha não
  tem essa coluna (desmarcada nos Ajustes, por exemplo), o gráfico soma a outra quantidade que houver
  (CC_VBAP_KWMENG) ou conta as linhas, e o painel avisa. Nos Ajustes, essa coluna mostra "os gráficos somam esta
  coluna".
- **Total Length**: escolha a **coluna somada** (qualquer coluna da planilha da aba) e se a soma é **dividida por 1000**
  (mm → metros). Sem escolha, vale a conta de cada aba (acima).
- **Voltar ao gráfico do Power BI** (ou **Voltar ao padrão**, no Total Length) desfaz a escolha. Esc fecha o painel.

A escolha vale no Conferir e no Painel e fica guardada nos ajustes, separada para cada aba: o que você escolhe nos
gráficos das listas BoQ não muda os do SAP.

Nas listas BoQ os gráficos são os do **KPI_GHG - 2026.pbix novo**, feito sobre a tabela **Consolidado** (a planilha
das listas que o app grava): os 13 visuais da página, cada um somando **Qty of Modules**, com o campo e o filtro do
relatório. BF (Between Frames (BF), sem em branco), Pitch (Pitch (P)), Control Cards (Control Card, sem em branco e sem
"None"), Power Gear/Drum Moto (Type of Drivestation = CD_GM), Curve Angle (Function Angle), Gear Ratio RD (Gear Ratio
(Main Drive), só com Motor Power (Main Drive) preenchido), Power RD (a coluna calculada **VOL** = Motor Power (Main
Drive) × 1000), Voltage RD (Motor Voltage (Main Drive) 24 ou 400), Module Quantity (SAP Material Number, os 17 materiais
AT do relatório), Interface (Electrical Interfaces AI ou BI), Sensor Type (Sensor Supplier P+F ou Sick), Module Quantity
(Belt Type Smooth ou Longitudinal groove) e Total Length (a medida **Length** = Module Length (ML) ÷ 1000). Os tipos são
os da consulta Consolidado do relatório (Between Frames, Pitch, Qty of Modules e Module Length inteiros; Function Angle,
Motor Power e Gear Ratio números; o resto texto). Os números de cima vêm desses mesmos visuais. Nos arquivos do SAP
continuam os gráficos da tabela List1.

### Painel

O botão **Painel**, na faixa de cima, mostra os mesmos gráficos sem conferir nem gravar nada. Em cima, **Arquivos lidos**
(o padrão) usa todos os arquivos que o app leu agora, gravados ou não, e acompanha a leitura; **Planilha gravada** usa
a planilha como está, como o Power BI lê. Tem filtros de **Período** (mês de Created On), **Arquivo Origem** e **SOrg.**, e em cima os números do painel:
módulos dos 18 materiais AT, Voltage RD 24 V, sensores P+F e SICK e o Total Length.

### Colunas de cada processo

Em **Ajustes > Colunas de cada processo**, **Arquivos do SAP** e **Listas BoQ** têm cada um a sua lista. Ela mostra
**todas as colunas que os arquivos da aba trazem**, e só elas, todas marcadas de começo. Ajustes abre na lista da aba
que está aberta.

- Arquivos do SAP: as colunas da aba Data (Sales Doc., Item, Created On, Arquivo Origem, SOrg., Material, Order
  Quantity) e cada característica que os arquivos têm.
- Listas BoQ: todas as colunas da lista (a linha com SAP POS Number), com o nome que têm na lista, mais Sales Doc. (SU Order No), Item
  (SAP POS Number), Created On (Order Date) e Arquivo Origem.
- Desmarcar tira a coluna da tabela, da planilha e das cópias; as setas mudam a ordem. **Marcar todas** e **Desmarcar
  todas** valem para as que a busca mostra. Sales Doc. e Item ficam sempre (sem elas o app não sabe se o item já está
  gravado). Uma coluna que aparecer depois num arquivo novo entra marcada, no fim.
- **Voltar ao padrão** desfaz a ordem e as desmarcadas só da lista escolhida.
- Para organizar a planilha, a ordem do app é a lista da aba aberta; as colunas desmarcadas que estiverem na planilha
  contam como diferença e saem ao organizar.

### Aba lida de cada arquivo

No menu **⋯ > Escolher a aba de cada arquivo…** (ou em Ajustes, ou no **Escolher a aba…** de um erro em Erros e
avisos), para quando o arquivo tem mais de uma aba e o app não lê a que você quer:

- **Arquivos**: cada arquivo com a aba que foi lida e por quê (escolhida à mão, pela regra N, a protegida, a
  BoQ_Grouped mais nova, o padrão). O seletor de cada um escolhe outra aba; **Automático** volta às regras e ao padrão.
- **Vários de uma vez**: busque (pelo nome do arquivo ou da aba), **Marcar os que aparecem**, escolha a aba (o app
  diz em quantos dos marcados ela existe) e **Usar esta aba nos marcados**. **Voltar todos ao automático** desfaz.
- **Regras automáticas**, para não escolher arquivo por arquivo: o nome da aba **começa com**, **se chama**,
  **contém** ou **termina com** um texto; a aba **tem a coluna** (por exemplo "SAP POS Number"); a aba **protegida**; a
  **primeira** ou a **última**. Valem na ordem (as setas mudam): a primeira que acha uma aba no arquivo decide. Cada
  regra diz em quantos arquivos acha aba, e **Ver os N sem** lista os arquivos em que ela não acha (com **Copiar a lista**). **Sugestões** prontas vêm das abas que os arquivos têm (por exemplo
  "Começa com BoQ_Grouped", que serve mesmo com a data no nome).
- Sem escolha nem regra que sirva, vale o padrão do app. Se a aba escolhida some do arquivo, o app avisa e lê pelo
  automático. A escolha vale também para Excluir e para as colunas adicionadas. SAP e listas BoQ têm cada um as suas.

### Adicionar coluna (pela célula)

No menu **⋯ > Adicionar coluna…** (ou em **Ajustes > Colunas adicionadas**) você pega uma coluna de qualquer aba dos
arquivos, mesmo que o app não leia essa coluna sozinho:

1. Escolha o **arquivo** da pasta (com **Buscar arquivo**) e a **aba** dele (quando o arquivo tem mais de uma). O app
   mostra **a aba inteira**, todas as linhas e colunas, como no Excel, com as letras das colunas e os números das
   linhas, e diz o tamanho dela (por exemplo 120 linhas × 160 colunas, A até FD).
2. Clique na **primeira célula** da coluna. Para achar: **Buscar célula** acha as células com um texto (por exemplo
   "System Type") ou vai a um endereço (Q5); as setas do teclado andam de célula em célula. A janela mostra os
   primeiros valores que estão abaixo e quantos são.
   - Com algo escrito nela, o app pergunta **Quer mudar o nome?** Não: a coluna fica com o nome da célula. Sim: você
     escreve outro.
   - Vazia, você dá um nome para a coluna.
3. **Os dados são tudo o que está abaixo da célula**, até o fim da coluna.

- **Os outros arquivos também?** **Em todos os arquivos, na mesma célula** (o padrão) ou **Só neste arquivo**. Em todos,
  escolha a aba dos outros arquivos: **a que o app lê de cada um** (bom quando o nome da aba muda de arquivo para
  arquivo, como BoQ_Grouped com a data), **a que se chama** como a escolhida, ou **a da mesma posição** (a 2ª aba de
  cada um, por exemplo). O app diz quantos arquivos têm essa aba. Um arquivo sem ela fica com a coluna em branco
  (Erros e avisos diz qual). Fica guardado para as próximas leituras.
- Cada valor vai para o **item da mesma linha**: o Sales Doc. e o Item da linha (SAP) ou o SAP POS Number da linha
  (listas BoQ). Se a aba escolhida não tem essas colunas, vale o item da mesma linha na aba que o app lê. Um item em
  várias linhas fica com o primeiro valor.
- A coluna entra na tabela, na planilha e nas cópias como as outras, aparece na lista de colunas dos Ajustes (dá para
  desmarcar e mudar a ordem) e pode ser escolhida nos gráficos. **Ajustes > Colunas adicionadas** mostra as de cada
  aba, com **Tirar**. O SAP e as listas BoQ têm cada um as suas.

### SAP e listas BoQ separados

Os arquivos do SAP e as listas BoQ não têm nada em comum:

- Cada aba grava na **sua planilha**. O app não deixa escolher para uma aba a planilha da outra. Quem tinha as duas
  na mesma planilha (até a 1.14) vê, na aba Listas BoQ, um aviso para escolher outra planilha para as listas.
- O que é feito numa aba (Gravar, Regravar, Conferir, Painel, Ver no gráfico, Excluir) é só daquela aba.
- Cada aba tem a sua lista de colunas e as suas escolhas de gráfico.
- Os gráficos de cada aba usam só as linhas dela e só os Excel marcados na barra lateral. As cores são só o amarelo
  do relatório (#FFDD00), preto e três cinzas bem afastados; quando há mais categorias, as seguintes ganham texturas em
  preto e cinza (listras, pontos, xadrez), para nenhuma fatia ficar parecida com a vizinha.

### Sem itens duplicados

- Cada item (Sales Doc. + Item) fica numa linha só, na tabela e na planilha. Se o mesmo item veio em mais de um
  arquivo (dois meses do SAP, duas revisões de uma lista), as linhas são juntadas: vale a primeira do SAP, ou a
  revisão mais nova da lista, e o que ela não tem vem das outras. Erros e avisos diz quantas foram juntadas.
- Uma **revisão mais nova da mesma lista** (REV04 depois da REV03) atualiza os itens dela; a mais velha não volta por
  cima da nova.

### Listas BoQ

- De cada `.xlsx`/`.xlsm` da pasta é lida **uma aba só**, entre as que têm a coluna **SAP POS Number**:
  1. a aba **protegida** (a do cadeado na guia), se houver;
  2. senão, a **BoQ_Grouped** (com mais de uma, a mais nova pela data e hora no nome, `BoQ_Grouped_02072026 145339`);
  3. senão, a aba **BoQ**.
  As outras (BoQ_Checked, Sheet1…) não entram. Erros e avisos diz qual aba foi lida em cada arquivo.
- Os nomes das colunas são a primeira linha que tem **SAP POS Number**.
- **Todas as colunas** dessa linha entram, com o nome que têm na lista (System Type, Module Length (ML), Pitch (P)…),
  sem virar códigos do SAP e sem nenhuma coluna calculada. Um nome repetido ganha (2), (3); um nome igual a uma coluna
  que o app monta (Item, Sales Doc.…) ganha "(lista)".
- Entram todas as linhas com SAP POS Number (transportadores, suportes, ferramentas). Um SAP POS Number em várias
  linhas (na BoQ_Grouped, o primeiro com a quantidade e os outros com 0) fica numa linha só: **Qty of Modules** e
  **Module Length (ML)** somam, e as outras colunas ficam com o valor da primeira linha que tem.
- Do alto da aba, o valor ao lado de cada rótulo. **Created On** é a **Order Date**, a data de todas as linhas da
  lista (data do Excel ou texto `7/2/2026`, dia/mês/ano). Se a aba lida não tiver, vale a Order Date de outra aba do
  arquivo; sem nenhuma, a data de **Updated**, com um aviso. **Sales Doc.** é o **SU Order No**
  (ou o **Ordernumber**); vazio, fica em branco, e o item é reconhecido pelo nome da lista sem a revisão
  (`Obra_Sales_BoQ_List_R15_REV03.xlsm` e `..._REV04.xlsm` são a mesma lista) mais o SAP POS Number. **Item** é o
  SAP POS Number. **Arquivo Origem** é o nome do arquivo.

### Uma planilha que já existe (feita à mão ou pela consulta antiga)

- O app procura os dados em qualquer aba (a `Consolidado` primeiro) e nas primeiras 20 linhas: a linha com
  Sales Doc. e Item é o cabeçalho. O card da planilha diz quantos itens já estão nela e em que aba, e o card
  **Novos para gravar** diz quantos dos arquivos marcados já estão gravados.
- Os nomes das colunas são comparados sem diferenciar maiúsculas, espaços e pontuação (`Sales Doc` =
  `Sales Doc.` = `SALES_DOC`), e alguns nomes alternativos valem para as colunas de base (`Sales Document`,
  `Documento de vendas`, `Criado em`, `Arquivo`…). O pedido `0005940235` é o mesmo que `5940235`.
- Se a planilha estiver organizada diferente do app, o card mostra **Organizada diferente do app** e
  **Ver diferenças e organizar…** lista o que muda: cabeçalho na linha 1 (as linhas de título acima saem), as
  colunas do app com os nomes do app e na ordem do app, as que faltam entram vazias, e as que o app não conhece
  (como uma coluna Obs) ficam depois das do app, com os dados. Pedido, item e quantidade viram números, e
  Created On vira data. Uma Tabela do Excel na aba é refeita com o mesmo nome. Antes, a cópia `.bak.xlsx`
  (se estiver ligada nos Ajustes).
- As colunas desmarcadas em Ajustes que estiverem na planilha contam como diferença, e organizar tira essas colunas,
  com os dados delas. A confirmação diz quantas saem. Colunas escritas à mão, como uma Obs, não são colunas dos
  arquivos e ficam.
- Uma Tabela do Excel que começa no cabeçalho cresce junto quando o app grava linhas novas.

### Escolher quais arquivos entram

Na barra lateral, **Buscar arquivo** filtra a lista pelo nome (e **Marcar só estes** marca de uma vez os que aparecem);
a caixinha de cada arquivo (ou Ctrl+clique, ou Shift+clique para um intervalo) marca mais de um; clicar no nome marca só ele; **Todos os arquivos** marca todos. A tabela, os cards, os avisos, o
**Gravar N novos** e o **Regravar** valem para os arquivos marcados.

### Arquivos e planilhas com filtro

Um arquivo filtrado no Excel (Dados > Filtro, ou o filtro de uma tabela) esconde linhas. O app retira o filtro antes:

- **Na leitura** (arquivos do SAP e listas BoQ): as linhas escondidas pelo filtro são lidas como as outras, e
  **Erros e avisos** diz que a aba estava filtrada e quantas linhas o filtro escondia. O arquivo não é mudado.
- **Ao gravar, regravar, organizar ou excluir** numa planilha ou arquivo filtrado: o filtro sai de verdade antes de
  mudar o arquivo. As condições do filtro são apagadas (os botões de filtro do cabeçalho ficam) e as linhas que ele
  escondia voltam a aparecer; o aviso do fim diz que o filtro foi retirado.

## Se der problema

Se o app fechar sozinho, o motivo fica em `%LOCALAPPDATA%\ConsolidadorCBA\erro.log`. Se a janela de escolher
pasta não abrir, cole o caminho da pasta no campo **Ou cole o caminho da pasta** da primeira tela.

## Velocidade

Um mês do SAP (8 MB, 170 mil linhas na aba Data) é lido em menos de 1 s, e até 4 arquivos ao mesmo tempo. A janela
não trava enquanto lê: cada arquivo entra na tabela assim que fica pronto. Com 12 meses desse tamanho: uns 5 s para
abrir a pasta (antes, 1 min 40 s, com a janela parada a maior parte do tempo) e meio segundo para um ajuste. Os
arquivos ficam na memória enquanto o app está aberto; o F5 só lê de novo os que mudaram.

## O que o app faz a mais que a consulta

- Um arquivo com problema (sem aba Data, corrompido, com senha, aberto por outra pessoa) não derruba os outros:
  aparece em vermelho na barra lateral, com o motivo.
- Arquivos temporários `~$...` são ignorados.
- O pivot agrupa só pelas colunas do resultado (Sales Doc., Item, Created On, SOrg., Material, Order Quantity),
  então colunas extras na aba Data não quebram as linhas.
- "Created On" aceita data do Excel ou texto `dd/mm/aaaa`, `dd.mm.aaaa` e `aaaa-mm-dd`.
- Uma exportação sem as colunas Created On, SOrg. ou Order Quantity (só Sales Doc., Item, Material e as
  características) também entra: os valores vêm das características do SAP. A data e a organização de vendas são do
  pedido (CC_VBAK_ERDAT, CC_VBAK_AUDAT, CC_VBAK_VKORG, RD_MOD_REF_VBAK_VKORG, de qualquer item do mesmo Sales Doc.; sem
  elas, a data do item mais antigo do pedido e a organização mais comum do arquivo) e a quantidade é do item
  (CC_VBAP_KWMENG, RD_VBAP_KWMENG, RD_MOD_REF_VBAP_KWMENG, RD_MOD_NREF_VBAP_KWMENG). Erros e avisos diz quantos itens
  ficaram sem algum deles.
- Características fora da lista de colunas aparecem como aviso e entram com um clique.
- Busca, ordenação por coluna e seleção de um arquivo só, na barra lateral.

## Como é feito

- `server.go`: o programa. Serve a tela só para a própria janela (127.0.0.1, com verificação do Host e um token),
  lê a pasta, entrega cada arquivo à tela e grava o resultado. Lembra a pasta e os ajustes em
  `%APPDATA%\ConsolidadorCBA\config.json`.
- `sheet.go`: a leitura rápida da aba Data. O `.xlsx` é um zip com XML; o XML da aba é lido uma vez, em sequência, e
  só as colunas que a consolidação usa vão para a tela, numa tabela compacta (cada texto diferente uma vez). Lê também
  o que a planilha consolidada já tem.
- `grid.go`: a leitura de uma aba inteira, linha por linha, para as listas BoQ.
- `dash.go`: o Conferir sem gravar (o Gravar numa cópia na memória e a planilha antes e depois) e o Painel (a planilha
  como está), só com as colunas que os gráficos do Power BI usam ou podem mostrar. Os gráficos são desenhados por
  `ui/dash.js`, cada um no tamanho que tem na tela.
- `export.go`: a cópia em Excel, escrita em fluxo (o tamanho não pesa, nem com 1.700 colunas).
- `main_windows.go`: a janela (WebView2, o mesmo componente do Teams e do Outlook novos). Sem o WebView2,
  abre a tela numa janela do Edge.
- `dialogs_windows.go`: as janelas "Escolher pasta" e "Salvar como" do Windows (IFileOpenDialog e
  IFileSaveDialog), chamadas direto.
- `install_windows.go`: `--instalar` e `--desinstalar`.
- `update.go`: a atualização automática (ver acima); `build.sh` escreve o `dist/version.txt` que ela lê.
- `planilha.go`: a planilha consolidada (acrescentar os novos, regravar, organizar), com `excelize`.
- `ui/`: a tela. `core.js` tem a transformação (a mesma lógica da consulta, a leitura das listas BoQ e a
  junção sem duplicados) e `app.js` a interface, organizada
  como um app SwiftUI: view model observável, views pequenas, barra lateral + detalhe, sheet de ajustes e tabela
  que só desenha as linhas visíveis. `xlsx.full.min.js` é a SheetJS 0.18.5 (Apache-2.0, ver `LICENSE-sheetjs.txt`),
  usada só pelo exemplo. As fontes Inter e Space Grotesk (`inter.woff2`, `space-grotesk.woff2`, só o alfabeto latino)
  vão dentro do programa, sob a SIL Open Font License (`LICENSE-inter.txt`, `LICENSE-space-grotesk.txt`).
- `main_other.go`: em Linux/Mac serve a mesma tela no navegador, para desenvolvimento e testes
  (`go run . -folder <pasta> -out <pasta de saída>`).

## Gerar o .exe

```sh
go install github.com/tc-hib/go-winres@v0.3.3
./build.sh          # gera dist/ConsolidadorCBA.exe
go test ./...
node e2e/core.test.js   # a consolidação (core.js), sem tela
node e2e/app.e2e.js     # o app inteiro num Chromium, com arquivos do SAP e listas BoQ (precisa do pacote playwright)
```

## Licença

MIT (arquivo `LICENSE`): quem receber o projeto pode usar, copiar, alterar e distribuir o código, mantendo o aviso de
licença junto. As fontes e bibliotecas que vão dentro do programa têm as licenças delas (`LICENSE-*.txt`).
