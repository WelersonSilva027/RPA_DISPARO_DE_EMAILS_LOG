# RPA Disparo de E-mails — Logística FOTUS

Aplicativo de cobrança de entregas atrasadas. Importa a planilha de cargas,
identifica o que está fora do prazo e dispara a cobrança para o transportador,
com o time da filial em cópia. No fim do dia, monta também o relatório de
entregas de cada unidade como imagem pronta para o grupo de gestão.

Os contatos, o histórico de disparos e os dados das filiais ficam no Supabase,
não na sua máquina. Qualquer pessoa do time abre o app e vê a mesma informação
atualizada, e nada se perde ao trocar de computador.

---

## Para usar (time de logística)

### 1. Baixar e instalar

**[Baixar o aplicativo](https://github.com/WelersonSilva027/RPA_DISPARO_DE_EMAILS_LOG/releases/latest/download/RPA_DISPARO_DE_EMAILS_LOG.zip)**

O link serve sempre a versão mais recente, então vale guardá-lo.

1. Baixe o ZIP e **extraia** a pasta `RPA_DISPARO_DE_EMAILS_LOG` para um lugar
   fixo da sua máquina — por exemplo `C:\FOTUS`, ficando
   `C:\FOTUS\RPA_DISPARO_DE_EMAILS_LOG`.
2. Abra o `RPA_DISPARO_DE_EMAILS_LOG.exe` de dentro dessa pasta. Vale criar um
   atalho dele na área de trabalho.

Evite rodar de dentro do ZIP ou da pasta Downloads: o app se atualiza sozinho
substituindo a própria pasta, e precisa estar num lugar onde possa escrever.

Seus dados — contatos, histórico e a configuração do Supabase — **não** ficam
nessa pasta. Eles são gravados em `%LOCALAPPDATA%\FOTUS`, justamente para
sobreviverem a cada atualização. Mover ou reinstalar o aplicativo não perde
nada.

Não é preciso instalar nada. O Windows pode exibir um aviso de "aplicativo não
reconhecido" na primeira execução; clique em **Mais informações → Executar
assim mesmo**.

### 2. Configurar o acesso (só na primeira vez)

Abra o app e vá em **Supabase**, no menu lateral. Preencha a URL e a chave que
o responsável pelo projeto passou e clique em testar. Feito isso, os contatos e
o histórico aparecem automaticamente.

> A chave **não** vem dentro do executável, de propósito. Ela é passada por
> canal interno, para que o arquivo baixado sozinho não dê acesso aos dados.

### 3. Usar

1. **Painel de Disparo** — abra esta tela antes de disparar.
2. Importe as planilhas. **Pode selecionar várias de uma vez**, uma por
   unidade ou uma só com tudo dentro: o app separa linha a linha e mostra no
   rodapé quantas unidades entraram.
3. Confira a lista de pendências e dispare, individual ou em lote.

Não é mais preciso importar, disparar, trocar de filial e repetir. Cada
transportadora recebe **um e-mail por unidade**, com o contato daquela filial,
o time dela em cópia, a filial no assunto e o registro próprio na
Contabilização. Quem atende duas unidades recebe dois e-mails, e não um com
tudo misturado — são notas diferentes, cobradas por equipes diferentes.

O app registra cada envio e não repete a mesma transportadora no mesmo dia,
mesmo que outra pessoa já tenha disparado de outra máquina. A trava é por
**unidade e por tipo**: o disparo do ES não cancela o de GO para a mesma
transportadora (são contatos regionais e notas diferentes), e uma cobrança de
XML CTE pela manhã não impede a cobrança de atraso da tarde. Até a 35.6 a
trava olhava só o nome, e as pendências da segunda filial do dia ficavam sem
cobrança — o log apenas dizia "já enviado". Tudo o que sai aparece em
**Contabilização** (ver 3.2).

#### Todo disparo sai na hora, depois de confirmar

Os botões "enviar apenas para esta" — de atraso, preventivo e XML CTE — abriam
o rascunho no Outlook para conferência antes de enviar. Isso existia para
validar datas e conteúdo quando as telas eram novas. A partir da **36.5** eles
enviam direto, como os disparos em lote sempre fizeram.

A janela do rascunho era, na prática, a última chance de desistir. Com ela fora
do caminho, **os três passam a pedir confirmação**, dizendo quantas notas vão e
para quem. Antes, o individual de atraso e o de preventivo não perguntavam
nada: só o do XML perguntava.

> Havia um efeito colateral do rascunho: o app registrava o disparo na
> Contabilização e dizia "enviado com sucesso" **no momento em que a janela
> abria** — mesmo que você a fechasse sem enviar. O número contava e-mails que
> nunca saíram. Com o envio direto, registro e envio passam a ser a mesma coisa.

Desde a **36.9**, com a saída da tela de Auditoria, **nenhum e-mail do app abre
rascunho**: todo envio sai direto, depois da confirmação.

### 3.1. Fechar o dia: o relatório de entregas

**Entregas do Dia** monta a imagem que vai para o grupo de gestão — uma por
unidade, com o total do dia, o percentual no prazo e cada transportadora.
A imagem traz também os **DACTEs emitidos no mês**, para comparar o volume
emitido com o que foi entregue no dia.

1. Importe a planilha de entregas (pode escolher vários arquivos de uma vez).
2. Confira o dia e a meta. Entram só as linhas **entregues** naquela data; o
   que ainda está em trânsito fica de fora, mesmo atrasado.
3. **Gerar as imagens do dia**. Além de gravar uma imagem por filial numa pasta
   do dia, ele já deixa **todas** na área de transferência: um único Ctrl+V no
   WhatsApp ou no Teams anexa as unidades todas de uma vez. **Copiar todas**
   repete isso quando precisar, e **Copiar imagem**, na linha, copia só aquela
   unidade para colar no meio de uma conversa.

A cidade que aparece no cabeçalho é editável na própria tabela e fica gravada
para os próximos dias. Vêm preenchidas as de ES, PE e MT.

A contagem de DACTEs é de **CTRCs distintos emitidos no mês da data escolhida**,
apurada sobre a planilha inteira — inclui o que ainda está em trânsito, porque
o que se compara é emissão contra entrega. A exportação do Datafrete traz duas
colunas `Dt. emi.`: a da nota fiscal e a do CTRC. Só a posição as distingue (a
do CTRC vem logo depois da coluna `CTRC`), e é essa que vale. Sem as colunas
`CTRC` e a emissão dela, a imagem sai sem esse número e a tela avisa o motivo.

### 3.1.1. Pedir os comprovantes de entrega

**Comprovantes** cobra da transportadora o canhoto assinado das entregas que já
foram concluídas. A planilha é a mesma da tela de Entregas do Dia — se ela já
estiver carregada lá, a tela aproveita e não pede o arquivo de novo.

O passo 2 tem duas coisas. A primeira é de quanto tempo para cá **buscar**:
7, 15, 30 ou 60 dias, padrão 15. A segunda são os **dias de entrega**, um a um,
com quantas entregas cada um tem. Quem decide o que sai são os dias marcados —
a janela é só o filtro da busca.

É isso que atende o fluxo do dia a dia: fecha-se o relatório de entregas do
dia e, na manhã seguinte, marca-se só aquele dia para cobrar os canhotos
daquelas entregas, sem arrastar a semana toda. Todos os dias entram marcados;
"Desmarcar todos" limpa a seleção.

Entram só as linhas que a planilha dá como **entregues** e que têm número de
CT-e. Fica de fora o que ainda está em trânsito, o que está fora da janela e o
que não tem documento — sem número não há o que pedir.

**Cada canhoto é pedido uma vez só.** Ao enviar, cada CT-e cobrado vira um
registro no Supabase, e a leva seguinte pula esses documentos. Como o registro
fica no banco e não no computador, a cobrança feita por uma pessoa vale para as
outras: ninguém pede duas vezes o mesmo canhoto.

O passo 3 lista o que vai sair, com a coluna **Contato** marcando em vermelho
quem está sem e-mail cadastrado — essas ficam de fora do disparo, e o motivo
aparece no log. O envio entra na Contabilização como "Comprovante de entrega",
separado das outras cobranças.

A transportadora responde ao próprio e-mail com os comprovantes em anexo.

#### Um e-mail por destinatário, não por transportadora

A mesma transportadora pode atender mais de uma unidade, e várias têm **equipe
própria por filial** — a Braspress responde pelo PA com um time e pelas demais
com outro. A cobrança respeita isso: cada equipe recebe um e-mail **só com os
CT-e da unidade dela**.

Quando o contato é o mesmo para todas as unidades — o caso do cadastro global —
sai **um e-mail só**, com todos os documentos juntos. A divisão é por
destinatário real, não por filial: ninguém recebe duas mensagens iguais porque
o cadastro repete o endereço.

A coluna **Contato** do passo 3 reflete isso:

| O que aparece | O que significa |
|---|---|
| `ok` | todas as unidades têm contato, e sai um e-mail |
| `ok · 2 e-mails` | duas equipes diferentes, uma mensagem para cada |
| `3 CT-e sem e-mail (PA - Pará)` | parte das unidades está sem contato |
| `sem e-mail` | nenhuma unidade tem contato; nada sai |

Os documentos de uma unidade sem contato **continuam pendentes**: não são
marcados como cobrados, e voltam na próxima leva assim que o contato existir.
O log diz quantos são e de qual unidade.

> Até a versão 36.2 o destinatário saía da **primeira** unidade da lista, e a
> lista dependia da ordem das linhas da planilha. A equipe das outras filiais
> não recebia nada, mesmo cadastrada — e os CT-e dela eram marcados como
> cobrados assim mesmo, somindo para sempre. Era o que fazia a cobrança
> "falhar às vezes". Corrigido na 36.3.

#### Como saber que o e-mail saiu

O time da unidade remetente entra **em cópia automaticamente**, como já
acontecia na cobrança de atraso e no preventivo — lá o campo de cópia vem
preenchido com ele ao escolher a filial. Esta tela cobre várias unidades de uma
vez, então cada e-mail leva o time **da unidade daquele lote**: quem despachou
acompanha a cobrança da sua própria carga, e o time de SP não recebe a do PA.

O campo "E-mails em cópia" do passo 2 continua valendo e **soma** a esses
endereços. Ninguém aparece duas vezes: quem já está no "Para" não entra em
cópia, e endereço repetido no cadastro entra uma vez só.

Cada disparo é registrado com os endereços para onde saiu, visíveis na coluna
**Enviado para** da Contabilização. Serve para provar o envio semanas depois,
sem depender da caixa de entrada de ninguém.

> Até a 36.3 a cobrança saía só para a transportadora e para o que fosse
> digitado à mão no campo de cópia. Quem disparava não recebia nada, e a única
> forma de saber se o e-mail tinha chegado era o transportador responder —
> silêncio não distinguia "não recebeu" de "recebeu e não respondeu".

Registros anteriores à 36.4 aparecem como **"não registrado"** nessa coluna, e
não em branco: célula vazia se leria como "não foi enviado".

> **Esta versão precisa de uma migração.** Rode [supabase_schema.sql](supabase_schema.sql)
> no SQL Editor do Supabase para criar a coluna `destinatarios`. O script é
> idempotente e pode ser rodado inteiro de novo. Enquanto a migração não for
> feita o app funciona normalmente — a cópia para o time sai igual, só o rastro
> não é gravado, e a coluna mostra "não registrado".

#### Quem usa ROUTECH (passo 3)

Parte dos parceiros anexa o canhoto no **ROUTECH**, o sistema de entregas da
Fotus. Para esses, cobrar por e-mail é pedir de novo um documento que a empresa
já tem.

A tabela do passo 3 tem a coluna **ROUTECH**, uma caixa por transportadora.
Quem está marcado **fica de fora do disparo** — some da lista, e um aviso
embaixo da tabela diz quem ficou de fora e quantos CT-e.

A chave **"Cobrar também de quem usa ROUTECH"**, acima da tabela, traz todos de
volta. Ela começa desligada porque a rotina é não cobrar; ligá-la é para a
exceção — o canhoto que não subiu no sistema e precisa ser pedido assim mesmo.

A marca é independente da do SSW: uma transportadora pode usar os dois, um só
ou nenhum. Como a do SSW, fica no banco e vale para todas as máquinas.

#### Parametrização SSW (passo 4)

Transportadora que usa o sistema **SSW** pode parametrizá-lo para o comprovante
chegar sozinho ao TMS Datafrete, sem responder e-mail nenhum. Preenchidos os
três campos — endereço, token e CNPJ —, o e-mail passa a trazer essas
instruções no fim, depois do pedido.

Os três só valem juntos: meio preenchido faria a transportadora configurar
errado, então o bloco só aparece com os três.

Logo abaixo da tabela de campos, em destaque, o e-mail avisa que o comprovante
precisa ser anexado com o **código de ocorrência 61 — Comprovante Digital
Anexado**. É esse código que conecta o documento ao CT-e no nosso TMS, que já
está parametrizado para recebê-lo. A parametrização sozinha não basta: anexado
sob outro código, o comprovante fica parado no SSW da transportadora e a
cobrança continua saindo — com os dois lados achando que cumpriram o
combinado. O destaque sai junto com o bloco de parametrização, pelas mesmas
regras: só para quem está marcado como SSW e só com os três campos preenchidos.

**Mas só vai para quem usa SSW.** A tabela do passo 3 tem a coluna **Usa SSW**,
uma caixa por transportadora. Quem não está marcado recebe o e-mail limpo, só
com o pedido do canhoto — instrução de um sistema que a transportadora não tem
é ruído.

A marca é da transportadora, não da máquina: fica no banco e vale para todo
mundo. Como ela usa o nome normalizado, "BRASPRESS" e "Braspress " contam como
a mesma empresa, igual ao resto do app.

#### O time do SSW em cópia

O quarto campo do passo 4 guarda o e-mail do time do SSW. Ele entra **em cópia
apenas nas cobranças das transportadoras marcadas** — o time não tem o que
tratar com quem não usa SSW, e encher a caixa dele com o resto só atrapalharia.

Em cópia, e não no campo Para, porque a cobrança é dirigida à transportadora; o
SSW acompanha para dar suporte à parametrização.

Esse campo é opcional por conta própria: dá para ter a parametrização sem
avisar o time, e vice-versa.

**Esses valores não estão no código.** O repositório é público, e um token de
integração publicado ali permitiria a qualquer um lançar ocorrência de entrega
falsa no TMS — corrompendo justamente o número que o app reporta. Eles ficam na
tabela `config_app` do Supabase, preenchidos uma vez na tela e válidos para
todas as máquinas. Trocar o token é editar o campo e salvar, sem publicar
versão nova.

### 3.2. Mostrar resultado: a contabilização de envios

**Contabilização** apura quanto a operação cobrou no período. Os registros
ficam no Supabase, não na máquina: quem abrir o app em qualquer computador vê
os mesmos números.

Recorte por **período** (este mês, últimos 3 meses, este ano, tudo), por
**unidade** e por **tipo de disparo**. A tela mostra notas, disparos,
transportadoras acionadas e dias com envio, a evolução mês a mês, o ranking
por transportadora e a lista dos disparos. **Relatório HTML** grava exatamente
o recorte que está na tela e abre no navegador — de lá, imprimir em PDF ou
colar num slide.

Três tipos entram na conta, separados:

| Tipo | De onde vem |
|---|---|
| Cobrança de atraso | Painel de Disparo |
| Cobrança XML CTE | Cobrança XML CTE |
| Acompanhamento preventivo | Gestão Preventiva |

Dois detalhes que a tela mostra como são:

- **Sem unidade** — os registros anteriores à 35.0 não guardavam a filial.
  São 355 dos 383 disparos até dezembro de 2026, e não dá para recuperar. Todo
  disparo novo já grava a unidade.
- O mesmo nome escrito de formas diferentes (`Transportador Fotus` e
  `TRANSPORTADOR FOTUS`) conta como **uma** transportadora. Nomes de fato
  diferentes seguem separados: juntar empresas distintas seria pior do que
  deixá-las em duas linhas.

Se o Supabase estiver fora do ar na hora do disparo, o registro fica guardado
aqui, marcado, e sobe sozinho na sincronização seguinte. Enquanto isso a tela
avisa quantos disparos ainda estão só nesta máquina.

### 4. Cadastrar um contato que falta

A lista da esquerda mostra **uma linha por transportadora**, não por grafia:
"ALLY TRANSPORTES" e "Ally Transportes" são o mesmo destino para o disparo e
aparecem juntas, com `(2×)` ao lado do nome. Cada linha traz a situação do
contato:

| Marca | Significa |
|---|---|
| 🔴 `●` em vermelho | **Sem contato.** O disparo pula esta transportadora. |
| `◐` | Sem contato global, mas com contato próprio em alguma filial. |
| `○` | Tem contato global. |
| `⌂` | A cobrança vai para o time da filial que despachou. |

O seletor acima da lista filtra por situação e mostra quantas há em cada uma —
é por ele que se chega rápido a **quem ainda não tem e-mail**. Ao carregar uma
planilha, o log também avisa quantas transportadoras **com pendência** estão
sem contato, antes de o disparo pular alguma.

**Gestão Contatos** → busque a transportadora → escolha em **"Contato de:"**:

- uma **filial** (ES, SP, GO, MT, SC, PE, PA, BA) — vale só para ela;
- **Global** — vale onde a filial não tiver contato próprio.

Prefira a filial quando o transportador atender aquela unidade com uma equipe
específica. A Braspress, por exemplo, atende o Pará com contatos diferentes dos
das outras filiais; um contato global mandaria a cobrança do PA para a regional
errada.

Se você escolher Global e a tela avisar em vermelho que existem filiais com
contato próprio, saiba que nessas filiais o valor global será ignorado.

O que você salvar vai direto para o Supabase e já vale para todo o time, e
vale para **todas as grafias** daquele transportador — não só a que estava
selecionada.

#### Quando não existe contato a cobrar

"Cliente Retira | FOB", Correios e o transporte próprio da FOTUS nunca terão
um e-mail externo, mas alguém responde pela entrega. Em **"Para onde vai a
cobrança"** escolha **"Time da unidade remetente"**: a cobrança passa a ir
para o time da filial que despachou, e a transportadora sai da lista de
pendências em vez de ficar lá para sempre — o que, na prática, faria todo
mundo parar de olhar o alerta.

#### Unificar nomes repetidos

Grafias que o disparo já trata como uma só são unidas sozinhas. As demais
ficam em **"Unificar nomes semelhantes"**, que propõe os grupos e espera
confirmação. Unificar faz as grafias passarem a usar o mesmo destino de
cobrança; nenhum cadastro é apagado, e a partir daí elas aparecem numa linha
só.

As propostas por semelhança vêm **desmarcadas**, e precisam ser lidas. O
cadastro real tem pares de nota alta que são empresas diferentes:

```
0.70  'E.L TRANSPORTES E LOGISTICA'  <->  'L M C LACERDA LTDA'
0.70  'CTNL CENTRAL NORTE LOGISTICA' <->  'NORTE TRANSPORTES LTDA'
0.70  'ELO TRANSPORTES LTDA'         <->  'Elo Forte'
```

Unir qualquer um deles mandaria a cobrança de uma empresa para a caixa da
outra.

### 5. Atualizações

Ao abrir, o app verifica se há versão nova. Havendo, ele pergunta, baixa e se
reabre já atualizado — você não precisa baixar nada à mão.

Se a atualização falhar, o app volta sozinho para a versão anterior e continua
funcionando. Avise a equipe de desenvolvimento.

**Se o antivírus apagar o download**, a atualização é cancelada e a versão que
está instalada continua no lugar, funcionando. A janela diz o que aconteceu.
Não adianta baixar de novo: peça à TI para liberar o aplicativo no antivírus
antes de tentar outra vez.

---

## Para manter (equipe de desenvolvimento)

### Rodar pelo código

```bash
pip install -r requirements.txt
python app_logistica.py
```

### Testes

```bash
python teste_importador.py
```

Cobre o casamento de nomes de transportadora, o mapa de filiais, o
atualizador, a leitura do `.env` pelo publicador, a apuração do relatório
diário de entregas (inclusive o desenho da imagem) e a contabilização de
envios — leitura dos três formatos de registro que convivem no histórico,
recorte por período, o que acontece quando o banco ainda não tem as colunas
novas e o que acontece quando ele está fora do ar. Cobre também o cadastro
agrupado: quais grafias podem ser unidas sozinhas, quais exigem confirmação,
e a trava que mantém separadas duas empresas de nome parecido. Rode antes de
publicar.

#### Ler o fonte não prova comportamento

A suíte cresceu conferindo o **texto** dos métodos: se a chamada tem
`filial=unidade`, se o assunto tem `({unidade})`. É barato e pega muita coisa,
mas tem um teto, e a carga multi-unidade mostrou onde ele fica.

O preventivo individual tinha o laço sobre as unidades e todas as marcas que a
suíte procurava — e mandava **um e-mail só**, porque tomava
`next(iter(...))` antes do laço. Passou em toda checagem de texto. Quem pegou
foi um ensaio que rodou o método de verdade e contou os e-mails: saiu um,
deviam ser dois.

Por isso os seis disparos agora **rodam** na suíte, com Outlook, banco e disco
de mentira (`_app_de_ensaio`), sobre uma carga forjada com a mesma
transportadora em duas unidades. O que se confere é o resultado: dois e-mails,
cada assunto com a sua unidade, cada cópia com o time daquela filial, dois
registros na Contabilização. A mutação que reintroduz o `next(iter(...))` é
acusada — a de texto não era.

Regra que fica: **checagem de fonte guarda a forma, teste funcional guarda o
comportamento.** Onde o erro possível é "faz menos do que devia", só o segundo
serve.

Os testes conferem o **texto** do script de troca; eles não trocam executável
nenhum. A troca de verdade só aparece rodando os dois binários numa pasta
separada: suba a versão publicada, deixe o script substituí-la pela nova e
confira que o app reabre sozinho. Foi assim que apareceram os defeitos que a
35.1 carrega — barra normal nos caminhos, espera pelo nome da imagem e o
processo sem console.

### Publicar uma versão nova

1. Suba `VERSAO_APP` em `app_logistica.py` (é a fonte única da versão: título,
   rodapé e comparação de atualização saem dela).
2. Compile:
   ```bash
   gerar_executavel.bat
   ```

   O build gera uma **pasta**, não um .exe solto. Em arquivo único o
   PyInstaller descompactava 66 MB no `%TEMP%` a cada abertura e a janela
   levava 26 s para aparecer, sempre — o antivírus varre os ~3.400 arquivos
   extraídos toda vez. Em pasta a abertura cai para ~5 s, porque não há
   extração.

   O projeto fica dentro do OneDrive, que abre os arquivos recém-criados para
   sincronizar e, enquanto isso, o PyInstaller não consegue substituí-los: o
   build morre com `PermissionError: [WinError 32]` e o `dist/` continua com a
   versão anterior — publicar dali enviaria o binário errado. Gerando fora da
   pasta sincronizada o problema não acontece:
   ```bat
   set SAIDA=%LOCALAPPDATA%\rpa_build
   python -m PyInstaller RPA_DISPARO_DE_EMAILS_LOG.spec --noconfirm --distpath "%SAIDA%\dist" --workpath "%SAIDA%\work"
   ```
   Depois use `--pasta` para apontar o publicador a esse caminho, ou copie a
   pasta gerada para `dist/`.

3. Publique:
   ```bat
   python publicar_versao.py --notas "O que mudou nesta versao"
   ```

   As duas credenciais saem do `.env` da pasta do projeto, que o `.gitignore`
   mantém fora do repositório:

   ```
   SUPABASE_SERVICE_KEY=<service_role key>
   GITHUB_TOKEN=<token com Contents: read and write neste repositório>
   ```

   O token do GitHub se gera em **Settings → Developer settings → Personal
   access tokens → Fine-grained tokens**, com acesso só a este repositório e
   a permissão **Contents: read and write**. O clássico também serve, com o
   escopo `repo`.

   Quem preferir pode exportar as duas no terminal (`set NOME=valor`); o que
   já estiver no ambiente tem prioridade sobre o arquivo. O publicador
   imprime quais chaves leu do `.env` — só os nomes, nunca os valores.

O script compacta a pasta do build, calcula o SHA-256 do ZIP, cria a Release
`v<versão>` e sobe o pacote como asset. Depois **baixa o asset de volta e
compara o hash**: se não bater, a versão não é registrada e ninguém recebe um
arquivo corrompido. Só então grava a linha em `app_versoes`, no Supabase, que
é o que faz os apps instalados detectarem a atualização.

São dois endereços, de propósito:

| Endereço | Para quem | Muda a cada versão? |
|---|---|---|
| `releases/latest/download/RPA_DISPARO_DE_EMAILS_LOG.zip` | o time, no primeiro download | não |
| `releases/download/v<versão>/RPA_DISPARO_DE_EMAILS_LOG.zip` | gravado em `app_versoes` | sim |

A linha de `app_versoes` leva a **tag**, nunca o `latest`. Ela é gravada junto
com o SHA-256 daquela versão: se apontasse para o `latest`, a publicação
seguinte trocaria o arquivo por baixo de um hash já registrado e toda
atualização em andamento seria recusada por divergência.

Nada no README precisa ser editado a cada publicação — o `latest` do GitHub
resolve sozinho para a Release mais recente.

#### O `.exe` é a última entrada do pacote

O Explorer do Windows extrai o ZIP **na ordem em que ele foi escrito**. Até a
35.7 o pacote era montado com `shutil.make_archive`, que varre a pasta de cima
para baixo e deixava o executável como segunda entrada de 1955 — ou seja, o
ícone do app aparecia na pasta cerca de um segundo depois do início de uma
extração de 49 MB, com o `_internal` ainda pela metade. Quem clicasse nele
nesse intervalo recebia:

> O Windows não pode acessar o dispositivo, caminho ou arquivo especificado.
> Talvez você não tenha as permissões adequadas para acessar o item.

É a resposta do Windows quando o executável existe mas a DLL de que ele
depende — a `python312.dll` — ainda não foi gravada. A mensagem aponta para o
`.exe` e não diz uma palavra sobre a DLL, então parece arquivo corrompido,
bloqueio de antivírus ou falta de permissão, e não é nenhum dos três. Reinstalar
"resolvia" porque a segunda extração terminava antes do clique.

O `compactar()` agora monta o ZIP entrada a entrada e empurra todo `.exe` para
o fim. Ver o ícone passou a significar que dá para clicar. Há teste para isso
em `teste_importador.py` ("ordem das entradas no pacote publicado").

Use `--dry-run` para revisar sem enviar, e `--obrigatoria` para uma correção
crítica que não deve ser adiada.

#### Canal de teste: `--teste`

Publicar uma versão aqui chega a todo mundo, porque o app se atualiza sozinho.
Para provar uma versão antes disso existe `--teste`:

```
python publicar_versao.py --teste --notas "experimento de fluidez"
```

Ele muda duas coisas, e as duas importam por motivos diferentes:

- A release sai marcada como **pré-lançamento**. O GitHub não serve
  pré-lançamentos em `/releases/latest/download`, então o link fixo do README
  continua entregando a versão estável.
- A versão **não é registrada** em `app_versoes`. É esse registro que faz o app
  instalado ver uma versão nova e se oferecer para atualizar; sem ele, nenhuma
  máquina é tocada.

Perder qualquer uma das duas manda a versão em prova para o time inteiro, e por
isso as duas têm teste — inclusive um que olha a árvore do `publicar_versao.py`
e não o texto: trocar `if args.teste:` por `if False:` deixa a letra quase
igual e faz o registro voltar a acontecer.

Quem vai testar usa a URL com a tag, que aparece no fim da publicação. Aprovada,
publique de novo **sem** `--teste` para liberar ao time.

Promover de volta mexe em **dois** campos da release, e o GitHub não deduz um
do outro:

| Campo | O que ele governa |
| --- | --- |
| `prerelease: false` | a release deixa de ser marcada como prévia |
| `make_latest: "true"` | é ela que `/releases/latest/download` passa a servir |

Na 37.8 só o primeiro foi enviado, e o resultado foi o pior dos dois mundos: a
versão ficou registrada em `app_versoes` — então quem já tinha o app atualizou —
enquanto o link do README continuou entregando a 37.7 para quem baixasse do
zero. Duas versões em campo ao mesmo tempo, sem nada na tela dizendo isso.
Hoje os dois campos vão juntos, e há teste para o segundo.

### Quem está na 35.1 ou 35.2 precisa baixar à mão

Aquelas versões distribuíam um `.exe` solto e o atualizador delas só sabe
substituir um arquivo. A 35.3 é uma pasta: elas não conseguem instalá-la, e a
35.1 nem sequer conseguia se atualizar (o script de troca dela falhava em
silêncio). Quem já tiver uma delas deve baixar o ZIP pelo link acima uma vez;
da 35.3 em diante a atualização automática funciona sozinha.

Os dados não se perdem nessa transição: na primeira abertura a 35.3 procura os
JSONs ao lado do executável antigo e os copia para `%LOCALAPPDATA%\FOTUS`.

### O repositório é público: o que nunca pode entrar

Este repositório tem o código, não os dados. Ficam de fora, pelo `.gitignore`:

- `db_transportadoras*.json`, `db_historico.json`, `db_auditoria_hist.json` e
  `db_config_times.json` — contatos de transportadoras, e-mails do time e
  histórico real de entregas;
- `dados_filiais/` e qualquer `.xlsx` — relatórios de tracking das filiais;
- os arquivos EDI **originais** da raiz (`Exemplo arquivo *.TXT` e os PDFs) —
  ver "Os anexos de parametrização não são os arquivos reais";
- `.env` e `db_supabase_config.json` — a URL do projeto Supabase e as chaves;
- os PDFs de **Orientações Obrigatórias de Faturamento** — cada um traz o CNPJ
  completo da unidade, o endereço interno para onde o parceiro manda fatura e
  boleto, e o endereço de EDI. Desde a 37.7 o app os **gera**, e não precisa
  mais deles em disco.

Uma guarda automática fecha a porta por onde esse tipo de dado entra: a suíte
varre todo `.py`, `.md`, `.spec` e `.bat` do projeto e **exige que todo
endereço de e-mail encontrado seja reconhecidamente de mentira** (domínio de
teste, ou usuário genérico tipo `nome@`/`fulano@` num placeholder). Ela não
lista o que é proibido — uma lista publicaria justamente o que existe para
proteger. Faz o contrário: desconfia de tudo que não souber identificar como
fictício, e por isso pega também o endereço que ninguém previu.

Ela já se provou na primeira execução: o comentário que eu havia escrito para
*explicar* a regra trazia um endereço de exemplo com o domínio real, e a
checagem acusou o próprio comentário. Guarda que se contradiz no fonte não é
guarda.

**A URL do Supabase e a chave do aplicativo não aparecem em lugar nenhum do
repositório, de propósito.** Mesmo a chave publishable, que é feita para ser
pública, dá acesso de escrita às tabelas através das políticas de RLS: junto
com a URL, qualquer pessoa poderia gravar na base. As duas são entregues ao
time por canal interno e digitadas uma vez na tela "Supabase" do app.

Antes de publicar qualquer commit, vale conferir:

```bash
git grep -niE "[a-z0-9._%+-]+@[a-z0-9.-]+\.[a-z]{2,}" -- "*.py" "*.md"
git grep -niE "supabase\.co|sb_publishable_|sb_secret_"
```

### Por que a chave de publicação é outra

`app_versoes` e o bucket são **somente leitura** para a chave que acompanha o
executável. Publicar exige a `service_role key`, que fica só com quem faz o
build.

Isso não é formalidade: se a chave do app pudesse escrever em `app_versoes`,
qualquer pessoa de posse do executável conseguiria apontar `url_download` para
um arquivo malicioso, e toda a equipe o baixaria e executaria na abertura
seguinte. Não crie políticas de INSERT ou UPDATE para `anon` nessa tabela.

### Banco

`supabase_schema.sql` é idempotente — rode no SQL Editor a cada mudança de
schema. As tabelas de valor não aceitam DELETE para `anon` de propósito: com a
chave do app ninguém consegue apagar contatos ou histórico.

**A 35.7 acrescentou `tipo` e `data_ref` a `historico_envios`**, mais o UPDATE
que tira o sufixo `(XML CTE)` do nome da transportadora. Rode o arquivo no SQL
Editor — os `UPDATE` de migração precisam disso, porque `anon` não tem (e não
deve ter) permissão de UPDATE nessa tabela. O app funciona dos dois lados:
antes da migração ele detecta a coluna ausente, volta ao formato antigo e lê o
tipo pelo sufixo do nome. Depois da migração, nada muda para quem usa.

### Contatos das transportadoras

A planilha `E-mails Transportadores por Unidade.xlsx` tem uma aba por unidade.
Para reimportar: **Gestão Contatos → Importar planilha por unidade**.

Nome que chega das cargas só vira cadastro novo quando não existe nenhum
igual **depois de normalizado** (caixa, acento e pontuação). Era por isso que
"KR Transportes" e "KR TRANSPORTES" conviviam, uma com contato e outra sem: o
disparo sempre tratou as duas como uma, o cadastro é que não.

Em `transportadoras.emails`, o valor `[UNIDADE REMETENTE]` não é um endereço:
é a marca de "cobrar o time da filial remetente", resolvida pelo app na hora
do envio. Ela foi feita para não ser um e-mail válido — se algum caminho novo
deixá-la escapar para o Outlook, o envio falha na hora em vez de mandar a
cobrança para lugar nenhum em silêncio.

A importação **mescla**: atualiza quem a planilha traz e preserva o que foi
cadastrado à mão. O casamento de nomes é conservador porque o sistema de cargas
escreve a razão social completa onde a planilha usa o nome curto; o que fica
ambíguo não é alterado, apenas listado em `relatorio_importacao_contatos.txt`
para conferência.

### Troca de tela: por que travava

A janela congelava de 5 a 13 segundos ao trocar de tela. Medindo tela a tela,
eram quatro causas, nenhuma delas "o app é pesado":

| Causa | Onde doía | O que mudou |
| --- | --- | --- |
| Regravar 9 MB de JSON idêntico numa pasta sincronizada | Análise de Filiais | `salvar_json` compara antes e não grava se não mudou |
| Rebaixar todas as filiais do banco a cada abertura | Análise de Filiais | `filiais_do_banco` guarda por `VALIDADE_FILIAIS` segundos |
| Sincronizar o Supabase ao abrir a tela | Contatos, Contabilização | `sincronizar_contatos_e_historico(forcar=False)` respeita `VALIDADE_SINC` |
| Tabela de 80 linhas feita de `CTkLabel` | Contabilização, Entregas, Auditoria | as células viraram `tk.Label` |

O ganho medido, melhor tempo de cada tela, uma volta pelas onze telas:

> Medição de **outubro de 2026**, quando o app tinha onze telas. A Análise de
> Filiais e a Auditoria citadas aqui saíram na 36.9; o registro fica porque as
> quatro causas valem para as telas que ficaram.

| | 35.8 | 35.9 |
| --- | --- | --- |
| Análise de Filiais | 12,72s | 1,51s |
| Gestão de Contatos | 5,78s | 3,32s |
| Contabilização | 5,01s | 2,17s |
| **volta inteira** | **25,6s** | **11,8s** |

#### Por que `tk.Label` e não `CTkLabel` nas tabelas

Um `CTkLabel` é, por dentro, três widgets do tkinter: moldura, tela de desenho
e rótulo. Uma tabela de 80 linhas × 7 colunas vira quase dois mil widgets, que
o Windows leva segundos para criar e mais ainda para destruir — e destruir é o
custo que aparece na troca de tela seguinte. A Contabilização caiu de 2319 para
975 widgets, e sair dela de 5,17s para 2,45s.

A troca é segura **porque esta tela não usa nada do CustomTkinter numa célula
de texto**: o tema está fixo em claro, as cores são hexadecimais fixas e as
fontes são tuplas comuns. O que o CustomTkinter fazia sozinho e precisou ser
feito à mão é a ampliação do Windows (125%, 150%): é o que `App.px()` resolve.
Sem ela as tabelas encolheriam em telas ampliadas. A altura da linha é imposta
pela grade (`ALTURA_CELULA`), não pelo texto, para a tabela não ficar mais
apertada do que sempre foi — conferido pixel a pixel contra a versão anterior.

#### O que continua indo ao banco sempre

A validade de `VALIDADE_SINC` vale **só para abrir tela**. Todo caminho que
precisa do dado quentinho chama `sincronizar_contatos_e_historico()` sem
parâmetro e continua baixando tudo: os cinco disparos (cobrança em lote e
individual, preventivo em lote e individual, XML), o botão "Atualizar do
banco" da Contabilização, o cadastro de uma
transportadora nova e a tela de configuração do Supabase. Isso importa porque
a trava que impede cobrar a mesma transportadora duas vezes no mesmo dia lê o
histórico compartilhado: se ele viesse de um cache, duas máquinas poderiam
disparar em duplicidade.

Quando a rede está fora do ar, a hora da tentativa é marcada do mesmo jeito.
Sem isso cada troca de tela esperaria o tempo limite de novo.

#### Montar fora da tela (37.8)

Sobrou uma quinta causa, que só apareceu ao medir de novo em dezembro: a
**Parametrização de EDI levava de 6 a 11 segundos**, e 70% disso era um único
método rodando 60 vezes — `_menu_sistema`, que cria um `CTkOptionMenu` por
linha da prévia.

O estranho é que 60 `CTkOptionMenu` criados num quadro vazio custam 0,96s. Na
tela, custavam 9,58s. A diferença não está no widget, está em **onde** ele
entra: cada widget inserido num container visível faz o Tk remedir tudo que já
está ali, e dentro de um `CTkScrollableFrame` a área de rolagem é refeita a
cada vez. Medido isoladamente, o mesmo conteúdo custa 4,4× mais num scrollable
do que num frame comum.

`App.montagem_rapida` tira o trecho da tela, deixa a montagem acontecer e o
devolve no fim. O conteúdo é idêntico; o que muda é o número de recálculos, de
um por widget para um no final.

| Tela | antes | depois |
| --- | --- | --- |
| Parametrização de EDI | 6,44s | **1,63s** |

As demais telas já abriam abaixo de 1s e ficaram dentro do ruído de medição —
nem melhora nem piora detectável. O ganho é de uma tela só, que era justamente
a que travava.

Duas tentativas foram medidas e descartadas, e ficam registradas porque as duas
pareciam melhores no papel:

- **Mexer nos `<Configure>` internos do CustomTkinter** para suspender o
  recálculo: ficou 31% mais lento, além de depender da tripa do widget.
- **Esconder a área de conteúdo inteira** em vez do trecho: em laboratório
  pareceu a melhor opção (0,93s contra 1,44s), e no app foi a pior de todas —
  devolver o painel obriga o Tk a remedir tudo que está nele, gráficos
  inclusive, e a Parametrização saltou de 2,7s para 11,2s. **O recorte pequeno
  ganha por ser pequeno.** Medir em laboratório não substituiu medir no app.

#### Pausa entre envios, sem congelar (37.8)

Os disparos esperam cinco segundos entre um e-mail e outro, para o Outlook não
receber tudo em rajada. A espera era um `time.sleep(5)` puro, que para o laço
de eventos do Tk: num lote de dez e-mails, eram cinquenta segundos de janela
branca e "não respondendo" — bem no momento em que a pessoa mais quer ver o
andamento. `App.respiro` espera o mesmo tanto, fatiado de 50 em 50ms, e a cada
fatia a interface processa o que está na fila.

Essa pausa roda **dentro do `try` de cada envio**, e isso tem uma consequência
que custou uma falha para aprender: o que estourar ali cai no `except` do laço
e aborta o lote. A primeira versão usava `time.monotonic()`, que o ambiente de
ensaio não fornece, e **só o primeiro e-mail de dois saía** — sem erro visível,
a filial seguinte simplesmente ficava sem cobrança. Hoje cada fatia é
protegida: uma pausa que dá errado não cancela um disparo. Há teste para isso.

#### Medir uma tela de cada vez

As primeiras medições desta leva diziam que `show_painel` tinha piorado 77% —
numa tela em que nada foi tocado. Abrir as onze telas no mesmo processo
contamina a medida: cada uma deixa resíduo e as seguintes pagam por ele. Os
números acima vêm de **um processo por tela**, com o app recém-aberto, mediana
de três execuções. Medir errado é pior do que não medir: o primeiro número
mandava consertar uma tela que estava boa.

#### Gráficos da Contabilização

Os quatro gráficos custam cerca de 0,7s cada. Eles são desenhados em
`after_idle`, depois que a tela já apareceu: o cartão entra na grade no lugar e
no tamanho certos, e só o desenho de dentro fica para o instante seguinte. O
resultado final é idêntico; o que sai é o congelamento. Se o usuário trocar de
tela antes do desenho sair, `winfo_exists()` cancela o trabalho.

### Comprovantes de entrega: por que um documento não é cobrado duas vezes

A chave de um documento é `NOME NORMALIZADO|NÚMERO DO CT-e`, em
[comprovantes.py](comprovantes.py). As duas metades existem por um motivo
medido, não por precaução:

- **O número sozinho não basta.** O CT-e é sequencial de cada transportadora,
  então duas empresas têm o CT-e 1234 ao mesmo tempo. Cobrar pelo número
  apagaria a cobrança de uma delas.
- **O zero à esquerda cai.** A mesma planilha traz `01234` numa exportação e
  `1234` na seguinte, conforme a coluna venha como texto ou como número. Sem
  isso o mesmo canhoto seria pedido de novo toda semana.
- **O nome é normalizado.** "BRASPRESS" e "Braspress " são a mesma empresa e
  precisam receber um e-mail só. É a mesma lição do cadastro, onde
  "KR Transportes" e "KR TRANSPORTES" conviviam.

A unidade **não** entra na chave: ela é consequência do CT-e, não parte da
identidade. Uma planilha que resolva a unidade de outro jeito na semana
seguinte faria o mesmo documento ser cobrado de novo.

O registro é gravado **depois** do envio, nunca antes. Marcar antes faria uma
falha do Outlook esconder a cobrança para sempre, porque a leva seguinte
pularia documentos que nunca foram pedidos. O preço dessa ordem é o inverso: se
o Outlook enviar e a gravação falhar, o canhoto é pedido de novo — o que
incomoda, mas não perde nada.

**E só é marcado o que realmente saiu.** `dividir_por_destino` separa as linhas
de um grupo por destinatário resolvido, e cada lote é enviado e marcado por
conta própria. A unidade sem contato volta num lote de destino vazio, que não
gera e-mail nem registro: esses documentos seguem pendentes. Essa era a falha
grave da 36.2 — um único `unidades[0]` decidia o destinatário do grupo inteiro,
e os CT-e das demais unidades eram marcados como cobrados sem nunca terem sido
pedidos a ninguém.

O agrupamento é pelo **conjunto de endereços**, não pelo texto do cadastro:
`"a@x; b@x"` e `"B@X;a@x"` são o mesmo destino e rendem um e-mail só. Sem isso,
caprichos de digitação do cadastro multiplicariam a mensagem.

### Um sistema por transportadora

Eram duas caixas independentes — "Usa SSW" e "Usa ROUTECH" — e dava para marcar
as duas, combinação que nunca quis dizer nada. Viraram **uma coluna só**, com
quatro valores:

| Sistema | Instruções de parametrização | Time do SSW em cópia | Entra no disparo |
|---|---|---|---|
| SSW | sim, texto para o responsável pelo SSW | sim | sim |
| Próprio | sim, texto para a TI da transportadora | **não** | sim |
| ROUTECH | não — já anexam o canhoto por lá | não | não |
| Nenhum | não | não | sim |

"Próprio" é a transportadora que não usa SSW nem o nosso ROUTECH. O e-mail leva
os mesmos dados de integração e o mesmo destaque do código 61, mas pede que
**acionem o time de TI interno** — quem parametriza do outro lado é a TI deles,
e o time do SSW não tem o que fazer num assunto que não é do SSW.

Tudo vive em `config_app`, que já é chave/valor: a chave nova é
`sistema_transp:<nome normalizado>`.

#### Ninguém precisou ser remarcado

As 34 transportadoras já configuradas continuam valendo. `sistema_da_transportadora()`
lê a chave nova e, **faltando ela**, deduz das duas marcas antigas. E `marcar_sistema()`
escreve as três chaves em espelho: uma máquina que ainda não atualizou lê apenas
`ssw_transp`/`routech_transp`, e sem isso a transportadora apareceria lá como se
não usasse sistema nenhum. ("Próprio" não tem equivalente antigo — na versão
anterior ela fica sem instrução, que é o comportamento daquela versão.)

**Ausente é diferente de vazio**, e confundir os dois custou caro: `""` é o valor
de "Nenhum", escolhido à mão, e precisa vencer a marca antiga; chave que nunca
existiu é que cai no formato anterior. Como `ROTULO_SISTEMA` tem `""` entre as
chaves, um `valor in ROTULO_SISTEMA` cru dava verdadeiro para quem não tinha a
coluna nova — **toda** transportadora ainda não remarcada responderia "nenhum", e
as 34 perderiam a marcação de uma vez. O teste pegou antes de publicar, e a
verificação final rodou o código novo sobre o banco de produção: 22 SSW e 12
ROUTECH, os mesmos de antes.

Desligar grava `""`, não apaga a linha: `config_app` também não aceita DELETE.

O código da ocorrência fica em `OCOREN_COMPROVANTE` / `OCOREN_COMPROVANTE_DESCRICAO`,
não digitado dentro do HTML — o dia em que ele mudar, muda-se um lugar só. Há
teste de mutação para isso: trocar a constante tem de trocar o e-mail, e não
pode sobrar vestígio do valor antigo.

O destaque usa a classe `.destaque` do `ESTILO_EMAIL`: fundo chapado e barra
lateral, sem sombra nem borda arredondada. O Outlook renderiza HTML pelo motor
do **Word**, que ignora quase tudo que não seja cor de fundo, borda simples e
padding. A suíte confere que a classe existe no molde — renomeá-la de um lado
só faria a caixa perder o destaque sem nada falhar.

### Todas as unidades numa importação só

Até a 37.5 a filial de uma carga era decidida pelo **primeiro remetente** que
casasse com o mapa de CNPJ, e a planilha inteira ia para ela. Enquanto o fluxo
foi "exportar a planilha de uma unidade, importar, disparar, repetir", isso
bastou. Mas cobrava um preço silencioso: numa exportação com duas unidades
dentro, as linhas da segunda eram gravadas sob a filial da primeira. A
cobrança saía com o nome da unidade errada, o time errado em cópia e o
registro na unidade errada — e nada na tela denunciava.

Desde a 37.6 a unidade é decidida **linha a linha**, em
[`carga_unidades.py`](carga_unidades.py). O critério é o mesmo que a tela de
Entregas do Dia já usava (`relatorio_entregas.resolver_unidade`): CNPJ do
remetente primeiro, sigla da UF como segunda tentativa. Um critério só para o
app inteiro, em vez de dois que divergem.

O que muda em cada tela:

| Tela | Antes | Agora |
| --- | --- | --- |
| Painel de Disparo | um arquivo, uma filial | várias planilhas, um e-mail por unidade |
| Gestão Preventiva | filial em foco no topo | unidade da própria linha |
| Cobrança XML CTE | um arquivo, filial do 1º remetente | várias planilhas, uma cobrança por unidade |
| Comprovantes | um e-mail por destinatário | um por destinatário **e** por unidade |

A linha que não casa com nenhuma unidade **não é descartada**: vai para o
grupo `Geral (Sem CNPJ)`, que aparece sempre por último na lista e é contado à
parte no rodapé. Sumir da cobrança seria pior do que aparecer num grupo que
pede conferência — e por isso o grupo vai por último mesmo quando é a maior
fatia da carga, para a tela não abrir justamente no que ninguém deveria
cobrar.

Cada fatia carrega a marca `__unidade__`, gravada no cache e no banco. É ela
que o disparo lê para saber de onde veio a linha, sem refazer a conta — e é
por isso que recarregar uma filial pelo menu continua funcionando igual.

**A filial em foco no topo do app não manda mais em nada no disparo.** Ela
serve só aos campos que ainda falam de uma unidade. Quem decide é a marca da
linha. A suíte cobra isso: nenhum dos seis disparos pode mencionar
`self.filial_atual`.

#### Por que os comprovantes também passaram a separar

A tela de Comprovantes já mandava um e-mail por destinatário distinto, então
uma transportadora com equipe própria em cada filial já recebia dois. O que
faltava era o caso do **contato único**: duas unidades com o mesmo e-mail
cadastrado recebiam um e-mail só, com tudo junto.

Parecia economia, mas quebrava a contabilização. O registro guarda uma filial
só (`unidades[0]`), então o envio que cobria ES e GO entrava como ES — e GO
ficava como se nunca tivesse cobrado, inclusive para a trava de disparo
repetido no dia. `comprovantes.dividir_por_destino` ganhou
`por_unidade=True`, usado pelo disparo; sem o parâmetro a função continua
agrupando como antes, que é o que os testes antigos exercitam.

### A cobrança de XML tem filial própria

A tela de XML CTE detecta a filial **na própria planilha** (`self.filial_xml`),
e ela não precisa coincidir com a filial escolhida no topo do app
(`self.filial_atual`). O assunto do e-mail e a busca de contatos já usavam a
filial da planilha; só o registro na Contabilização não, porque
`registrar_historico` caía no padrão `self.filial_atual`.

O efeito era silencioso: carregar uma planilha de GO com SP em foco jogava
todos os disparos de XML para SP na Contabilização. Nada falhava, e o número
por unidade ficava errado. Corrigido na 36.5, nos dois disparos da tela.

Vale como regra geral: **tela com filial própria tem de passar `filial=`
explicitamente** ao registrar o histórico.

Desde a 37.6 a tela não tem mais *uma* filial própria: tem quantas a carga
trouxer (`self.dfs_xml`). `self.filial_xml` continua existindo, mas só como a
maior fatia, para os campos da tela; o disparo percorre `fatias_xml()`. A
cópia passou a sair do cadastro pela mesma razão da cobrança de atraso: o
campo da tela é preenchido uma vez, na importação, e com várias unidades
carregadas ele mostra o time de uma só.

### Compatibilidade do histórico: dois eixos, não um

`historico_envios` ganhou colunas em momentos diferentes: `tipo` e `data_ref` na
35.7, `destinatarios` na 36.4. O app tenta o formato mais completo e desce um
degrau de cada vez, guardando o resultado em **dois sinalizadores separados** —
`historico_estendido` e `destinatarios_ok`.

Tratá-los como um só tinha um custo concreto: uma base com `tipo` mas sem
`destinatarios` — o estado de qualquer instalação entre a 35.7 e a migração da
36.4 — cairia direto para o formato mais antigo e **perderia o tipo junto**. A
Contabilização deixaria de separar "Comprovante de entrega" das demais
cobranças, sem erro visível.

Cada degrau só desce quando o erro é "essa coluna não existe" (`42703` no
SELECT, `PGRST204` no INSERT). Diante de queda de rede a operação para ali:
repetir dobraria a espera, concluiria que o banco não tem colunas que ele tem
e, num INSERT, poderia gravar o disparo duas vezes.

A tabela `comprovantes_solicitados` não aceita DELETE, como as demais: apagar
um registro faria o canhoto já cobrado voltar para a próxima leva. A consulta
corta em `VALIDADE_COMPROVANTES` (120 dias) de data de entrega, mais do que a
maior janela da tela, para não crescer sem limite.

### A atualização nunca deixa a máquina sem aplicativo

Em dezembro de 2026 o antivírus corporativo removeu o executável recém-baixado
numa máquina do time — o pacote tem milhares de arquivos de apoio, então a
pasta continuava lá, só sem o `.exe`.

O `_atualizar_rpa.bat` daquela época fazia três movimentos em sequência: renomear
a instalação atual para `.anterior`, mover a nova para o lugar e **apagar a
`.anterior`**. Nenhum deles conferia se o executável tinha sobrevivido. Com o
antivírus no meio do caminho, o resultado seria a máquina sem versão nenhuma —
e sem o que restaurar.

A partir da 36.6 a troca só avança com o executável em mãos:

| Momento | Conferência | Se falhar |
| --- | --- | --- |
| Antes de tocar na instalação | o pacote baixado tem o `.exe`? | cancela; **nada** é alterado |
| Logo após a troca | o `.exe` está no lugar novo? | restaura a versão anterior |
| Depois de restaurar | o `.exe` voltou? | avisa e aponta o log, em vez de fingir que deu certo |

A limpeza da `.anterior` ficou **depois** da segunda conferência: é a única cópia
boa que existe na máquina enquanto a troca acontece.

Restaurar exige tirar da frente a pasta nova que ocupou o lugar — mas só quando
a `.anterior` está ali para voltar. Invertida, a ordem transformaria um erro de
disco em perda das duas versões.

Os três casos rodam de verdade em `teste_importador.py`: o `cmd.exe` executa o
`.bat` gerado sobre uma instalação de mentira, com o `where.exe` do Windows no
papel de executável. A remoção pelo antivírus não é reproduzível sob encomenda,
então o caso correspondente injeta um `del` no script logo após a troca — o que
está sob teste é o bloco de restauração, que é o código novo.

Reverter qualquer uma das três guardas faz a suíte acusar entre quatro e cinco
checagens. Foi esse teste de mutação que revelou outro defeito, este na própria
suíte: as checagens de ordem usavam `texto.index`, que **estoura** quando a
âncora some e interrompe tudo que vem depois. Agora passam por `vem_antes()`,
que trata âncora ausente como falha, não como acidente.

### Texto de cartão quebra na largura real, não num número

As legendas dos cartões não quebravam linha, e as que quebravam usavam um
`wraplength=px(900)` copiado de tela em tela. Os dois jeitos cortavam: o
mesmo cartão mede 600px na coluna da Gestão de Contatos e 1300px numa tela
inteira, então um número fixo ora sobra, ora estoura a borda — e a frase
terminava no meio de uma palavra, sem nada indicando que faltava texto.

`quebrar_na_largura(rotulo)` liga a quebra ao `<Configure>` do pai, e só
reconfigura quando o valor muda: configurar a cada evento realimenta o
próprio `<Configure>` e a tela entra em laço.

Isso não resolve cartão que fica mais largo que a janela — na Parametrização,
o seletor das três modalidades estica o cartão para 1497px, e numa janela
menor que isso o texto some na borda mesmo com a quebra certa. Em tela cheia,
que é como o time usa, cabe.

### A cópia da cobrança sai do cadastro, não do campo da tela

Relatado em 18/12/2026: *"não está disparando para novos integrantes e e-mails
das filiais, mesmo sincronizando novamente o banco"*.

A sincronização estava certa. Comparando o banco com a instalação real
(`%LOCALAPPDATA%\FOTUS`, não a pasta do projeto — rodando pelo `.exe` os dados
moram lá), os times das oito filiais e os 240 contatos batiam, sem nada
faltando.

O problema era **de onde cada disparo tira a cópia**:

| Disparo | Fonte da cópia | Pegava integrante novo? |
| --- | --- | --- |
| Preventivo | `config_times`, no envio | sim |
| Comprovante | `emails_do_time()`, no envio | sim |
| **Atraso (lote e individual)** | **texto do campo da tela** | **não** |

O campo é preenchido uma vez, quando a tela monta ou a planilha entra. Quem
fosse cadastrado depois ficava de fora — e, como `acao_disparar` sincroniza
com o banco antes de enviar, o dado novo chegava a `config_times` e mesmo
assim não ia para o e-mail. Daí o relato: sincronizar não adiantava.

Agora os dois disparos de atraso usam `copia_da_cobranca()`, que lê o time do
cadastro **na hora do envio** e soma o que estiver digitado no campo, sem
repetir ninguém (a comparação ignora caixa). Tirar alguém da cópia se faz na
Gestão de Contatos, que é a fonte — não apagando do campo.

O seletor de filial do passo 2 nunca foi lido por ninguém: trocar a filial ali
não mudava a cópia nem o disparo, e dava a entender que mudava. Agora ele traz
o time da filial escolhida para o campo. O time da filial **da planilha** entra
em cópia de qualquer forma, no envio.

#### O rastro deixou de ser só do comprovante

Foi essa pergunta — "para quem este e-mail foi?" — que abriu o diagnóstico, e
só a cobrança de comprovante sabia responder: dos 548 disparos no histórico,
12 tinham destinatário registrado, todos de comprovante.

Os seis disparos (atraso, preventivo e XML, em lote e individuais) agora
gravam `destinatarios` no histórico, e a coluna **Enviado para** da
Contabilização passa a valer para todos. Registro antigo continua aparecendo
como `não registrado`, sem fingir que não teve envio.

### A suíte confere assinatura de chamada

A tela de Entregas do Dia passou **onze dias sem gerar imagem** e nada
acusou. O motivo: `_linha_grade` ganhou o parâmetro `respiro`, duas das três
chamadas foram atualizadas e a terceira — a que monta a prévia das entregas —
ficou para trás. O `TypeError` só acontece quando a tabela monta, isto é, com
planilha carregada, que é exatamente o que nenhum teste de módulo alcança. A
tela abria normal, o resumo não aparecia, o botão de gerar continuava
desativado, e o sintoma chegou como "não gera as imagens".

Agora a suíte varre, pelo `ast`, toda chamada `self.x(...)` da classe da
tela, toda chamada interna dos módulos puros e as chamadas que a tela faz aos
módulos (`fin.`, `rel_entregas.`, `contab.`), conferindo contagem de
argumentos e nome de argumento nomeado. É barato — nada é executado — e pega
a classe inteira de erro que uma refatoração espalha sem querer: argumento a
menos, argumento a mais, nome que não existe.

O que ela não pega: chamada por `getattr`, `*args` e `**kwargs` explodidos na
chamada. Esses casos são pulados de propósito, para não inventar falha onde
não dá para saber.

### Os testes recortam o fonte pelo `ast`, não por texto

29 blocos liam um método assim: acha `"def nome"`, corta até o `"def"` seguinte.
Isso quebra quando alguém renomeia, remove ou **reordena** um método — e um
teste que estoura não falha: ele interrompe a suíte e esconde todas as checagens
seguintes. Foi assim que, no teste de mutação do atualizador, duas mutações
pareceram cobertas por uma checagem só.

Agora passam por `corpo_metodo()` (ou `corpo_metodo_de()`, para os outros
arquivos), que recorta pelo `ast`. Nome que não existe devolve vazio: a checagem
falha como falha, sem derrubar o resto.

A troca também tornou os recortes **exatos**, e isso revelou testes que contavam
ocorrências num bloco maior do que o método que diziam medir — ajustados para
somar explicitamente os métodos que cobrem.

### Escolher quem vai ser cobrado

Pedido em 18/12/2026: seleção manual de qual transportadora cobrar. Vale para
os três disparos em lote — **atraso, preventivo e XML CTE**.

Em vez de três listas de marcação nas três telas, que têm layouts bem
diferentes, é uma janela só, aberta ao clicar em disparar:

```
Cobrança de atraso: quem vai ser cobrado
5 de 5 transportadora(s) · 28 nota(s)

  [x]  ALFA CARGAS           12   ok
  [x]  BETA TRANSPORTES       7   ok
  [x]  DELTA EXPRESSO         5   ok
  [x]  EPSILON RODOVIARIO     1   ok
  [x]  GAMA LOGISTICA         3   sem e-mail

  [Marcar todas] [Desmarcar todas]      [Cancelar] [Disparar]
```

Decisões que valem registrar:

- **Todas começam marcadas.** O caso comum é cobrar todo mundo; a escolha
  existe para *tirar* quem não deve receber hoje.
- **A lista é alfabética**, não na ordem da planilha — ela serve para procurar
  um nome e desmarcar, e a ordem da planilha muda a cada importação.
- **Quem está sem e-mail cadastrado aparece em vermelho**, mas continua
  marcado: a janela informa, não decide por você.
- **Cancelar devolve `None` e nada é enviado.** Sem ninguém marcado o botão de
  disparar fica desligado — não existe clique que pareça enviar e não envie.
- A janela **substitui a confirmação** que o preventivo e o XML já tinham. O
  disparo de atraso em lote não tinha nenhuma: o clique saía para todo mundo
  na hora.

#### Um defeito que só aparece executando

A coluna da caixa de marcação usa âncora `"center"`. Em célula de texto a
âncora vai para o `Label` e `"center"` é válido; no caminho de `widgets`, ela
virava `sticky` do `grid`, que só entende `n/e/s/w` — e derrubava a janela
inteira com `TclError`. Nenhum teste estrutural pegaria isso; a janela aberta
de verdade pegou na primeira tentativa. `linha_tabela()` agora traduz
`"center"` para `""`, que no grid é exatamente "não grudar em lado nenhum".


### Quatro telas a menos

Pedido em 18/12/2026: o time não usava **Relatório Gerencial**, **Análise de
Filiais**, **Detalhes SLA** e **Auditoria**. Saíram as quatro, e com elas tudo
o que só existia para alimentá-las — 1.027 linhas no total.

O que cada tela levou junto:

| Tela | O que saiu junto |
| --- | --- |
| Relatório Gerencial | `show_dashboard*`, os gráficos de barras, o filtro de período e `var_dash_view` |
| Análise de Filiais | a importação em lote de planilhas, `filiais_do_banco`, `VALIDADE_FILIAIS` e `SupabaseSync.carregar_todas_filiais` |
| Detalhes SLA | `render_lista_sla` e `upd_sla` |
| Auditoria | a conferência de divergências no upload, `db_auditoria_hist.json`, o e-mail ao time interno e `gerar_html_auditoria` |

Exportar Excel e Gerar Relatório (o HTML para celular) só tinham botão dentro
das duas primeiras telas; saíram junto, por decisão explícita. Entregas do Dia
continua gerando seus próprios relatórios e imagens.

#### O que o corte não mudou

- **A importação de planilha continua igual**, menos a conferência de
  divergências. O que ela produzia não era lido por ninguém depois que a tela
  saiu: alimentava uma lista e um arquivo que só a Auditoria abria.
- **"Filial em foco" continua valendo.** Ele preenche `df_atual`, que o Painel
  de Disparo e a Gestão Preventiva usam. O que mudou é que, ao escolher uma
  filial, o app carrega os dados e para por aí — antes ele pulava para o
  Relatório Gerencial, que não existe mais.
- **O `.exe` não encolhe.** O matplotlib continua no pacote por causa dos
  gráficos da Contabilização, e é ele que pesa. O ganho é de código e de menu,
  não de megabytes.

#### Como as dependências foram achadas

Apagar `show_dashboard` e rodar o app não prova nada: um método órfão só
estoura quando alguém clica nele. O mapa saiu do `ast`, montando o grafo de
chamadas de `AppLogistica`, podando as arestas que levam às quatro telas e
listando quem ficou inalcançável a partir de `__init__`.

A primeira rodada desse mapa deu **zero métodos órfãos** — resposta errada, e
sem a poda das arestas era o que tinha de dar: `trocar_contexto` chamava
`show_dashboard`, então a tela inteira continuava "alcançável" por um caminho
que também ia sumir.

Depois do corte, um segundo passe procurou `self.X` lido que não é atribuído
em lugar nenhum nem é método da classe. Ele achou uma chamada a
`invalidar_filiais_do_banco()` que tinha ficado em
`_salvar_filial_cache_e_supabase` — `AttributeError` na importação de qualquer
planilha, o caminho mais usado do app. Nenhum teste da suíte pegaria: é um
método que ninguém testa chamando um método que deixou de existir.

### A tela de Parametrização

Pedido em 18/12/2026. As outras telas cobram sintoma: a carga atrasou, o
canhoto não chegou, o CT-e não foi emitido. Quase sempre a causa é a mesma —
a transportadora não lança as ocorrências que o nosso TMS espera, ou lança sob
código errado. Esta tela cobra a causa.

Três modalidades, no mesmo e-mail-base:

| Modalidade | Para quem | O que sai em negrito |
| --- | --- | --- |
| Geral (transportador novo) | quem acabou de entrar | os quatro marcos: `0`, `98`, `1`, `61` |
| Parametrização de Comprovantes | entrega mas não manda o canhoto | só o `61` |
| Parametrização de Baixa de Entregas | entrega e a carga segue "em trânsito" | `0`, `96`, `48`, `98`, `97`, `1` |

**A tabela inteira sai nas três.** Quem vai mexer na parametrização prefere
fazer tudo de uma vez a ser chamado de novo daqui a um mês pelo código
seguinte. O que muda é o texto de abertura e o negrito.

Os sete códigos vieram da *Lista de Ocorrências SSW* da própria operação e
foram conferidos contra os arquivos OCOREN de exemplo: lá, o registro `342`
traz `00` quando a transportadora autoriza o CT-e e `01` quando entrega — o
que confirma que o `00` é mesmo o marco de emissão, e não um código de
abertura genérico.

#### Dois dígitos, sempre — e a planilha anexa atrapalha

O código vai **sempre com dois dígitos**: `00`, `01`, `48`, `61`. Não é
preferência de formatação, é o layout: no registro OEN do OCOREN o campo
*Código de Ocorrência na Entrega* é numérico de duas posições e obrigatório
(campo 5, coluna 29), e o nosso TMS lê a ocorrência nessa largura fixa.
Enviada como `1`, a entrega não recebe baixa, a carga segue sem movimentação
e a cobrança de atraso continua saindo com a carga já entregue.

A armadilha está no próprio anexo. A *Lista de Ocorrências SSW* lista os
números de referência **sem o zero à esquerda** (`0`, `1`, `2`), e foi dali
que a tabela do e-mail saiu errada na primeira versão — o e-mail pedia `1`
onde o arquivo exige `01`. Como a planilha continua anexada, corrigir só a
tabela não bastava: o anexo desmentiria o corpo, e quem recebe segue o anexo.
Por isso o aviso destacado explica a diferença em vez de ignorá-la.

A largura mora em `LARGURA_CODIGO_OCOREN`, e o teste varre os arquivos de
exemplo exigindo que todo código tenha exatamente dois dígitos e esteja entre
os que o e-mail explica.

#### O texto muda conforme o sistema, e são quatro casos

A mesma marcação da tela de Comprovantes (`sistema_transp:`) decide o texto:

- **SSW** — pede que o responsável atualize a parametrização de envio, e põe
  o time do SSW em cópia;
- **Próprio** — pede que acionem a TI interna, **sem** o time do SSW em
  cópia: quem vai mexer é a TI da transportadora, e o time do SSW não tem o
  que fazer num assunto que não é do SSW;
- **ROUTECH** — não recebe URL, token nem CNPJ. O ROUTECH já se comunica com
  o nosso sistema; o que falta é o lançamento no código certo, e mandar dados
  de parametrização para quem não precisa deles é ruído;
- **ainda não classificado** — recebe os dois caminhos no mesmo parágrafo. É
  o caso comum em "transportador novo": ninguém sabe ainda qual sistema a
  empresa usa, e presumir erra metade das vezes.

#### A janela de escolha abre ao contrário

As três cobranças abrem com todas marcadas; a parametrização abre com
**nenhuma**. Não é inconsistência: numa cobrança a lista já veio recortada
pela planilha do dia — são as transportadoras com pendência, o caso comum é
cobrar todas e a escolha existe para *tirar* alguém. Aqui a lista é o cadastro
inteiro, quase duzentas empresas, e disparar para todas seria quase sempre
engano. `escolher_transportadoras(marcadas=False)`.

#### O botão de disparo não rola

Nas outras telas o disparo é o último cartão e exige rolagem. Aqui não dava:
a lista do cadastro empurrava o botão para fora da tela, e quem abria a tela
não via o que fazer nela. O botão ficou numa barra fixa, fora da área rolável.

### Os anexos de parametrização não são os arquivos reais

Os sete anexos ficam em `anexos_parametrizacao/` e vão dentro do pacote. Três
deles são exemplos de arquivo EDI, e os originais **não podiam ser
publicados**:

- traziam razão social e CNPJ de uma transportadora real, números de CT-e com
  destino e peso;
- o `DOCCOB` é um arquivo de cobrança: trazia faturas com valor, banco, conta
  e vencimento.

São dois problemas diferentes, e o segundo é pior que o primeiro. O
repositório é público e **o ZIP da release também** — qualquer um baixa. E,
mesmo que não fossem públicos, mandar a fatura de uma transportadora como
"exemplo" para outra transportadora é expor dado de terceiro a um
concorrente.

O que vai publicado tem o mesmo layout, coluna a coluna, com empresa fictícia
(`TRANSPORTADORA EXEMPLO LTDA`, CNPJ `00000000000191`), valores neutros e
datas fixas. **Continuam lá, de propósito**, a razão social e o CNPJ da FOTUS:
é o que a transportadora precisa reconhecer no arquivo, e já eram públicos.

O anexo serve para a TI do outro lado ver **posição de campo** — e para isso o
dado verdadeiro não acrescenta nada.

> A planilha de códigos também carregava **nome e sobrenome de duas pessoas do
> time** nos metadados do arquivo (`creator`, `lastModifiedBy`). Isso iria no
> repositório público e em todo e-mail enviado a transportadora. Foi
> substituído pelo nome da empresa.

Um teste da suíte varre os três arquivos a cada rodada procurando o nome da
transportadora, o CNPJ dela, o banco e as cidades de destino, e confere que o
layout de largura fixa continua de pé. Se alguém repuser o arquivo original
por cima do sanitizado — o caminho mais provável de recaída —, a suíte acusa
antes de a versão ser publicada.

### Ensaiar um e-mail antes de ele sair para alguém

Toda vez que um modelo de e-mail nasce ou muda, a primeira pessoa a vê-lo
pronto era uma transportadora. Erro de português, campo em branco, bloco que
não devia aparecer naquele caso — tudo isso era descoberto depois do envio,
numa mensagem que não dá para recolher.

A tela **Teste de E-mails** (menu FERRAMENTAS) monta qualquer um dos sete
modelos com uma transportadora e notas inventadas e manda só para endereços
digitados ali:

| Passo | O que faz |
| --- | --- |
| 1. Modelo | cobrança de atraso, preventivo, XML, comprovante e as três parametrizações |
| 2. Sistema | finge SSW, próprio, ROUTECH ou nenhum, para ver os quatro textos |
| 3. Destinatários | campo livre, com atalho para puxar o time de cada unidade |

Duas saídas: **Ver prévia sem enviar**, que grava o HTML e abre no navegador,
e **Enviar teste**, que manda pelo Outlook.

Três garantias, e elas são o motivo de a tela existir:

1. **o destinatário sai exclusivamente do campo da tela.** Nenhum endereço de
   transportadora é lido em nenhum ponto desse fluxo — não é uma escolha de
   interface, é o que o código faz, e a suíte quebra se alguém mudar isso;
2. **nada é registrado.** O envio não passa pela Contabilização e não marca
   comprovante como pedido. Sem isso, cada rodada de ensaio inflaria a
   apuração do mês e faria a cobrança de verdade pular documentos;
3. **o assunto vai com `[TESTE]` na frente**, para ninguém confundir com
   cobrança real se a mensagem for encaminhada adiante.

#### A transportadora inventada não pode sobrar no cadastro

O texto do e-mail muda conforme o sistema da transportadora, e essa marca vive
no `config_app`. Para fingir o sistema, a tela grava a marca da transportadora
fictícia **na memória** e a desfaz num `finally` — junto com a filial, que os
geradores usam para assinar o rodapé.

Se ela sobrasse ali, iria para o banco na primeira gravação seguinte e a
`TRANSPORTADORA EXEMPLO LTDA` apareceria nas telas de verdade. O teste que
protege isso não procura a palavra `finally` no fonte: lê o `finalbody` do nó
pelo `ast` e confere que a restauração está **dentro** dele. A diferença não é
preciosismo — na primeira versão do teste, mover a restauração para fora do
`finally` passava calado.

#### O primeiro defeito que ela pegou

No primeiro ensaio, os três e-mails de parametrização abriam em "Vocês passam
a atender a FOTUS Distribuidora Solar" — sem dizer com quem falavam. Os outros
quatro modelos todos cumprimentam pelo nome. A saudação nominal foi
acrescentada, e a suíte passou a cobrar.

### Onde se cadastra cada e-mail

São **quatro** destinos diferentes, e até a 37.7 nada na tela dizia em qual
disparo cada um entra — o relato foi literalmente "é confuso onde cadastrar
cada e-mail financeiro". Dois deles são **nossos** (entram em cópia), dois são
**deles** (o parceiro recebe ou responde):

| # | Onde fica | De quem é | Entra em |
| --- | --- | --- | --- |
| 1 | Gestão de Contatos | **deles** | atraso, preventivo, XML, comprovante |
| 2 | Gestão de Contatos | **nossa** | cópia dos mesmos quatro |
| 3 | Gestão de Contatos | **nossa** | cópia **só** da cobrança de fatura |
| 4 | Gestão de Contatos | **deles** | impresso no anexo de Orientações |
| — | **Cobranças Financeiras** | **deles** | o financeiro do parceiro, que recebe a cobrança de fatura |

A confusão tinha uma causa concreta: os e-mails "financeiros" moram em **duas
telas**. O nosso time financeiro fica na Gestão de Contatos (cartão 3); o
financeiro *do parceiro* fica na coluna "E-mail de cobrança" da tela de
Cobranças Financeiras, porque é cadastrado por raiz de CNPJ enquanto se olha a
planilha. Os cartões agora são numerados e cada um diz, na primeira palavra,
se o endereço é **NÓS** ou **ELES**, e em qual disparo ele entra. O cartão 1
aponta para a outra tela com todas as letras.

O cartão 4 é novo. Os dois campos dele não recebem cópia de nada: são os
endereços que a FOTUS **publica** para o parceiro, e saem impressos no
documento de Orientações. Antes viviam só dentro de um PDF que o time mandava
à mão, um por filial — não havia onde conferir nem como corrigir um endereço
errado sem refazer o arquivo.

### O documento de Orientações, gerado por filial

A cobrança de fatura leva dois anexos: a **relação de CT-e** (o que está
pendente) e as **Orientações Obrigatórias de Faturamento** (como emitir e para
onde mandar). O segundo é por unidade — cada filial tem CNPJ tomador e
endereço de faturamento próprios.

Ele é **gerado na hora**, a cada disparo, por
[`orientacoes_faturamento.py`](orientacoes_faturamento.py). Não há oito PDFs
guardados em lugar nenhum: o CNPJ vem do mapa de filiais e o resto do
cadastro, então um endereço corrigido hoje vale na próxima cobrança, sem
versão nova do aplicativo e sem ninguém reeditar oito arquivos.

**O módulo é o motor, não o documento.** Nada do que a FOTUS combina com os
parceiros mora no código — nem o CNPJ, nem o endereço de faturamento, nem as
regras de fechamento. Tudo vem de `config_app`, pela mesma razão das
credenciais do SSW: o repositório é público e o ZIP da release também. No
fonte fica só a forma: cabeçalho, cores, como uma lista e uma tabela são
desenhadas.

O conteúdo chega como uma lista de blocos (`lista`, `tabela`, `destaque`,
`contatos`). Em `contatos` a linha não traz o endereço, traz a **chave** dele
(`cte`, `edi`); o endereço é resolvido na hora, com o cadastro daquela filial.
É isso que impede o erro mais caro possível aqui: o parceiro de uma filial
receber o endereço de faturamento de outra e mandar o boleto para quem não
paga. A suíte cobra cada linha lendo a própria chave — "pegar o primeiro
endereço que houver" passa numa checagem ingênua e manda o XML para a caixa
de faturamento, que não processa EDI.

Bloco de tipo desconhecido é descartado em silêncio, e JSON quebrado devolve
vazio: o conteúdo é editado por gente, e um documento mal salvo não pode
impedir a cobrança de sair. Quando o endereço de uma linha não está
cadastrado, a linha **não** sai e o log avisa — um documento que diz "mande
para" sem dizer para onde faz o parceiro telefonar perguntando.

#### Acentuação: por que o texto é saneado

As fontes base do PDF cobrem latin-1, que dá conta do português inteiro. O que
elas não têm é a pontuação tipográfica que todo editor insere sozinho:
travessão, aspas curvas, reticências. Como o conteúdo vem digitado por
pessoas, um travessão colado de um e-mail derrubava a geração com
`outside the range of characters supported by the font`.

Embutir uma fonte Unicode resolveria, ao preço de ~700 KB no pacote por causa
de meia dúzia de sinais. Trocar os sinais sai mais barato e não muda o sentido
de nada: `—` vira `-`, `“”` viram `"`. Só o que ainda assim não couber perde o
acento, e só então vira `?` — em português essa terceira etapa não acontece.

### A cobrança de fatura também é por filial

Desde a 37.7 a planilha do financeiro é separada por unidade, como já eram as
outras telas. A coluna que diz qual filial tomou o serviço é `CNPJ/CPF`, e ela
é **opcional**: exportação antiga sem essa coluna vira uma unidade só, como
era antes.

Essa coluna exigiu uma ressalva no teste de privacidade, que proíbe o módulo
de ler qualquer campo com `CPF`, `DESTINAT` ou `RAZAO` no nome. A ressalva está
nomeada uma a uma no teste, e vale porque o número é usado para achar a
unidade e **descartado na mesma linha** — a linha guarda só o *nome* da
filial. Há uma checagem só para isso: se alguém trocar por "guarda o CNPJ e
resolve depois", a planilha passa a reter um documento que pode ser de pessoa
física, e a suíte acusa.

Separar por filial trouxe um defeito junto, que o ensaio pegou: a relação de
CT-e era gravada em disco com o mesmo nome para as duas unidades, e a segunda
sobrescrevia a primeira **antes de o Outlook ler o arquivo** — as duas filiais
podiam cobrar com a planilha de uma delas. O nome do anexo passou a levar a
sigla.

### Cobranças Financeiras: a fatura que trava o fechamento

A cada fechamento o financeiro descobre que uma parte das transportadoras
ainda não mandou a fatura dos CT-e do período — e sem fatura o documento não
é lançado dentro do prazo contábil. A cobrança saía a mão, um e-mail por
parceiro, relendo a planilha do ERP a cada vez.

A tela **Cobranças Financeiras** (menu OPERAÇÃO) importa essa planilha, junta
os CT-e por transportadora e dispara um e-mail para cada uma, com as datas do
fechamento que você preencher.

#### A planilha não foi feita para isto

O arquivo é o relatório "Importação de XML de Notas": 87 colunas, 35 delas
vazias, duas linhas antes dos títulos de verdade e números em ponto
flutuante. Quem lê e normaliza é [cobranca_financeira.py](cobranca_financeira.py),
separado da interface justamente para poder ser testado sem abrir janela.

Três armadilhas desse arquivo, todas com teste:

- **o CNPJ vem como `float`.** `7117654000149.0` perdeu o zero à esquerda, e
  tirar só os caracteres não numéricos transforma isso em `71176540001490` —
  catorze dígitos, CNPJ nenhum. A normalização recompõe antes de formatar;
- **a chave de acesso veio truncada** para `3.2261266806302e+43`. Não dá para
  usar, e por isso o e-mail identifica o documento por CT-e e nota fiscal;
- **a mesma transportadora aparece com vários CNPJs.** No primeiro arquivo
  real, uma transportadora veio com três filiais e outra com quatro. Agrupar
  pelo CNPJ inteiro partiria a cobrança em três e-mails para a mesma empresa.

#### Por que o agrupamento é pela raiz do CNPJ

O nome do parceiro vem da razão social do ERP e não bate com a grafia que a
operação usa: uma empresa que no ERP é `T R X TRANSPORTES LTDA` está no
cadastro de contatos como `TRX`. Dos 18 parceiros do primeiro arquivo real,
**só 3 casavam por nome**. Pior, o mesmo grupo aparece em duas linhas, uma
como `… TRANSPORTES` e outra como `… TRANSPORTES E LOGISTICA`.

A raiz de 8 dígitos do CNPJ é o único identificador estável do arquivo, e dá
o mesmo resultado que o código de matriz do ERP sem depender dele. Os 18
nomes viram 15 transportadoras de verdade.

#### O contato financeiro é outro cadastro

Pelo mesmo motivo — e porque o endereço que recebe cobrança de frete
raramente é o que recebe cobrança de atraso — a tela tem cadastro próprio: a
tabela lista os parceiros da planilha e você digita o e-mail de cada um na
primeira vez. Fica guardado **pela raiz do CNPJ**, então cadastrar uma
transportadora uma vez vale para todas as filiais dela, inclusive as que
aparecerem depois.

Quem não tem e-mail de cobrança é pulado, aparece no log pelo nome e o aviso
diz quantos ficaram de fora. O disparo nunca cobra às cegas.

#### Quem entra em cópia é outro time, não o da operação

A cobrança de atraso vai com o time da unidade em cópia — quem acompanha
entrega. A cobrança de fatura não: quem concilia boleto é o financeiro, e são
outras pessoas, tanto na unidade quanto no time central. Misturar os dois
enchia a cobrança de fatura de gente da operação e deixava de fora justamente
quem precisa ver.

Por isso há uma **segunda estrutura de contatos**, editada na Gestão de
Contatos, no cartão *Time financeiro, em cópia*: um conjunto por filial, mais
um financeiro central que entra em cópia em todas elas. Ela mora no
`config_app`, com a chave prefixada por filial (`financeiro_time:`), e
sincroniza como o resto do cadastro.

O cadastro é lido **na hora do envio**, não quando a tela montou — integrante
cadastrado no meio do fechamento entra na cobrança seguinte sem precisar
reabrir nada. O campo da tela soma a quem já está cadastrado, para incluir
alguém pontualmente, e a linha abaixo dele diz quantos contatos já vêm do
cadastro (a contagem, não os endereços: a lista inteira empurrava a tabela
para baixo). Sem nenhum contato financeiro cadastrado, a tela avisa que a
cobrança sairia sem cópia interna.

#### A relação de CT-e vai anexada, sempre

O corpo do e-mail resume quando a lista passa do limite, mas quem recebe
precisa da relação inteira para conciliar e emitir a fatura — e e-mail não se
filtra nem se soma. Então toda cobrança leva um **`.xlsx` com os documentos
daquele transportador**: CT-e, NF, emissão e valor, com o total ao pé.

O total vai como **número**, não como texto: quem confere soma a coluna, e um
`R$ 1.234,56` escrito à mão não soma. O nome do arquivo leva transportadora e
período, porque o anexo é arquivado no e-mail — dois fechamentos seguidos
chegando como `relacao.xlsx` não dizem qual é qual.

**O que o anexo não leva:** o relatório do ERP traz o nome do destinatário da
carga, muitas vezes pessoa física. Esse dado não tem uso na cobrança da
fatura e não sai da FOTUS num anexo. O teste varre as colunas lidas e os
campos guardados por linha, e acusa se algum campo de destinatário aparecer.

As relações ficam em `relacoes_financeiro/`, dentro da pasta de dados, e não
numa pasta temporária: o Outlook lê o arquivo **depois** do `Send()`, e uma
pasta apagada no fim da função deixava o anexo vazio. O disparo seguinte
limpa o que passou de 30 dias. A pasta está no `.gitignore` — cada arquivo
traz razão social, CNPJ e valores de frete de um parceiro.

Anexo que falha não derruba a cobrança: o e-mail sai com a relação no corpo e
o log diz o que houve.

#### As datas são as da tela, e não as que o app calcularia

O prazo contábil muda com feriado e com o calendário de cada mês. O app
**sugere** referência, prazo e vencimento ao abrir, e o que vale no e-mail é
o que estiver nos campos — inclusive o horário ("meio-dia"). As sugestões
reproduzem os dois modelos que o financeiro usa hoje:

| | referência | prazo | vencimento |
| --- | --- | --- | --- |
| Quinzenal, feito em 14/12/2026 | 1ª quinz. Dezembro/2026 | quinta, 17/12 | 30/12/2026 |
| Mensal, feito em 04/01/2027 | 2ª quinz. Dezembro/2026 | quinta, 07/01 | 30/01/2027 |

Duas regras que não eram óbvias e estão no teste: o prazo cai sempre na
próxima quinta-feira (nunca hoje), e o vencimento é o dia 30 **do mês do
prazo** — não do mês seguinte. O fechamento mensal cobra a 2ª quinzena,
porque a 1ª já saiu na cobrança quinzenal; feito nos primeiros dias do mês,
fecha o mês que acabou de passar.

> O teste percorre 400 dias de calendário conferindo as três regras. Foi ele
> que pegou fevereiro bissexto: a primeira versão esperava que o vencimento
> caísse em 28 ou 30, e 2028 tem 29.

#### Quando a lista fica longa demais

Um parceiro do primeiro arquivo real tinha **68 CT-e**. A tabela inteira no
corpo do e-mail vira uma parede que ninguém lê, mas o número e o valor
precisam aparecer. Passando do limite da tela (15 por padrão, editável, 0 =
sempre listar tudo), o e-mail troca a relação por uma frase com a contagem e
o total, e oferece a lista completa em resposta.

#### A planilha do financeiro não pode entrar no repositório

Ela traz razão social e CNPJ das transportadoras, valor de cada frete e
**nome de pessoa física** dos destinatários das cargas. O `.gitignore` passou
a barrar `*.xls` inteiro, e um teste confere que a regra continua lá. O que a
suíte usa é uma planilha de mentira montada dentro do próprio teste.
