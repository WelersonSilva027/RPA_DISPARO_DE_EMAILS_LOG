# RPA Disparo de E-mails — Logística FOTUS

Aplicativo de cobrança de entregas atrasadas. Importa a planilha de cargas,
identifica o que está fora do prazo e dispara a cobrança para o transportador,
com o time da filial em cópia.

Os contatos, o histórico de disparos e os dados das filiais ficam no Supabase,
não na sua máquina. Qualquer pessoa do time abre o app e vê a mesma informação
atualizada, e nada se perde ao trocar de computador.

---

## Para usar (time de logística)

### 1. Baixar

**[Baixar o aplicativo](https://SEU-PROJETO.supabase.co/storage/v1/object/public/app-releases/RPA_DISPARO_DE_EMAILS_LOG.exe)**

O link serve sempre a versão mais recente, então vale guardá-lo. Salve o
arquivo numa pasta fixa da sua máquina — por exemplo `C:\FOTUS\RPA`.

Evite a pasta Downloads: o app se atualiza sozinho substituindo o próprio
executável, e para isso precisa continuar onde está. Se ele for movido depois,
nada quebra, mas a atualização passa a acontecer no novo lugar.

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

1. **Painel de Disparo** — abra esta tela antes de disparar: é nela que o time
   da filial é carregado para a cópia.
2. Selecione a filial e confira a lista de pendências.
3. Dispare para uma transportadora pelo botão individual, ou em lote.

O app registra cada envio e não repete a mesma transportadora no mesmo dia,
mesmo que outra pessoa já tenha disparado de outra máquina.

### 4. Cadastrar um contato que falta

**Gestão Contatos** → busque a transportadora → escolha em **"Contato de:"**:

- uma **filial** (ES, SP, GO, MT, SC, PE, PA, BA) — vale só para ela;
- **Global** — vale onde a filial não tiver contato próprio.

Prefira a filial quando o transportador atender aquela unidade com uma equipe
específica. A Braspress, por exemplo, atende o Pará com contatos diferentes dos
das outras filiais; um contato global mandaria a cobrança do PA para a regional
errada.

Se você escolher Global e a tela avisar em vermelho que existem filiais com
contato próprio, saiba que nessas filiais o valor global será ignorado.

O que você salvar vai direto para o Supabase e já vale para todo o time.

### 5. Atualizações

Ao abrir, o app verifica se há versão nova. Havendo, ele pergunta, baixa e se
reabre já atualizado — você não precisa baixar nada à mão.

Se a atualização falhar, o app volta sozinho para a versão anterior e continua
funcionando. Avise a equipe de desenvolvimento.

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

Cobre o casamento de nomes de transportadora, o mapa de filiais e o
atualizador. Rode antes de publicar.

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

   O projeto fica dentro do OneDrive, que abre o `.exe` recém-criado para
   sincronizar e, enquanto isso, o PyInstaller não consegue substituí-lo:
   o build morre com `PermissionError: [WinError 32]` e o `dist/` continua
   com o binário anterior — publicar ali enviaria a versão errada. Gerando
   fora da pasta sincronizada o problema não acontece:
   ```bat
   set SAIDA=%LOCALAPPDATA%\rpa_build
   python -m PyInstaller RPA_DISPARO_DE_EMAILS_LOG.spec --noconfirm --distpath "%SAIDA%\dist" --workpath "%SAIDA%\work"
   ```
   Depois use `--exe` para apontar o publicador a esse caminho, ou copie o
   arquivo para `dist/`.

3. Publique:
   ```bash
   set SUPABASE_SERVICE_KEY=<service_role key>
   python publicar_versao.py --notas "O que mudou nesta versao"
   ```

O script calcula o SHA-256, envia para o bucket `app-releases`, **baixa de
volta para conferir** que o arquivo publicado é idêntico ao local e só então
registra a versão. Se a conferência falhar, nada é registrado — ninguém baixa
um binário corrompido.

Por último ele atualiza o arquivo de nome fixo (`RPA_DISPARO_DE_EMAILS_LOG.exe`,
o link da seção "Baixar"), que também é conferido. O link do README nunca muda;
não há nada a editar aqui a cada release.

A linha gravada em `app_versoes` aponta para o arquivo **versionado**, não para
o fixo. Essa separação é o que mantém o hash confiável: se ela apontasse para o
nome fixo, a publicação seguinte trocaria o arquivo por baixo de um SHA-256 já
registrado e toda atualização em andamento seria recusada.

Use `--dry-run` para revisar sem enviar, e `--obrigatoria` para uma correção
crítica que não deve ser adiada.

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

### Contatos das transportadoras

A planilha `E-mails Transportadores por Unidade.xlsx` tem uma aba por unidade.
Para reimportar: **Gestão Contatos → Importar planilha por unidade**.

A importação **mescla**: atualiza quem a planilha traz e preserva o que foi
cadastrado à mão. O casamento de nomes é conservador porque o sistema de cargas
escreve a razão social completa onde a planilha usa o nome curto; o que fica
ambíguo não é alterado, apenas listado em `relatorio_importacao_contatos.txt`
para conferência.
