# Backend na planilha (Google Apps Script)

O app é uma página estática. Quem guarda os dados é uma planilha do Google, e o
que conversa com ela é um Apps Script publicado como Web App.

## O que fica onde

| Aba | Conteúdo |
|---|---|
| `Records` | um registro por linha — batida de ponto ou ocorrência |
| ↳ | numa ocorrência, a coluna `time` guarda a janela coberta (`09:00:00-10:00:00`) ou fica vazia para o dia inteiro |
| `Users` | colaboradores, quem é admin, o hash da senha e da palavra de segurança de cada um, e (opcional) o e-mail para o relatório mensal |
| `Requests` | pedidos pendentes — correção de ponto ou ocorrência com horário — com quem pediu, o motivo, o link do documento e quem aprovou |
| `Settings` | legado, esvaziada na migração — antes guardava a senha única do admin |

As abas são criadas automaticamente na primeira vez que forem necessárias.

## Senhas

Cada pessoa tem a sua. O que vai para a planilha é sempre o **hash SHA-256** —
a senha em texto puro nunca é gravada nem transmitida.

Os hashes **não são devolvidos ao navegador**. A conferência acontece dentro do
Apps Script, na ação `login`. Isso importa porque o endereço `/exec` é público:
se os hashes viessem na resposta, qualquer um com o link poderia baixá-los e
tentar quebrá-los offline.

Para gravar qualquer segredo o backend exige uma prova, conferida no servidor:

- a senha atual da pessoa, ou
- a palavra de segurança dela (é o "Forgot password?"), ou
- a senha de um admin (é o "Reset password" do Admin Panel)

O **Reset password** apaga a senha **e a palavra de segurança**: quem precisa
de reset normalmente esqueceu as duas, e no primeiro acesso seguinte a pessoa
escolhe uma senha e uma palavra novas. (Antes a palavra antiga ficava, e a nova
escolhida era ignorada.)

A única exceção é o primeiro acesso: quem ainda não tem senha cria a sua ao
entrar pela primeira vez.

## Como atualizar o script

1. Abra a planilha do ponto → menu **Extensões › Apps Script**.
2. Apague todo o conteúdo do `Code.gs` e cole o arquivo **`apps-script/Code.gs`**
   deste repositório.
3. Salve (**Ctrl+S**).
4. **Implantar › Gerenciar implantações › ✏️ (lápis) › Versão: Nova versão › Implantar**.

O passo 4 é obrigatório: sem ele o endereço `/exec` continua rodando o código
antigo. E confira que o `Deployment ID` é o mesmo que está no `API_URL` do
`index.html` — é assim que se sabe que é a implantação certa.

Não altere **Execute as** (deve ser você, é o que dá permissão de escrever na
planilha) nem **Who has access** (deve ser *Anyone*, senão a página não
consegue ler o backend sem exigir login do Google de cada pessoa).

## Migração da senha antiga

Quando havia uma senha só para o admin, ela morava na aba `Settings`. Na
primeira leitura do código novo ela passa para o primeiro admin sem senha
própria, e a aba `Settings` é esvaziada — assim, com dois admins, o segundo não
herda a mesma senha. Quem não é admin começa sem senha e cria a sua no primeiro
acesso.

## Ações do backend

| Ação | Método | O que faz |
|---|---|---|
| `getRecords` | POST | devolve os registros — **exige usuário e senha válidos** |
| `addRecord` | POST | grava uma batida ou ocorrência — **exige senha**; cada um só grava o próprio, admin grava para qualquer um |
| `updateRecord` | POST | corrige um registro pelo `id` — **só admin** |
| `deleteRecord` | POST | apaga um registro pelo `id` — **só admin** |
| `getUsers` | GET | colaboradores, sem hash — só se cada um já tem senha |
| `saveUsers` | POST | salva a lista, preservando senhas e e-mails de quem continua — **só admin**, e nunca tirando o próprio acesso de admin |
| `login` | POST | confere a senha e devolve a pessoa **e os registros**, poupando uma ida ao servidor |
| `setPassword` | POST | grava uma senha nova, exigindo prova |
| `setSecurityWord` | POST | grava a palavra de segurança, exigindo a senha atual |
| `resetPassword` | POST | admin zera a senha de alguém |
| `getRequests` | POST | pedidos pendentes — os seus, ou todos se for admin |
| `createRequest` | POST | abre um pedido (correção ou ocorrência com horas), só para si mesmo e com motivo obrigatório |
| `reviewRequest` | POST | admin aprova ou rejeita; aprovar é o que grava o registro |

`getSettings` e `saveSettings` foram removidas de propósito: eram a senha única
do admin, e uma aba com o código antigo em cache leria "nenhuma senha" e
voltaria a aceitar a senha padrão.

## Leitura dos registros exige senha

A página é pública e o endereço do backend está no código-fonte dela. Se
`getRecords` fosse aberto, qualquer um com o link leria a jornada de trabalho de
todo mundo. Então ler exige usuário e senha, conferidos aqui.

`getUsers` continua aberto de propósito: a tela de login precisa da lista de
nomes antes de alguém entrar. Isso expõe os nomes do time e quem já criou senha
— não expõe registro de ponto nem hash.

Consequência prática: não dá mais para conferir os registros colando a URL no
navegador. Para diagnóstico, `?action=getUsers` continua funcionando.

## Gravar exige senha

Assim como ler, toda gravação confere a senha da sessão no servidor. Antes,
`saveUsers` e `addRecord` aceitavam qualquer pedido: quem achasse o endereço do
backend no código da página podia se cadastrar como admin, ou gravar batidas no
nome de outra pessoa.

- **`saveUsers`** — só admin. Um admin não consegue tirar o próprio acesso nem
  se remover, então o time nunca fica sem admin.
- **`addRecord`** — cada pessoa grava só o próprio ponto; o admin grava para
  qualquer um (é o "+ Add record").
- **`updateRecord` / `deleteRecord`** — só admin.

No Admin Panel, **Manage collaborators** tem **★ Make admin**, **Remove admin**
e **Remove** para qualquer pessoa que não seja você. Antes de salvar, o app
busca a lista atual no servidor, para uma aba antiga não gravar por cima de uma
mudança feita na planilha ou pelo outro admin.

## Correções de ponto

Um colaborador não edita as próprias batidas — isso tornaria o registro sem
valor como comprovação. Ele abre um **pedido**, que fica na aba `Requests` e não
entra em nenhum cálculo de horas. Só quando o admin aprova é que este backend
grava a batida em `Records`.

Três tipos de pedido, decididos automaticamente pela tela:

- **adicionar** — não existe batida daquele tipo naquele dia (esqueceu de bater)
- **alterar** — já existe, e o pedido carrega o `targetId` dela
- **ocorrência** — uma ocorrência com janela de horas (veja a seção seguinte).
  Não mexe em batida nenhuma, então nunca tem `targetId`

Regras conferidas no servidor:

- só o próprio dono pede correção, e só sobre batidas dele
- o motivo é obrigatório
- aprovar e rejeitar exigem senha de admin — ninguém aprova o próprio pedido
- um pedido já decidido não pode ser decidido de novo
- se a batida a alterar foi apagada no meio do caminho, a aprovação falha e o
  pedido continua pendente, em vez de gravar algo errado

Ao aprovar, a justificativa é gravada **na própria batida**, na coluna `notes`,
nos dois tipos de pedido — se a batida já tinha uma observação ou um link, a
justificativa é acrescentada depois, sem apagar o que estava lá. Antes só a
adição fazia isso, e uma alteração aprovada aparecia sem explicação em toda tela
que mostra a batida.

A linha do pedido nunca é apagada: ela é o histórico de quem pediu, por quê, e
quem aprovou.

A aba `Requests` nasceu sem a coluna `doc`, que guarda o link do documento. Ler é
por nome de coluna, então o cabeçalho antigo seria lido sem problema — mas gravar
é por posição, e o `doc` cairia na coluna do `status`: um pedido novo entraria sem
status e nunca apareceria como pendente. Então o cabeçalho se conserta sozinho na
primeira requisição, remontando as linhas que já existem pelo nome da coluna
delas. Não há nada a fazer na planilha.

## Meta diária

Desde **07/12/2026** a jornada é de **40h semanais** (9h–12h e 13h–18h): a meta
é **8h trabalhadas por dia**, almoço fora. Os dias anteriores continuam com a
meta antiga de **8h48** (44h semanais), para o saldo já acumulado não mudar. A
data e as duas metas ficam em `TARGET_CHANGE_KEY` / `dailyTargetFor` no
`index.html` e nas versões `_BE` no `Code.gs`.

## Dia sem almoço

O almoço de 1h é descontado sozinho em todo dia trabalhado. Quem não almoçou
abre **Request Correction › 🍽 Didn't take lunch**, escolhe o dia (hoje ou
passado) e escreve o motivo. Vira um pedido (`action = nolunch`) como qualquer
correção, e só na aprovação do admin é gravado em `Records` um registro do tipo
**`No Lunch`**, com `time` vazio e o motivo em `notes`.

Esse registro **não é folga**: o dia continua com a meta cheia, só deixa de ter
a 1h descontada. Um por dia — o servidor recusa um segundo pedido para a mesma
data. O admin também pode lançar direto pelo "+ Add record" (tipo *No Lunch*),
e o registro aparece no Admin Panel junto das ocorrências, onde dá para apagar.

Pela CLT (art. 71), jornada acima de 6h tem direito a intervalo mínimo de 1h; o
intervalo não concedido é devido com adicional de 50%. O registro serve também
como prova de que o dia aconteceu assim.

## Ocorrência de dia inteiro x de algumas horas

Uma ocorrência pode cobrir o dia todo ou só uma parte dele, e a diferença muda o
cálculo do banco de horas:

- **coluna `time` vazia** → dia inteiro. O dia não tem meta: não gera débito nem
  crédito (feriado, férias, atestado de um dia)
- **coluna `time` com uma janela** (`09:00:00-10:00:00`) → aquelas horas ficam
  **justificadas, mas não são creditadas**: o dia continua valendo a meta cheia
  e mostra a falta, marcada como *justified*, com a justificativa e o documento

Exemplo: consulta das 14h às 16h30, com atestado. Trabalhou 5h30, meta 8h — o dia
fica **−2h30**, marcado como justificado. Regra definida em 12/2026; antes as
horas da janela eram somadas como trabalhadas, o que, quando a pessoa não dava
Clock Out para ir à consulta, contava o mesmo tempo duas vezes e virava saldo
positivo.

A janela vive na coluna `time` como texto, de propósito: não precisou de coluna
nova nem de mudança na planilha.

### Quem passa pelo admin

**O que justifica horas passa pelo admin, o dia inteiro registra direto.**

- **dia inteiro** → gravado na hora, em `Records`. Não credita nada, então não há
  o que aprovar
- **com janela** → vira um pedido em `Requests`, com a justificativa obrigatória e
  o link do documento. A planilha de ponto só é escrita quando o admin aprova —
  igual a uma correção de batida

Num intervalo de datas é um pedido por dia, para o admin poder aprovar a segunda
e recusar a terça. E a ocorrência aprovada é gravada exatamente como a registrada
direto — mesma ordem de `link` e `justificativa` na coluna `notes` — senão o mesmo
atestado apareceria diferente dependendo do caminho que fez.

## Custo de cada chamada

Cada ação custa leituras de planilha, e é isso que faz o app parecer lento — não
a rede. Um `login` faz 4 leituras: usuários, registros, pedidos, e a abertura da
aba `Records`. Duas coisas evitam desperdício:

- **A aba `Records` é aberta só por quem precisa dela.** `getUsers`, que roda no
  carregamento de toda página, não toca nela.
- **A migração da senha antiga é marcada numa propriedade do script.** Antes ela
  lia a aba `Settings` em toda requisição que olhasse um usuário, para descobrir
  que não havia nada a migrar.

## Feriados automáticos

Os feriados nacionais e os da cidade/estado de São Paulo entram sozinhos — não
precisa registrar ocorrência:

- 01/01, **25/01 (Aniversário de SP)**, Sexta-feira Santa (calculada pela
  Páscoa), 21/04, 01/05, **09/07 (Revolução Constitucionalista)**, 07/09, 12/10,
  02/11, 15/11, 20/11, 25/12
- Carnaval, Quarta de Cinzas e Corpus Christi ficam **de fora** de propósito

No feriado o dia não tem meta: não gera débito, e **toda hora trabalhada nele
conta como extra**. No relatório "By day" aparece uma linha 🎉 por pessoa em
cada feriado de dia útil do período, e o CSV do e-mail mensal traz a mesma
linha. Uma ocorrência "Holiday" registrada à mão continua funcionando.

A lista está em dois lugares, que precisam ficar iguais: `FIXED_HOLIDAYS` no
`index.html` e `FIXED_HOLIDAYS_BE` no `Code.gs`.

## Relatório mensal por e-mail

Todo mês, o script pode mandar para cada colaborador um CSV com as batidas e o
banco de horas do mês que fechou. Roda por um **gatilho de tempo** — não depende
de ninguém abrir o app.

Para ligar (uma vez):

1. Na aba `Users`, acrescente uma coluna com o cabeçalho **`email`** e preencha o
   e-mail de cada pessoa. Quem ficar sem e-mail simplesmente não recebe. Esse
   e-mail **nunca sai no `getUsers`** — é lido só aqui no servidor.
2. No editor do Apps Script, selecione a função **`setupMonthlyEmails`** e clique
   em **▶ Run**. Ela cria o gatilho (todo dia 1º, por volta das 7h). Rodar de novo
   não duplica.
3. O Google vai pedir para **autorizar** o script a enviar e-mail (a tela de "app
   não verificado" → *Avançado › Ir para o projeto*). É uma vez só.

**Resumo do time para os admins:** todo admin com e-mail na aba `Users` recebe,
no mesmo dia, um e-mail com uma linha por colaborador (dias contados, horas,
saldo — ou "sem registros no mês") e um CSV com o detalhe dia a dia de todo
mundo. Entra no resumo quem tem registros, mesmo sem e-mail cadastrado. Para um
admin parar de receber, apague o e-mail dele. O nome indicado para dúvidas no
e-mail dos colaboradores fica em `CONTACT_NAME_BE` no `Code.gs`.

O e-mail sai da conta dona do script, então para o time chega "de você". Cada um
recebe **só os próprios dados**. O cálculo do saldo é o mesmo do app (meta 8h por dia — 8h48 nos dias antes de 07/12/2026,
1h de almoço descontada quando não foi batida, ocorrência com janela só justifica
— não credita horas —, dia com número ímpar de batidas fica de fora). Para testar sem
esperar a virada do mês, rode **`monthlyReport`** direto pelo editor — ela usa
sempre o mês anterior ao de hoje.

## Cuidados que o backend toma

- **`LockService`** serializa as gravações, para duas pessoas batendo ponto no
  mesmo segundo não embaralharem as linhas
- **Tudo é gravado como texto** (com apóstrofo), senão o Sheets reinterpreta
  `11/08/2026` conforme o idioma e transforma `20:42:07` no horário serial
  `1899-12-30T...` — era o que chegava torto no app
- **`updateRecord`/`deleteRecord` avisam quando não acham o registro**, em vez de
  responder "salvo" sem alterar nada
- **`saveUsers` recusa lista vazia**, para uma requisição com problema não apagar
  todos os colaboradores
- **Notas que começam com `=` não viram fórmula** na planilha

## Emergência: ninguém consegue entrar

Abra a aba `Users` na planilha e apague o valor da coluna `pwdHash` da pessoa.
Ela cria uma senha nova no próximo acesso. Nenhum registro de ponto é afetado.

## Descobrir qual planilha está ligada ao script

No editor do Apps Script, selecione a função `qualPlanilha` e clique em **▶ Run**.
O nome e o link aparecem no painel **Registro de execução**.
