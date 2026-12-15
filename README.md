# Sistema ADM em Python

Projeto do painel ADM da empresa do cunhado do lunier, feito em Python com Flask.
Layout baseado no print de referência: topo verde, menu lateral, cards e gráficos de rosca.

## Pastas

```
sistema-python/
├── app.py                  # Aplicação Flask: rotas, login com usuários, obras, clientes, ordem de compra, consulta estoque, retirada, nota fiscal (NFS-e), financeiro por obra, histórico e exportação Excel das ordens de compra
├── nk_servicos.db          # Banco de dados SQLite, criado sozinho na primeira vez que o app.py roda (não vem no zip)
├── requirements.txt        # Flask, openpyxl (para baixar a planilha Excel das ordens de compra) e gunicorn (servidor da Render)
├── render.yaml             # Blueprint da Render: serviço web + disco persistente do banco
├── Procfile                # Comando de início alternativo (gunicorn), caso não use o render.yaml
├── static/
│   ├── css/
│   │   └── style.css       # Todo o visual do layout
│   └── js/                 # (vazio por enquanto)
├── templates/
    ├── login.html          # Tela de login (usuário e senha)
    ├── obras.html          # Lista de obras com gasto total calculado e saldo
    ├── obra_detalhe.html   # Detalhe da obra: financeiro, retiradas, ordens de compra e NFS-e
    ├── obra_nova.html      # Cadastrar nova obra a partir de um cliente
    ├── clientes.html       # Cadastrar e listar clientes
    ├── consulta_estoque.html # Busca no estoque, custo médio, valor total e alerta de estoque baixo; entrada manual no estoque e edição do mínimo
    ├── entrada_estoque_confirmar.html # Tela de confirmação da entrada manual no estoque
    ├── nota_fiscal.html    # Emitir NFS-e (serviço) e listar as notas fiscais
    ├── nota_fiscal_imprimir.html # Impressão da NFS-e, com aviso de documento interno
    ├── ordem_compra.html   # Criar ordem de compra e receber (dar entrada no estoque), com botão de ícone para baixar o Excel das ordens
    ├── ordem_compra_confirmar.html # Tela de confirmação da ordem de compra
    ├── retirada_confirmar.html # Tela de confirmação da retirada para obra
    ├── historico.html      # Histórico das ações, com o nome do usuário e filtro por usuário
    ├── faturamento.html    # Faturamento: totais, por obra, por mês e lista das NFS-e
    ├── usuarios.html       # Gerenciar usuários (só o administrador): criar, desativar/reativar, apagar e trocar a senha de qualquer usuário
```

## Usuários e login

O login agora é de verdade, com vários usuários guardados no banco
(tabela `usuarios`). A senha de cada usuário fica guardada com hash
(`werkzeug.security`, que já vem com o Flask) — nunca em texto no
banco nem no código. Na primeira vez que o sistema roda, ele cria o
administrador inicial: usuário `admin`, nome Pedro Sena. A senha inicial
não fica no código: vem da variável de ambiente `ADMIN_INITIAL_PASSWORD`
(defina na Render, em Environment, sem mandar por chat). Sem essa variável,
o sistema gera uma senha aleatória e imprime uma única vez no log de
inicialização. Banco que já tem usuários não é afetado. **Troque essa senha logo depois do primeiro acesso** na página
**Usuários** (só o administrador troca senhas) e crie usuários
reais para a equipe da NK.

- **Usuários** (`/usuarios`, só o administrador): cria novos usuários
  (nome, usuário e senha), lista todos, desativa/reativa e **apaga**
  um usuário. Apagar pede uma tela de confirmação antes (mostrando o
  usuário, com botão Cancelar) e é permanente: a conta some e a
  pessoa não entra mais, mas o Histórico do que ela fez continua
  guardado. Criar um usuário com um nome de login que já existe é
  rejeitado. Um usuário desativado não consegue entrar. O
  administrador não pode desativar nem apagar a própria conta, nem
  apagar o último administrador restante. Usuários comuns não veem o
  link Usuários no menu e recebem "Acesso restrito ao administrador"
  se tentarem abrir a página.
- **Trocar senha (só o administrador)**: os usuários **não** podem
  trocar a própria senha — a página antiga `/trocar-senha` foi
  removida e não existe mais o link "Trocar senha" no topo. Para
  trocar a senha de um usuário (inclusive a do próprio admin),
  o administrador usa o campo "Trocar senha" na lista da página
  **Usuários**: digita a senha nova, confirma e envia. Não é
  preciso saber a senha atual do usuário. A troca fica registrada
  no Histórico com o nome do administrador (a senha em si nunca
  é registrada).
- O topo do sistema mostra só o nome do usuário logado (por exemplo,
  "Pedro Sena" para o admin, ou o nome do usuário
  criado), com o link Sair. Todas as páginas
  continuam exigindo login.

## Histórico (com o nome do usuário)

A página **Histórico** (`/historico`, link no menu de todas as telas)
mostra tudo o que foi feito no sistema, do mais recente para o mais
antigo: data e hora, nome do usuário que fez, ação e detalhes. São
registrados login, criar cliente, criar obra,
emitir NFS-e, criar ordem de compra, receber ordem de compra, retirada
para obra (confirmada), estorno de retirada, criar usuário,
desativar/reativar/apagar usuário, trocar senha e baixar o Excel das ordens
de compra. Dá para filtrar por usuário no
formulário no topo da página. O histórico começa vazio nesta versão e
vai enchendo com as ações reais feitas a partir daqui — nenhum registro
antigo foi inventado.

## Botões de ícone (imprimir e gerar)

Nas páginas **Nota Fiscal** e **Ordem de Compra**, os botões
de gerar/emitir e imprimir são botões de **ícone** (SVG inline, sem
emoji): ícone de documento para emitir/criar, ícone de impressora para
imprimir a NFS-e e ícone de caixa para receber a ordem de compra. Cada
botão tem `title` e `aria-label` explicando a ação. As rotas e os
formulários continuam os mesmos — só a apresentação mudou para ícone.

## Excel das ordens de compra

Na página **Ordem de Compra**, o botão de ícone de planilha
**Baixar Excel** (`/ordem-compra/exportar-excel`) baixa um arquivo
`ordens_compra.xlsx` com TODAS as ordens de compra: número, data,
fornecedor, material, tipo (material/outros), especificação (para
"outros": serviços, gasolina, alimentação, estadia ou outro),
quantidade, unidade, preço unitário, valor total,
status (Pendente/Recebida) e obra (quando a ordem foi ligada a uma
obra, no campo "Obra (opcional)" do formulário). No final da planilha
tem os totais: **TOTAL GERAL**, **Total Pendente**, **Total Aprovada** e **Total Recebida**,
para ver os valores gastos. A data é a data em que a ordem foi criada
(ordens antigas, de antes desta versão, ficam com a data em branco) e
o preço unitário é calculado como valor total ÷ quantidade. Precisa da
biblioteca `openpyxl`, que já está no `requirements.txt`.

## Comprovante da ordem de compra

O comprovante (foto JPG/PNG/WEBP ou PDF, até 10 MB) só pode ser
anexado **depois que a ordem é Aprovada** — ordem Pendente não tem
opção de anexar. Depois de aprovada, **pra dar baixa (Recebida) tem
que ter o comprovante anexado**: sem comprovante, o sistema bloqueia
o recebimento com o aviso "Anexe o comprovante antes de dar baixa".
Enquanto a ordem está Aprovada dá para trocar o comprovante; depois
de recebida, ele fica só para ver/baixar (precisa estar logado). Os
arquivos ficam na pasta `comprovantes` ao lado do banco — na Render,
`/var/data/comprovantes`, no disco persistente.

## Excel geral

Nas páginas **Obras** e **Faturamento**, o botão **Baixar Excel
geral** (`/exportar-excel`) baixa um arquivo
`nk_servicos_geral_AAAA-MM-DD.xlsx` com tudo, uma aba para cada
assunto: **Obras** (obra, cliente, status, valor, gasto total e
saldo), **Materiais por obra** (materiais retirados para cada obra,
quantidade e custo, sem contar retiradas estornadas), **Ordens de
compra**, **Estoque**, **Clientes** e **Faturamento** (NFS-e com
bruto, ISS e líquido). Cada aba tem linha de total no final e os
valores vão como números formatados em reais. Com o banco vazio, a
planilha baixa só com os cabeçalhos. Precisa estar logado.

## Celular

O sistema funciona no celular: todas as telas têm a meta tag
viewport e o CSS tem regras para telas de até 768px — o menu lateral
vira um menu horizontal rolável no topo, as tabelas rolam para o
lado dentro do painel sem estourar a página, e os campos e botões
têm tamanho de toque (pelo menos 44px de altura).

## Clientes e obras

A página **Clientes** (`/clientes`) cadastra clientes (nome, CPF/CNPJ,
telefone e endereço) e lista os já cadastrados. Cada cliente vira uma
obra: em **Cadastro** (`/obras/nova`) escolhe-se o cliente, o nome da
obra, o valor e o status. A obra nova aparece na lista de **Obras** e
na barra de obras do menu lateral. O sistema começa sem nenhum cliente
nem obra: cadastre primeiro o cliente real e depois a obra dele.

Ao cadastrar a obra já dá para **adicionar materiais do estoque**
(seção opcional, com linhas de material + quantidade: cada linha vira
uma retirada para a obra nova, com baixa no estoque pelo custo médio e
soma no gasto da obra) e **abrir um pedido de compra para esta obra**
(seção opcional, **só materiais**: fornecedor, material, quantidade e
valor — o pedido nasce **Pendente**, aguardando a aprovação do
Financeiro, igual às ordens criadas em Ordem de Compra; não há tipo
"outros" aqui, só na página Ordem de Compra). Se a
quantidade de algum material passar do estoque, a obra **não** é
criada e o formulário volta com os dados preenchidos. O detalhe da
obra mostra os materiais retirados e as ordens de compra dela.

## Confirmação antes de enviar (retirada e ordem de compra)

Nada é executado na hora do primeiro envio: o formulário mostra uma
**tela de confirmação** com todos os dados e um aviso, e só o botão
**Confirmar** executa a ação. O botão de voltar (ícone) cancela sem
mudar nada.

- **Retirada** (`/retirada` → `/retirada/confirmar`): a confirmação
  mostra material, quantidade, obra de destino, custo médio unitário,
  estoque atual e valor total, com o aviso "O material vai para a
  obra X, no valor total de R$ Y". Só depois de confirmar dá baixa
  no estoque e soma o gasto na obra.
- **Ordem de compra** (`/ordem-compra` → `/ordem-compra/confirmar`):
  a confirmação mostra fornecedor, o item (o material, ou o que vai
  ser comprado quando o tipo é "outros"), o tipo de compra,
  quantidade, obra e valor total, avisando se o tipo entra ou não
  no estoque.

## Estorno da retirada

Na lista de **Retirada para Obra**, cada retirada ativa tem o botão
de ícone de voltar (**Estornar**). O estorno devolve a quantidade ao
estoque, tira o valor do gasto da obra e marca a retirada como
**estornada**. Um segundo estorno da mesma retirada é bloqueado. O estorno é registrado no
**Histórico** com o nome do usuário que fez.

## Entrada manual no estoque

Na página **Consulta Estoque** (`/consulta-estoque`) dá para cuidar do estoque sem passar pela ordem de compra. O formulário de cadastro de material novo foi removido: um material novo é criado quando uma ordem de compra do tipo material é recebida (ver abaixo).

- **Entrada manual no estoque** (`/materiais/entrada` → `/materiais/entrada/confirmar`): escolha o material, a quantidade, o custo unitário da entrada e, se quiser, o motivo/fornecedor. Antes de entrar, aparece uma tela de confirmação com o material, a quantidade, o valor total da entrada, o novo total em estoque e o novo custo médio. Só ao confirmar a quantidade soma no estoque. O custo médio vira a **média ponderada** entre o que já tinha no estoque e o que está entrando — a mesma fórmula do recebimento da ordem de compra. A entrada é registrada no Histórico com o nome do usuário.
- **Editar o mínimo**: na tabela do estoque, cada material tem um campo de mínimo com botão Salvar. O alerta "Estoque baixo" aparece quando a quantidade fica igual ou abaixo do mínimo. Mínimo 0 significa sem alerta. Quando há material em estoque baixo, a página **Obras** (inicial) mostra um banner listando esses materiais (nome, quantidade atual e mínimo) com link para a Consulta Estoque, e o item **Consulta Estoque** do menu ganha um badge vermelho com a quantidade de materiais em alerta, em todas as páginas. Sem nenhum material em alerta, banner e badge somem.

A retirada para obra e o recebimento da ordem de compra continuam funcionando como antes: a retirada dá baixa no estoque, e só a ordem de compra do tipo material entra no estoque ao ser recebida.

## Entrada no estoque a partir da ordem de compra

Na página **Ordem de Compra**, a ordem passa por três estados, com
ícone de cor diferente em cada um: **Pendente** (ícone amarelo —
aguardando a aprovação do Financeiro), **Aprovada** (ícone azul —
aprovada, aguardando a baixa) e **Recebida** (ícone verde — baixa
já feita). Toda ordem nova nasce **Pendente** e só o Financeiro
(admin) pode aprovar: o botão de aprovar (ícone amarelo) aparece
só para o admin; quem não é admin só vê o ícone amarelo de espera.
**Só uma ordem aprovada pode ser recebida** — tentar receber uma
ordem Pendente é bloqueado. O formulário tem **só um campo de item
por vez**: o tipo é só **material** ou **outros** (dropdown); quando
o tipo é "material", aparece só o campo **Material** (nome digitado
— o material não vem do estoque); quando é "outros", aparecem o
campo de especificação (serviços, gasolina, alimentação, estadia ou
outro) e o campo de descrição do que vai ser comprado. Não há dois
campos de item ao mesmo tempo. Esta página é só para a ordem de
compra e para o Financeiro aprovar. Ordens antigas com tipo
serviços, gasolina, alimentação ou estadia aparecem como
"Outros (serviços)" etc.

- **Se a ordem tem uma obra ligada, o material vai direto para a
  obra.** Ao receber, o valor total da ordem soma no gasto da obra
  (como uma retirada) e nada entra no estoque — vale para material
  e para outros. A mensagem de recebimento avisa que foi direto
  para a obra.
- **Sem obra ligada, só material vai para o estoque.** Ao receber,
  a quantidade da ordem entra no estoque: se o material já existe,
  a quantidade soma e o custo médio vira a média ponderada entre o
  que já tinha e o que chegou; se não existe, o material é criado
  com o preço unitário da ordem como custo de referência.
- **"Outros" sem obra não vai para o estoque** — é despesa, não
  material. Ao receber, a ordem só muda de Pendente para Recebida,
  sem criar material nem somar nada no estoque.

A ordem passa de Pendente para Recebida. Receber uma ordem
já recebida é bloqueado e não soma nada de novo no estoque. A planilha
Excel das ordens de compra traz as colunas Tipo e Especificação.

## Retirada para obra (saída de material)

A saída de material para a obra é registrada pela **retirada**
(`/retirada`): ela baixa o estoque, calcula o valor pelo custo médio
e soma o gasto na obra. A página antiga **Notas** (nota de
saída/entrega) foi removida do sistema — não existe mais rota
`/notas` nem link no menu, porque a retirada já é o registro da
saída. A tabela `notas` continua no banco de dados só para não
apagar dados antigos, mas nada no sistema lê nem escreve nela.

## Financeiro por obra (calculado)

Na página **Obras**, cada obra mostra o **gasto total calculado** e o
**saldo** (valor da obra − gasto total). O gasto total é:

gasto total = gasto base da obra + NFS-e da obra (valor bruto)

O gasto base já inclui as retiradas — a retirada soma no gasto da obra
na hora — por isso as retiradas não são somadas de novo no total.
Clicando numa obra abre o detalhe dela (`/obras/<id>`), com o
detalhamento do financeiro, as retiradas e as NFS-e
daquela obra.

## Banco de dados (SQLite)

O sistema salva tudo num banco de dados SQLite, e não só na memória.
Na primeira vez que rodar o `python app.py`, ele cria sozinho o arquivo
`nk_servicos.db` **vazio, pronto para os dados reais da NK**: só o
usuário administrador inicial é criado (ver "Usuários e login" acima).
Não há nenhum cliente, obra, material, retirada, ordem de compra, nota
fiscal ou histórico de teste — todas as tabelas começam zeradas e as
telas mostram mensagens de "nenhum ... ainda" até os primeiros
cadastros reais serem feitos.

Os dados fake antigos (das versões de teste) foram zerados em
12/12/2026: o seed foi removido e, num banco que já existia com esses
registros falsos, uma limpeza única apaga só os registros fake antigos
(clientes/obras/materiais/retiradas/ordens/NFS-e do seed), preservando
todos os usuários e qualquer outro registro. A limpeza roda uma única
vez (marcada na tabela `sistema_meta`) e nunca mais apaga nada — o que
for cadastrado depois é dado real e fica.

Depois dos primeiros cadastros, tudo fica gravado e continua lá mesmo
depois de fechar e abrir o sistema de novo. **Não apague o arquivo
`nk_servicos.db` sem querer**: é nele que ficam os dados reais. Se o
arquivo for apagado, o sistema recria um banco vazio, só com o admin
inicial, e os dados reais se perdem.

Na Render, o caminho do banco vem da variável de ambiente
`DATABASE_PATH` (`/var/data/nk_servicos.db`, no disco persistente);
sem essa variável, na Render o sistema usa `/var/data/nk_servicos.db`
mesmo assim, para o banco não ficar na pasta do app (que é apagada a
cada deploy). Localmente, sem a variável, o sistema usa o
`nk_servicos.db` da pasta do `app.py`. A porta também vem de variável
de ambiente (`PORT`); sem ela, vale 5000.

## Backup do banco

Só o administrador vê a página **Backup** (`/backup`, no menu). Nela dá
para baixar uma cópia do banco na hora (arquivo `.db` com data e hora
no nome), salvar um backup no servidor e baixar os backups já salvos.

Além disso, o sistema faz **um backup automático por dia** (na
inicialização e depois uma vez por dia enquanto estiver rodando),
guardando só os **7 mais recentes** na pasta `backups` ao lado do
banco — na Render, `/var/data/backups`, no mesmo disco persistente. A
cópia usa a API de backup do SQLite, então é consistente mesmo com o
sistema em uso, e uma falha de backup só aparece no log, sem derrubar
o sistema.

Importante: os backups automáticos ficam no mesmo disco do banco. Se o
disco der problema, eles vão junto — por isso vale baixar uma cópia de
vez em quando e guardar fora do servidor (computador, nuvem etc.).

## Nota Fiscal de Serviço (NFS-e)

A página **Nota Fiscal** (`/nota-fiscal`) prepara notas fiscais de
prestação de serviço. O emitente é fixo: NK Serviços — Engenharia e
Telecomunicações, CNPJ 61.604.077/0001-65, Manaus - AM. O formulário
pede a obra, o tomador (nome, CPF/CNPJ e endereço), a descrição do
serviço, o valor bruto e a alíquota de ISS. O sistema calcula sozinho:
ISS = valor bruto × alíquota, e valor líquido = valor bruto − ISS.

A alíquota padrão do formulário é **5,0%**, mas ela é só um valor
inicial editável: **a alíquota correta precisa ser confirmada com o
contador da NK — não usar como valor fiscal definitivo**, porque ela
depende do serviço e do município.

Cada nota tem um número interno sequencial (só para controle do
sistema) e um status: **Rascunho** ou **Emitida internamente**. A
impressão (`/nota-fiscal/<número>`) traz o aviso
"DOCUMENTO INTERNO — NÃO É UMA NFS-e AUTORIZADA PELA
PREFEITURA/SEFAZ".

**Importante — pendente:** este módulo prepara a nota, mas não
autoriza uma NFS-e de verdade. Não há número oficial, chave de acesso
nem protocolo de autorização. A integração com o emissor autorizado
(Emissor Nacional, com o certificado digital da NK) continua
**pendente** e é o único módulo que ainda não está pronto para uso
real. A nota fiscal é separada da saída de material, que é registrada
pela retirada.

## Faturamento

A página **Faturamento** (`/faturamento`, link no menu de todas as
telas) mostra o quanto a empresa faturou com os serviços, calculado
**só a partir das NFS-e** (tabela `notas_fiscais`):

- **Total faturado (bruto)**, **total líquido** (bruto menos ISS) e
  **total de ISS**, com o número de NFS-e.
- **Faturamento por obra**: cada obra com seu total bruto, ISS,
  líquido e número de NFS-e.
- **Faturamento por mês**: as NFS-e agrupadas pelo mês da data da
  nota (AAAA-MM), com bruto, ISS e líquido por mês.
- **Lista das NFS-e** que formam o faturamento (número interno, data,
  obra, tomador, serviço, valor bruto, ISS, líquido e status).

As retiradas de material para a obra **não** entram no
faturamento: são gasto, não receita. Se ainda não houver nenhuma
NFS-e emitida, os totais aparecem em R$ 0,00 com um aviso — nenhum
valor de receita é inventado.

## Publicar na Render

O sistema já está pronto para subir na Render, sem mudar a lógica
de nada. O banco continua sendo SQLite, guardado num **disco
persistente** da Render (`/var/data/nk_servicos.db`) — sem o disco,
o banco seria apagado a cada deploy/reinício. A migração para
Postgres fica para depois, se um dia a NK precisar.

1. Crie uma conta na Render (render.com) e suba este código para um
   repositório Git (GitHub, GitLab ou Bitbucket) — a Render lê o
   código de lá.
2. Na Render, clique em **New > Blueprint** e escolha o repositório.
   O arquivo `render.yaml` já cria o serviço web **nk-servicos**
   (plano **Starter, US$ 7/mês**), o disco persistente de 1 GB e a
   variável `DATABASE_PATH=/var/data/nk_servicos.db`. Se preferir
   criar o serviço na mão, use **New > Web Service** com o
   `Procfile` (`gunicorn app:app --bind 0.0.0.0:$PORT`) e crie o
   disco e a variável `DATABASE_PATH` nas configurações.
3. A variável `SECRET_KEY` já é gerada pelo `render.yaml`. Se criar
   o serviço na mão, defina uma `SECRET_KEY` com um valor secreto
   qualquer nas configurações do serviço (Environment). Ela assina o
   cookie de login — sem ela, o sistema gera uma chave aleatória a
   cada início (seguro, mas todo mundo loga de novo a cada reinício).
   Nunca use uma chave que já apareceu em código, chat ou print.
4. Depois do primeiro deploy, abra a URL `*.onrender.com` do serviço
   e entre com o login inicial **admin** usando a senha da variável
   `ADMIN_INITIAL_PASSWORD` (defina em Environment antes do primeiro
   deploy; sem ela, a senha aleatória aparece uma única vez nos logs).
   **Troque essa senha na página Usuários** e crie os usuários reais da NK.
5. Para usar o domínio próprio, no serviço clique em **Settings >
   Custom Domain** e adicione **nkservicos.com** (já registrado),
   seguindo as instruções de DNS que a Render mostrar.

Na primeira execução o banco nasce vazio, só com o admin inicial,
pronto para os dados reais — nenhum dado de teste é criado. Num banco
que já existia com os dados fake antigos, a limpeza única descrita em
"Banco de dados (SQLite)" zera esses registros na primeira subida desta
versão, preservando os usuários. Não apague o banco do disco
persistente depois que os dados reais começarem: apagar o arquivo
recria um banco vazio e perde os dados reais.

## Como criar no VS Code

No terminal do VS Code, dentro da pasta do projeto:

```
mkdir static\css static\js templates
pip install -r requirements.txt
python app.py
```

Depois abra http://127.0.0.1:5000

Login inicial: usuário `admin`, com a senha da variável de ambiente `ADMIN_INITIAL_PASSWORD` (sem ela, uma senha aleatória é impressa uma única vez no terminal/log na primeira execução). Troque a senha depois do primeiro acesso, na página Usuários — só o admin troca senhas; nunca anote a senha no README nem no código.
