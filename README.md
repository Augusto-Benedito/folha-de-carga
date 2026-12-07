# folha-de-carga

Projeto com o objetivo de automatizar a conferência e projeção de cargas para logística de distribuição de mercadorias (foco em distribuição de bebidas).

O programa lê o PDF **"Relatório de produtos - Pré-Venda"** do sistema e gera a folha de carga do caminhão em Excel, com duas colunas (**Produto** e **Quantidade**), separada pelas seções do mapa atual e pronta para imprimir frente e verso.

## Como usar (no computador da empresa)

1. Abra o `FolhaDeCarga.exe`.
2. Escolha o PDF do dia (ou arraste o PDF em cima do ícone do programa).
3. Na primeira vez, escolha o cadastro de produtos (`relatorio_Lista_de_produtos...xlsx`). O programa lembra dele depois.
4. Clique em **GERAR FOLHA**.

Todas as folhas ficam numa pasta só: **Documentos\Folhas de Carga** (o programa cria a pasta sozinho). Para usar outra, clique em **Trocar pasta...** (item 4 da tela, ou na aba Histórico); o programa lembra da escolha. A planilha `Carga ... .xlsx` vai para essa pasta. Na tela aparece **CONFERÊNCIA OK** quando a soma da folha bate com o total do rodapé do sistema, e os avisos (produto fora do cadastro, embalagem não reconhecida, item fora do mapa).

Depois de gerar, dá para escolher:

- **Imprimir**: manda a folha direto para a impressora padrão do Windows (precisa do Excel instalado). O programa pergunta antes de imprimir, e avisa de novo se a conferência não bateu. Para sair frente e verso, a impressora padrão tem que estar configurada para imprimir nos dois lados.
- **Abrir planilha**: abre a folha no Excel para conferir ou imprimir por lá.

### Pasta compartilhada (escritório todo)

Para várias pessoas usarem o programa com as mesmas folhas e listas:

1. Crie uma pasta que todos acessam: uma pasta da rede da empresa (melhor opção), do OneDrive/SharePoint ou do Google Drive para computador.
2. Em **cada** computador, abra o programa, vá na aba **Pasta compartilhada**, clique em **Escolher pasta compartilhada...** e escolha **a mesma pasta**. É só uma vez; o programa lembra.

A partir daí ficam nessa pasta, para todos:
- as folhas e o `Histórico de cargas.xlsx`, na subpasta **Folhas de Carga** (com os comentários);
- `vasilhames.csv`, `cadastro_ajustes.csv` (aba Produtos) e, se existirem, `mapa_ordem.csv` e `apelidos.csv`;
- o cadastro de produtos (`relatorio_Lista_de_produtos...xlsx`): o programa usa sempre **o mais novo** que estiver na pasta. Para atualizar o cadastro de todos, basta colocar o novo lá; ao trocar o cadastro no programa, ele pergunta se quer copiar para a pasta.

Na primeira vez, o computador leva para a pasta compartilhada a lista de vasilhames, os ajustes de produtos e o cadastro dele, se a pasta ainda não tiver. Se a pasta já tiver esses arquivos, vale o que está lá. As folhas antigas de cada computador continuam onde estavam.

Cuidados:
- Se duas pessoas salvarem ao mesmo tempo (folha, comentário, vasilhame, produto), o programa espera uma terminar para a outra gravar (arquivo `.trava`, que some sozinho). Se alguém mudou a lista de vasilhames enquanto ela estava aberta na sua tela, o programa avisa e recarrega, para não apagar a mudança da outra pessoa.
- No OneDrive/Google Drive, a mudança só aparece no outro computador depois que o arquivo sincroniza. Evite duas pessoas mexerem na mesma lista no mesmo minuto.
- Se a pasta estiver fora do ar (rede caiu, OneDrive desligado), o programa avisa e **não gera a folha**, para não ficar uma parte das folhas em cada computador.
- **Parar de usar (só este computador)** volta este computador para Documentos\\Folhas de Carga e para as listas locais. Nada é apagado.

### Histórico de cargas

Cada folha gerada ganha uma linha no **`Histórico de cargas.xlsx`**, na mesma pasta das folhas. As linhas ficam em ordem cronológica: a mais nova sempre vai no fim. Cada linha tem a hora em que a folha foi gerada, a data e o nome do mapa, o número de linhas, os volumes, o total do sistema e a conferência (OK, NÃO BATEU ou SEM TOTAL). Clicando no nome do arquivo, a folha abre.

O histórico fica na pasta das folhas (Documentos\Folhas de Carga). Folhas antigas, geradas ao lado dos PDFs, continuam onde estavam, com o histórico de lá: para ver, use **Trocar pasta...** e aponte para a pasta antiga (lembre de voltar depois, porque as folhas novas vão para a pasta escolhida).

**Comentários:** cada folha tem um comentário (ex.: "faltou 2 CX de Skol", "motorista João"). Na aba Histórico, selecione a folha, escreva na caixa **Comentário da folha selecionada** e clique em **Salvar comentário** (ou Ctrl+Enter). O comentário aparece na última coluna da lista e fica salvo no `Histórico de cargas.xlsx`, na coluna **Comentário**. Dois cliques na coluna Comentário levam direto para a caixa. Se você trocar de folha sem salvar, o programa pergunta. Para apagar um comentário, apague o texto e salve. Históricos antigos ganham a coluna sozinhos.

No programa, a aba **Histórico** mostra essa lista: a folha que não bateu aparece em vermelho, e a folha cujo arquivo foi apagado ou movido aparece em cinza. Dois cliques numa linha abrem a folha. A aba usa a pasta da última folha gerada. Para ver outra pasta, clique em **Trocar pasta...**.

O histórico só ganha linhas, nunca é apagado. Se ele estiver aberto no Excel na hora de gerar, a folha sai normalmente e a tela avisa que aquela folha não entrou na lista. Feche o histórico e gere de novo.

## Como pegar o .exe mais novo

A cada mudança neste repositório, o GitHub gera o `.exe` sozinho:

1. Abra a aba **Actions** do repositório.
2. Clique na execução mais recente de **Gerar FolhaDeCarga.exe** (com o ✓ verde).
3. Em **Artifacts**, baixe **FolhaDeCarga** (vem dentro de um .zip).

Também dá para gerar na mão com o `criar_exe.bat` (precisa do Python instalado).

## Arquivos

| Arquivo | Para que serve |
| --- | --- |
| `gerar_folha_carga.py` | O "motor": lê o PDF e o cadastro, monta e salva a folha. Também roda pelo terminal. |
| `folha_carga_app.py` | A janela do programa. |
| `mapa_ordem.csv` | A ordem e as seções do MAPA_ATUAL. Vai dentro do .exe. |
| `vasilhames.csv` | Quais produtos voltam em qual vasilhame e quantas garrafas cabem no casco. Vai dentro do .exe. |
| `cadastro_ajustes.csv` | Criado pela aba Produtos, ao lado do programa: produtos novos, alterados ou excluídos, por cima do cadastro do sistema. Não vai para o repositório. |
| `apelidos.csv` | (opcional) Nomes curtos para os produtos. |
| `tests/` | Testes das regras, para uma mudança nova não quebrar o que já funciona. |
| `criar_exe.bat` | Gera o .exe no seu computador. |

### Mudar a ordem do mapa sem gerar outro .exe

Coloque um `mapa_ordem.csv` editado **na mesma pasta do .exe**. O programa usa o de fora antes do que vai embutido.

### Produtos (aba Produtos e `cadastro_ajustes.csv`)

A aba **Produtos** mostra o cadastro de produtos escolhido na aba "Gerar folha" (referência, nome e a embalagem que o programa leu do nome). Dá para:

- **Procurar** pela referência ou por parte do nome, e **Mostrar** só os que você mudou, só os novos, os alterados, os excluídos ou os de **embalagem não reconhecida** (fundo amarelo).
- **Adicionar...** um produto que ainda não está no cadastro (referência + nome com a embalagem, ex.: `GUARANA ANTARCTICA KS 290ML RET CX 24X1`). A janela mostra na hora como o produto vai sair na folha e que embalagem foi lida. A referência de um produto fora do cadastro aparece nos avisos da tela, depois de gerar a folha.
- **Editar...** (ou dois cliques) para trocar o nome ou a embalagem de um produto.
- **Excluir** (ou Delete): o produto deixa de valer. Se ele vier no PDF, sai na folha com o nome do PDF e com o aviso de "fora do cadastro".
- **Desfazer minha mudança**: o produto volta a ser como está no sistema. Um produto novo é apagado.

A planilha do sistema **não é alterada**. As mudanças ficam no `cadastro_ajustes.csv`, ao lado do programa, e valem por cima do cadastro. Por isso não se perdem quando você exporta um cadastro novo do sistema. Produto novo fica em verde, alterado em azul e excluído em cinza. Na tela de gerar aparece quantas mudanças foram usadas.

### Vasilhames (`vasilhames.csv`)

O jeito mais fácil de mexer na lista é pela aba **Vasilhames** do programa:

- **Procurar** filtra por parte do nome (acento não importa), e a caixa **Vasilhame** mostra só um vasilhame (ou os produtos "sem vasilhame").
- **Adicionar...** cadastra um produto. Se o cadastro de produtos estiver escolhido, dá para escrever parte do nome e escolher da lista. O produto novo entra junto dos outros do mesmo vasilhame, então a ordem da folha não muda. Vasilhame novo vai para o fim.
- **Editar...** (ou dois cliques) muda o produto, o vasilhame ou as garrafas por casco. Se mudar as garrafas por casco, o programa pergunta e muda em todos os produtos daquele vasilhame.
- **Excluir** (ou a tecla Delete) tira o(s) produto(s) selecionado(s), depois de confirmar.

Cada mudança é gravada na hora no `vasilhames.csv` **ao lado do programa** e já vale para a próxima folha. Se o programa estiver numa pasta protegida do Windows, ele avisa que não conseguiu gravar; aí é só copiar o `FolhaDeCarga.exe` para outra pasta (Documentos, por exemplo). Atenção: quando sair um .exe novo com vasilhames novos, o arquivo que está ao lado do programa continua valendo no lugar do que vem embutido.

Por dentro, a lista é o `vasilhames.csv`, que também abre no Excel. Cada linha é um produto:

```
produto,vasilhame,garrafas_por_casco
COCA COLA KS 290ML RET,KS,24
SPRITE KS 290ML RET,KS,24
CERV HEINEKEN 600ML,Heineken 600ML,24
```

- **produto**: o nome do cadastro **sem** a embalagem (igual à coluna `base_cadastro` do `mapa_ordem.csv`). Acento não importa.
- **vasilhame**: o nome da linha na folha. Produtos com o mesmo nome somam juntos (ex.: todas as KS).
- **garrafas_por_casco**: quantas garrafas cabem no casco. Tem que ser o mesmo número em todas as linhas do mesmo vasilhame.
- A ordem dos vasilhames no bloco da folha é a ordem em que eles aparecem no arquivo.

Para mudar sem gerar outro .exe, coloque o `vasilhames.csv` editado **na mesma pasta do .exe**: ele tem prioridade sobre o que vai embutido. Pode salvar no Excel como "CSV (separado por vírgulas)" — o programa aceita vírgula ou ponto e vírgula. Se o arquivo tiver um erro (um número faltando, por exemplo), a tela diz a linha.

**Retornável esquecido:** se a carga tiver um produto com **RET**, **KS** ou **LITRINHO** no nome que não está no `vasilhames.csv`, a tela avisa ("parecem retornáveis mas NÃO estão no vasilhames.csv"). Aí é só adicionar ele na aba **Vasilhames**. Se for um produto RET que não tem casco para voltar, adicione com o **vasilhame vazio** (no arquivo: `FANTA GUARANA 2L RET,,`) e o aviso para.

### Apelidos (nomes curtos)

Crie um `apelidos.csv` na mesma pasta do .exe:

```
base,nome_curto
CERV ANTARTICA PILSEN 350ML,Antarctica Pilsen 350ML
```

A coluna `base` é o nome do cadastro **sem** a embalagem (FD 12X1, CX 24X1, UN...).

## Regras da folha

- Uma linha por produto, nome sem a embalagem; embalagens diferentes do mesmo produto ficam na mesma linha. Ex.: `Sprite 350ML — 12(FD); 2(C/6)`.
- **(FD)** = fardo de 12 (nos produtos de 1L ou mais, fardo de 6). Fardo de outro tamanho sai como (C/6), (C/18) etc. Ex.: Sprite Zero 350ML só tem FD 6X1, então sai `(C/6)`, nunca `(FD)`.
- **(CX)** e **(UN)**: caixa e unidade. Se o mesmo produto tem mais de um tamanho de caixa, a de 12 (ou, sem ela, a maior) fica (CX) e as outras viram (C/n).
- **Vasilhames que devem voltar:** no fim da folha, abaixo do TOTAL, aparece o bloco **VASILHAMES QUE DEVEM VOLTAR**, com uma linha em destaque (e um ☐) para cada vasilhame da carga, na ordem do mapa. As linhas dos produtos não mudam; a soma das garrafas acontece só nesse bloco, e ele não entra no TOTAL. Os vasilhames são:
  - **Refri 2L**: todo refrigerante 2L RET (Coca, Coca Zero, Fanta Laranja, Fanta Uva...). O casco leva **12 garrafas**: o programa soma as garrafas (FD 6X1 = 6) e divide por 12; o que sobra sai como UN. Ex.: 7 FD = 42 garrafas = `3 CX + 6 UN`.
  - **Coca 1L**: Coca-Cola 1L RET. Casco de **12 garrafas**.
  - **Coca NS 200ML**: Coca-Cola NS 200ML RET. Casco de **24 garrafas**.
  - **KS**: todo produto com "KS" no nome (Coca KS, Coca Zero KS, Fanta KS, Sprite KS...). Casco de **24 garrafas**. Meia caixa (12 UN) sai como `12 UN`; duas meias caixas fecham `1 CX`.
  - **300ML**: o Guaraná 300ML RET e as cervejas litrinho (Skol, Brahma Chopp, Antarctica, Original Litrinho) usam o mesmo vasilhame, numa linha só. A Original Litrinho entra mesmo sem RET no nome. Casco de **24 garrafas**.
  - **600ML**: toda cerveja 600ML com RET no nome (Skol, Brahma, Antarctica, Original, Amstel, Sub-Zero, Spaten RET...) e a **Cachaça 29 600ML RET**, que usa a mesma garrafa. A Amstel volta junto com as da Ambev. A Spaten DESC (descartável) não conta. Casco de **24 garrafas**.
  - **Heineken 600ML**: casco próprio de **24**, linha separada (conta toda Heineken 600ML, menos a DESC).
  - **Litrão 1L**: toda cerveja 1L com RET no nome (Skol, Brahma, Antarctica, Original). Casco de **12 garrafas**.
  - **Litrão Amstel e Glacial**: Amstel e Glacial Litrão 1L RET voltam juntas, num casco próprio de **12**, linha separada.
  - **Destilados**: Cachaça 51 965ML (normal, Ouro e Seleção), Cachaça Velho Barreiro 910ML, Aguardente Villa Velha 965ML, Cachaça 61 970ML RET, Vodka Moscowita RET 965ML, Cachaça Jamel 965ML e os Record de 900/960ML (Cana e Mel, Canelinha, Menta, Fernet, Amendoim, Coco, Cacau). O Corote Record e a Vodka Record de 500ML não contam. O casco leva **12 garrafas**: soma as garrafas e divide por 12, como no Refri 2L.

  Todo vasilhame tem um casco de tamanho fixo: o programa soma as garrafas (caixas e unidades) e divide pelo casco; o que sobra sai como UN. Para incluir ou mudar um vasilhame, edite o `vasilhames.csv` (veja "Vasilhames" acima).
- **Fonte 10** em toda a folha. A altura das linhas se ajusta para a folha caber em uma folha frente e verso; se o mapa for muito grande, a folha vai para 3 páginas (a fonte não diminui) e a tela avisa.
- Cada produto tem um quadradinho ☐ na coluna **OK**, para quem carrega ir marcando o que já subiu no caminhão.

## Pelo terminal

```
pip install -r requirements.txt
python gerar_folha_carga.py MAPA_A_2026_11_10.pdf --cadastro relatorio_Lista_de_produtos.xlsx
python -m pytest
```
