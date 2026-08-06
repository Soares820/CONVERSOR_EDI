# Gerador de EDI — Pedido CIGAM

Converte a planilha de pedido no arquivo TXT posicional do EDI Pedido CIGAM, calculando o saldo Flex e aplicando as regras comerciais da Mr. Cook.

**Arquivo único, sem instalação, sem servidor.** Tudo roda no navegador: a planilha é lida localmente e o TXT é montado em memória. Nenhum dado trafega pela rede.

```
gerador-edi-cigam.html          a ferramenta inteira
MANUAL_Gerador_EDI_CIGAM.md     manual de uso, para quem opera
```

---

## Como usar

Abra o `gerador-edi-cigam.html` em qualquer navegador atual. É só isso.

### Distribuição

A ferramenta é um arquivo só, então distribuir é copiar. Duas opções, em ordem de preferência:

**Publicar no IIS do servidor** e acessar por URL. Atualizar é substituir um arquivo, e todo mundo passa a usar a versão nova na hora. Resolve o problema de cópias antigas na pasta de downloads.

**Pasta compartilhada na rede.** Duplo clique no arquivo. Funciona, mas cada um pode acabar com uma cópia local desatualizada.

O cabeçalho mostra um **carimbo de data e hora** da versão. É a forma de confirmar qual cópia está aberta.

### Dependência externa

Uma só: a biblioteca **SheetJS**, carregada de CDN, que lê o `.xlsx`.

```html
<script src="https://cdnjs.cloudflare.com/ajax/libs/xlsx/0.18.5/xlsx.full.min.js"></script>
```

Sem internet, o restante da página abre mas a leitura de planilha não funciona. Para uso totalmente offline, baixe o `xlsx.full.min.js` e troque o `src` por um caminho local.

---

## Estrutura interna

Um único arquivo com três blocos: `<style>`, marcação e `<script>`. Não há build, não há dependência de pacote.

### Leitura da planilha

Três caminhos, escolhidos pelas abas presentes:

| Aba encontrada | Leitor | Observação |
|---|---|---|
| `Itens` | `lerModeloEDI` | modelo próprio |
| `Ped` | `lerModeloCSSB` | modelo da Mr. Cook |
| qualquer outra | `detectar` + `lerGenerico` | varre as abas e casa as colunas pelo nome do cabeçalho, com painel de ajuste manual |

O modelo CSSB lê os itens da aba `Ped`, os preços negociados da aba **`Flex`** e o IPI da `PedFlex`.

> A aba `Flex` é a fonte oficial do negociado: é onde a planilha calcula original e Flex lado a lado. Ler da `PedFlex` produzia saldo zerado.

### Mapa de células — modelo CSSB

Constante `CEL_CSSB`, em pares `[linha, coluna]` com índice zero.

| Campo | Célula |
|---|---|
| Representante | `A110` |
| DR / CR | `D110` / `F110` |
| Condição de pagamento | `D9` |
| Frete | `L9` |
| Faturamento | `O3` |
| Observação | `C11` |
| Ordem de compra | `I3` |
| Descontos | `B6` a `F6` |

Colunas da aba `Flex`, constante `CF`:

```
A código · C MV · D/E/F qtd, preço e total ORIGINAIS
G/H/I/J caixas, qtd, preço e total FLEX · K saldo · L percentual
```

A linha 3 da `Flex` corresponde à linha 14 da `Ped` — daí o deslocamento `FLEX_OFF = 11`.

### Montagem do arquivo

`build(parte)` devolve o TXT completo. Toda posição é escrita por `place(buffer, coluna, texto)`, com o número do campo no comentário ao lado:

```js
place(I, 23,  padAlfa(it.codigo, 20));        // 3  CodigoMaterial
place(I, 79,  padNum(preco, 15, 5));          // 8  PrecoUnitario
place(I, 544, padNum(it.precoOrig, 15, 5));   // 42 PrecoOriginal
```

Regras do layout, aplicadas por `padAlfa` e `padNum`:

- alfanumérico à esquerda, brancos à direita
- numérico à direita, zeros à esquerda, sem separador
- datas em `DDMMAA`
- registro `P` com **1.420** colunas, `I` com **1.172**
- saída em Windows-1252 com quebra CRLF

---

## Regras de negócio implementadas

### Faturamento dividido

Constante `REGRAS`, lida de `Ped!O3`:

| Código | Partes |
|---|---|
| `1` | 100% — um arquivo |
| `2` | 50 / 50 — dois arquivos |
| `3` | 30 / 70 — dois arquivos |

O fator entra no **preço unitário**; os totais do cabeçalho são recalculados sobre os itens já reduzidos, e não sobre o valor cheio.

`precoDaParte` dá o resto à última parcela, de modo que a soma das partes devolva exatamente o preço original — sem centavo perdido no arredondamento.

Cada parcela recebe sufixo `A` e `B` na referência do pedido, para o CIGAM não tratá-las como o mesmo pedido.

### Número do pedido

Não é digitado. `refPedido()` gera uma referência temporária no formato `TDDMMAAHHMM`, igual no registro `P` e nos itens, que vai também no campo 73 `PedidoExterno`.

**Exige "Buscar código do pedido do TXT" desmarcada** na rotina de importação — senão o CIGAM adota a referência em vez do sequencial dele.

### Zeros à esquerda

`codigoDe(bruto, exibido, minimo)` recupera zeros que o Excel perde ao guardar `007152` como o número `7152` com máscara de exibição.

Só aceita o texto formatado quando ele é o mesmo número com zeros à frente — separador de milhar e símbolo de moeda não enganam. Aplicado ao código do material, representante, condição de pagamento e ordem de compra.

### Conversão do frete

Os códigos se cruzam entre planilha e ERP:

| Planilha | | EDI | CIGAM |
|---|---|---|---|
| `1` | FOB | `2` | Destinatário (FOB) |
| `2` e `3` | CIF | `1` | Emitente (CIF) |

Os campos são listas com as quinze opções da tabela do CIGAM, o que impede código inexistente.

### Descontos em cascata

Multiplicam-se, não se somam: `10% × 12% × 8%` dá **27,14%**, não 30%.

O envio dos percentuais no arquivo vem **desligado**, porque o preço líquido já os contém — enviá-los junto faria o CIGAM descontar duas vezes.

---

## Configuração

Os parâmetros ficam salvos em `window.name`, não em `localStorage`, para funcionar também quando a página é aberta por `file://`.

`CFG_V` versiona a configuração. Ao subir esse número e listar campos em `revisados`, os valores antigos salvos no navegador são descartados e o novo padrão entra — útil quando um padrão se revela errado.

```js
const CFG_V = 9;
const revisados = (o._v||1) < CFG_V
  ? ['controlePed','centroCtrl','especie','situItem','situacao','tipoOper',
     'freteFOB','freteCIF'] : [];
```

### Padrões atuais

```
unidade de negócio  001        situação do pedido  A
UF                  SC         situação do item    A
controle do pedido  16         espécie do item     R
centro de controle  16         conta gerencial     10.01.01
controle do item    15         tabela de preço     001
centro de armaz.    001        mercado             01 · portador G01
```

**Tipo de operação fica vazio** de propósito: o CIGAM aplica a regra fiscal.

---

## Temas

Toda a camada de cor vive em variáveis CSS, com dois conjuntos: `:root` para o claro e `[data-tema="escuro"]` para o escuro. Nenhuma cor literal sobra no corpo da folha, então o tema troca sem retoque local.

Ao mexer no CSS, **use variáveis**. Uma cor fixa vai parecer certa num tema e quebrar no outro.

---

## Verificação

O comportamento é testável fora do navegador simulando o DOM:

```bash
node -e "
const fs=require('fs');
const h=fs.readFileSync('gerador-edi-cigam.html','utf8');
const js=h.split('<script>').pop().split('</script>')[0];
new Function(js);            // valida a sintaxe
"
```

Foi assim que se conferiu a divisão de faturamento, a recuperação de zeros e o download por parcela. Vale repetir a qualquer mudança no `build`.

**Invariantes que não podem quebrar:**

- registro `P` com 1.420 colunas e `I` com 1.172
- campo 1 idêntico no `P` e em todos os `I`
- soma das parcelas igual ao total cheio
- saída representável em Windows-1252

---

## Armadilhas conhecidas

**Colisão de classe CSS.** `.dv` já foi usada por dois componentes diferentes, e a regra de um esmagou o outro. Ao criar classe curta, verifique se o nome já existe.

**Downloads em sequência.** O navegador bloqueia o segundo arquivo disparado no mesmo gesto. Cada arquivo precisa do seu botão.

**Cópias antigas.** Cada download cria um arquivo novo na pasta. O carimbo de versão no cabeçalho existe para identificar qual está aberta.

**Placeholder parece valor.** Texto cinza dentro de campo vazio foi confundido com conteúdo preenchido mais de uma vez. Valores sugeridos hoje são `value` de verdade, com fundo âmbar e borda tracejada.

---

## Em aberto

- **O que diferencia o segundo pedido** nas regras `2` e `3`, além do valor. Hoje os dois arquivos só mudam na referência e nos valores.
- **Confirmar o código de frete** em pedido de teste. O campo nunca havia sido enviado; o CIGAM vinha usando o cadastro do cliente.
- **Confirmar Controle do item** (`15`) e **Centro de armazenagem** (`001`), herdados do arquivo de referência inicial.
- **Ler a regra de faturamento também da aba `PrintFlex`**, se ela já calcular o líquido com o percentual aplicado — evita recalcular e divergir da planilha.

---

## Referências

- `EDI_PEDIDO_CIGAM.pdf` — layout oficial: tabela 14 (Pedido) e 196 (ItemPedido)
- `MANUAL_Gerador_EDI_CIGAM.md` — manual de uso
