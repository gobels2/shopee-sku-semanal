# shopee-sku-semanal

Um script, e uma skill do Claude Code, para quem vende na Shopee e quer as unidades pagas de cada SKU.

English: [README.en.md](README.en.md)

![A exportação da Shopee com 7 linhas e soma simples de 29 vira um CSV com 4 SKUs e 17 unidades pagas](assets/cover.png)

Aponte para a exportação `parentskudetail` da Shopee e ele vai:

1. **Tirar a contagem em dobro.** A linha do anúncio que só repete a soma das variações não conta.
2. **Juntar os anúncios do mesmo SKU.** As unidades somam e fica o ID do anúncio que está no ar.
3. **Gravar um CSV.** Uma linha por SKU, do mais vendido para o menos vendido, pronto para o Excel em português.

Roda no seu computador. Sem conta. Sem chave de API. Só com o Python, sem instalar mais nada.

## Por que isso existe

A exportação da Shopee tem uma linha para o anúncio e uma linha para cada variação. Quem soma a coluna conta a mesma venda duas vezes. Além disso, um SKU pode estar em mais de um anúncio.

Eu fiz isso porque preciso desse número toda semana. Serve para quem vende na Shopee e controla o estoque ou a reposição por SKU.

![Antes: a planilha com as linhas repetidas marcadas e soma 29. Depois: o CSV com 4 SKUs e 17 unidades](assets/antes-depois.png)

No exemplo da imagem, a soma simples dá 29. O número certo é 17. Os dados são inventados e estão na pasta [exemplos](exemplos).

## O que você precisa

- [Python](https://www.python.org/downloads/) 3.9 ou mais novo. Eu testei com o 3.12. No Windows, marque "Add python.exe to PATH" na instalação.
- [Git](https://git-scm.com/downloads), para copiar o repositório.
- A exportação de desempenho de produtos da Central do Vendedor da Shopee, em português. O nome do arquivo começa com `parentskudetail` e termina com `.xlsx`.
- [Claude Code](https://claude.com/claude-code), só se você quiser usar como skill.

## Instalação

```
git clone https://github.com/gobels2/shopee-sku-semanal "$HOME/.claude/skills/shopee-sku-semanal"
```

Para conferir, rode:

```
ls "$HOME/.claude/skills/shopee-sku-semanal"
```

Deu certo quando a lista mostra o arquivo `sku_unicos.py`.

### Nunca usou um terminal?

**Windows**

1. Aperte a tecla Windows, digite `powershell` e aperte Enter.
2. Copie o primeiro bloco acima, clique com o botão direito na janela para colar e aperte Enter.
3. Espere aparecer uma nova linha vazia. Faça o mesmo com o segundo bloco e procure `sku_unicos.py` na lista.

Se aparecer que o termo `git` não é reconhecido, falta o Git. Instale o [Git](https://git-scm.com/downloads), feche a janela, abra uma nova e repita os passos.

**macOS**

1. Aperte Command e Espaço, digite `terminal` e aperte Enter.
2. Copie o primeiro bloco acima, aperte Command e V para colar e aperte Enter.
3. Espere aparecer uma nova linha vazia. Faça o mesmo com o segundo bloco e procure `sku_unicos.py` na lista.

Se o terminal disser que não encontrou o `git`, ou pedir para instalar ferramentas de desenvolvedor, falta o Git. Instale, abra uma nova janela e repita os passos.

## Como usar

### Com o Claude Code

Abra o Claude Code, arraste o arquivo para a conversa e escreva:

```
aqui está a exportação da Shopee
```

O Claude roda o script, mostra o resumo e diz onde está o CSV.

### Sem o Claude

Primeiro, teste com o exemplo:

```
cd "$HOME/.claude/skills/shopee-sku-semanal"
python sku_unicos.py exemplos/parentskudetail.exemplo.xlsx --saida teste.csv
```

No macOS, escreva `python3` no lugar de `python`. Deve aparecer:

```
Linhas lidas: 7
SKUs: 4
Unidades pagas: 17 (a soma simples da coluna daria 29)
CSV: teste.csv
```

Depois, use o seu arquivo. Escreva `python sku_unicos.py`, um espaço, e arraste a exportação para a janela do terminal. O caminho aparece sozinho. Aperte Enter.

O CSV fica ao lado da exportação, com o mesmo nome e o final `.sku-unicos.csv`. Para escolher outro lugar, use `--saida`.

## O que ele não faz

- Não entra na sua conta da Shopee. Você baixa a exportação.
- Não lê a exportação em outro idioma. Os títulos das colunas precisam estar em português.
- Não calcula receita, taxa nem margem. Só unidades de pedidos pagos.
- Não adivinha. Se falta uma coluna, ou se o ID ou as unidades de uma linha não são um número inteiro, ele para, diz o motivo em uma linha e não grava o CSV. Unidades escritas como `1.234` ou `1,234` valem 1234, porque o separador é de milhar.
- Não junta SKUs escritos de forma diferente. `BONE-01` e `bone-01` são dois SKUs.
- Não controla o Excel. Ao abrir o CSV, o Excel tira os zeros à esquerda de um SKU que só tem números.

## Como funciona

São três regras:

1. A linha do anúncio que repete a soma das variações não conta. Um anúncio sem variação mantém a linha dele.
2. Uma variação sem SKU usa o SKU do anúncio.
3. Os anúncios do mesmo SKU viram uma linha. As unidades somam. O ID é o do anúncio que está no ar. Se há mais de um no ar, ou nenhum, é o do que mais vendeu.

Um anúncio sem nenhum SKU fica em uma linha própria, com o nome `(sem SKU)`, e o resumo avisa.

A linha `(diferença no anúncio)` traz as unidades que estão na linha do anúncio e em nenhuma variação. Se a linha do anúncio tem menos que a soma, valem as variações, e nos dois casos o resumo avisa.

Para rodar os testes: `python -m unittest`

## Créditos e licença

MIT. Veja [LICENSE](LICENSE).

- Bricolage Grotesque: a fonte das imagens, licença SIL OFL 1.1

O nome Ohna, a marca e a arte da capa não fazem parte da licença MIT.

Feito por [Leo Göbel](https://github.com/gobels2) com Claude Code · [ohna.net](https://ohna.net)
