# Contabilidade Pessoal

Site de contabilidade pessoal que lê e grava numa **Planilha Google**, no mesmo modelo do Tarefas de Casa:

- **Planilha Google**: é o banco de dados. Tudo fica na aba **Lançamentos**.
- **Apps Script** (`apps-script/Code.gs`): colado na planilha e publicado como App da Web. Lê e grava as abas.
- **Site** (`index.html`): uma página só, feita para o celular, publicada no GitHub Pages. Pede senha.

## Telas

| Tela | O que faz |
|---|---|
| ➕ Lançar | Saída, entrada ou investimento: valor, data, conta, categoria, descrição, responsável, texto do extrato e observação. |
| 📋 Extrato | Lançamentos do mês numa tabela igual à aba Gastos Diários (Dia, Conta, Extrato, Entrada, Saída, Investimento, Resp, Classificação, Descrição, Obs), com filtro por conta e um ✔ por linha para marcar o que já foi conferido com o extrato do banco (coluna "Conferido" na aba Lançamentos). Também tem a vista em lista. Toque numa linha para editar. |
| 📊 Mês | Receitas e despesas do mês, gráfico de pizza das despesas, Projetado x Realizado por categoria, poupança e transferências. Botão para editar o projetado ou copiar de outro mês. |
| 💰 Créditos | Crédito (direito de uso) de cada categoria com planejado: o que sobra fica guardado para ela nos meses seguintes; gastar a mais diminui. Dá para passar crédito de uma categoria para outra (fica registrado na aba Créditos). |
| 📅 Receita x Despesa | Tabela igual à aba Receita x Despesa: uma linha por categoria, e para cada mês Projetado, Realizado, Poupança, Retido, Disponível, Diferença e %, com Total recebido, Total despesa e Total efetivo. Filtro por pessoa responsável e por mês. Toque num Realizado para ver os lançamentos. Na outra aba, o resumo do ano e a perspectiva. |
| 🛒 Preços | Comparativo de preços: anote item, marca, loja, quantidade e unidade (g, kg, ml, L, un, maço, pacote, dúzia), preço e se estava em promoção. Mostra o preço por kg/litro/unidade, média cheia e em promoção, loja e dia da semana mais baratos, dias de promoção de cada loja e quanto tempo o item dura em casa (pelo campo "Dura (dias)" ou pelo intervalo entre compras), com custo por dia e por mês. |
| 🧪 Teste de marca | Teste de marcas do mesmo item: data, marca, quem testou, notas de 1 a 5 (rendimento, sabor, textura) e observações. Mostra a marca vencedora e a de melhor custo-benefício (nota ÷ preço por unidade da aba Preços). |
| 💳 Dívidas | Dívidas do Serasa (ou de onde for): quem cobra, valor da dívida, oferta à vista ou parcelada, prazo da oferta, de quem é o CPF e a situação (Em aberto → Negociando → Acordo fechado → Quitada, com parcelas pagas). Mostra o total devido, o total pagando as ofertas avisa as ofertas que vencem em até 7 dias e marca 🚫 negativada e ⚖️ mais de 5 anos (pode estar prescrita) pela coluna "Data da dívida". Aba **Dívidas**; as 6 dívidas do Serasa de 20/12/2026 entram sozinhas na primeira vez. |
| 🏦 Saldos | 💵 A receber (receita planejada que já venceu e não entrou, ex.: faxina da Alana, e quanto a pessoa gastou a mais do que recebeu), Saldo Contas (Conta, Início, Fim, Saldo inicial, Entrada, Saída, TOTAL), totais por responsável e Entrada x Saída de cada conta. |
| 🍫 Doces | Custos e vendas da conta Doces por classificação e mês a mês. |
| ✅ Conferência | Marca os meses conferidos (extrato x planilha e notas x planilha). |
| ⚙️ Cadastros | Acrescenta, renomeia e tira categorias; acrescenta e tira responsáveis; cria, renomeia e apaga contas e define o saldo inicial. |

## Abas da planilha

| Aba | Colunas |
|---|---|
| Lançamentos | ID · Carimbo · Data · Conta · Extrato · Entrada · Saída · Investimento · Responsável · Categoria (só a classificação, ex.: "Study - Church") · Descrição · Obs · Origem · Conferido |
| Categorias | Classificação (pode ser composta, ex.: "Study - Church") · Responsável |
| Responsáveis | Coluna A: Alana, Izaura, Samuel... |
| Contas | Conta · Responsável · Saldo inicial · Data do saldo inicial |
| Orçamento | Mês (AAAA-MM) · Categoria (classificação) · Tipo (Receita/Despesa) · Projetado · Responsável |
| Conferência | Mês (AAAA-MM) · Extrato x Planilha · NFs x Planilha · Obs |
| Créditos | ID · Carimbo · Mês · De · Para · Valor · Obs (créditos passados entre categorias; "(geral)" = fora das categorias) |
| Preços | ID · Carimbo · Data · Dia · Item · Marca · Local · Unidade · Quantidade · Preço · Promoção · Preço por unidade · Obs · Origem · Dura (dias) |
| Dias de promoção | Local · Dia da semana · O que costuma ter · Obs |
| Testes de marca | ID · Carimbo · Data · Item · Marca · Quem testou · Rendimento · Sabor · Textura · Nota geral · Obs |
| Config | Ignorar nos totais · Palavras de poupança · Conta dos doces · Dias logado |

As abas antigas (Gastos Diarios Lana, Gastos Diários Samu, Diários Doces...) **não são alteradas**: ficam como arquivo.

## Instalação

1. Suba o arquivo `.xlsx` no Google Drive e abra com **Planilhas Google** (Arquivo → Salvar como Planilhas Google).
2. Na planilha, abra **Extensões → Apps Script**. Clique em **＋ → Script**, dê o nome **Contabilidade** e cole o `apps-script/Code.gs`. Salve.
   Se a planilha já tiver outros scripts (como o "ocultar.colunas"), deixe-os como estão: este código não usa `onOpen`, então os dois menus convivem.
3. No começo do arquivo, escreva a senha do site entre as aspas de `const NOVA_SENHA = '';` e salve.
4. Escolha a função **prepararTudo** e clique em ▶ Executar (autorize na primeira vez). Ela cria as abas, copia os dados
   antigos para Lançamentos (pode rodar de novo sem duplicar) e grava a senha. O resultado aparece no registro de execução.
   Depois **apague a senha** de `NOVA_SENHA` e salve de novo.
   No computador, a planilha também ganha o menu **💰 Contabilidade** (no app do celular, menus personalizados não aparecem).
5. Na aba **Contas**, preencha o **Saldo inicial** e a **Data do saldo inicial** de cada conta, para o saldo bater com o banco.
6. No Apps Script: **Implantar → Nova implantação → App da Web**, executar como **Eu**, acesso **Qualquer pessoa**. Copie o endereço que termina em `/exec`.
7. No GitHub: **Settings → Pages → Deploy from a branch → main / (root)**.
8. Abra o site, cole o endereço do App da Web (fica salvo no aparelho) e entre com a senha.
   Para não precisar colar em cada aparelho, coloque o endereço em `API_URL_PADRAO`, no começo do `<script>` do `index.html`.

Quando mudar o `Code.gs`, faça **Implantar → Gerenciar implantações → ✏️ → Nova versão** para o site pegar a mudança sem trocar o endereço.

## Segurança

- Todas as funções do site exigem login. A senha fica guardada só como hash nas propriedades do Apps Script.
- O login vale por 30 dias no aparelho (muda na aba Config, "Dias logado"). Trocar a senha desloga todos os aparelhos.
- Só as funções da lista `API_SITE` no `Code.gs` podem ser chamadas pelo site.

## Publicação no Cloudflare

O site é publicado como Worker com arquivos estáticos (`wrangler.jsonc`). Só o `index.html` vai para o ar;
o `.assetsignore` deixa de fora o Apps Script, este README e a configuração. Com o repositório ligado ao
Cloudflare (Workers & Pages → Importar repositório), cada envio para a branch `main` publica o site de novo.

## Classificação e responsável

Na planilha, a coluna Categoria guarda só a classificação (que pode ter partes separadas por " - ", como "Study - Church") e o responsável fica na coluna Responsável. Na primeira vez que o código novo roda (ou ao rodar `prepararTudo`), os nomes antigos como "Samuel - Church" e "Study Church - Alana" são separados automaticamente (Config: "Categorias separadas" = sim).
