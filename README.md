# Comparador de Planilhas de Patrimônio

Aplicativo desktop em Python (sem necessidade de instalar bibliotecas externas) para leitura, comparação e geração de planilhas de patrimônio.

## Como executar

1. **Pelo Windows (recomendado):** Dê um duplo clique no arquivo `iniciar.bat`.
2. **Pelo terminal:**
   ```cmd
   python main.py
   ```

## Como usar

1. **Selecionar Planilha 1:** Escolha a primeira planilha (`.xlsx`, `.csv` ou `.xls`).
   - O sistema detecta automaticamente as abas e seleciona a coluna `plaquetasgiig` como chave (com opção de usar `plaqueta` como alternativa caso `plaquetasgiig` esteja vazia em alguma linha).
   - **Filtrar `invunidade`:** Digite no campo pesquisável para filtrar e marque uma ou mais unidades diretamente no dropdown (ou pelo botão **Selecionar...**). Ao filtrar `invunidade`, a Planilha 2 é automaticamente filtrada pela coluna **`Local`**, exibindo apenas a contagem de itens com match em `Local`.
2. **Selecionar Planilha 2:** Escolha a segunda planilha e selecione (ou deixe o sistema detectar automaticamente) o **Padrão da segunda tabela**:
   - **Padrão 1:** `Local | TIPO | PLAQUETA`
   - **Padrão 2:** `Local | Transferência | Plaqueta | Ano Bem | Bem | Estado de Conservação`
   - Por padrão, a aba **`planilha_comparação_oxy`** é selecionada automaticamente (quando existir no arquivo), assim como a coluna da plaqueta e a coluna `Local`.
3. **Configurar Opções e Código do Arquivo:**
   - Escolha se deseja ignorar zeros à esquerda, pontuação/espaços ou diferenças de maiúsculas/minúsculas.
   - Defina a **Pasta de Destino** e o **Formato** (`Excel (.xlsx)`, `CSV (.csv)` ou `Ambos`).
   - Informe apenas o **Código do arquivo**: o sistema gera o nome automaticamente no padrão **`{código} - {invunidade}`**. Quando mais de uma `invunidade` estiver selecionada, o sistema gera **relatórios separados**, um arquivo para cada unidade selecionada.
4. **Comparar e Gerar Planilhas:**
   - Clique em **Comparar e Gerar Planilhas** para processar, visualizar na tela e salvar os arquivos.
   - Utilize os filtros na tabela inferior para inspecionar os itens diretamente no aplicativo antes ou depois de abrir no Excel.
   - **Coluna de Número de Linhas e Seleção estilo Excel:**
     - **Coluna `Nº` à esquerda:** Antes da primeira coluna de dados, existe a coluna com a numeração sequencial das linhas (1, 2, 3...), idêntica à margem do Excel.
     - **Clique Simples (1 clique):** Ao clicar uma vez em qualquer lugar da linha (ou no número da linha), a linha inteira é selecionada automaticamente para cópia (ao pressionar `Ctrl+C` ou clicar em "Copiar Linha", copia a linha de dados tabulada).
     - **Duplo Clique (2 cliques):** Ao clicar duas vezes sobre uma célula específica, seleciona visualmente apenas aquela célula (com contorno verde de célula ativa estilo Excel) e a copia automaticamente para a área de transferência (além de permitir novo `Ctrl+C`).
   - **Copiar Linha e Copiar Célula:**
     - **Botões dedicados:** Utilize os botões **📋 Copiar Célula** e **📋 Copiar Linha** no rodapé da tabela.
     - **Menu de contexto (Botão direito):** Clique com o botão direito em qualquer célula/linha para abrir o menu com opções de copiar célula específica, copiar linha inteira tabulada (ideal para colar no Excel sem duplicar número de linha), copiar linha com cabeçalhos ou copiar todas as linhas visíveis.
     - **Atalhos de teclado:** Pressione `Ctrl+C` para copiar a seleção atual (linha se clicou uma vez, ou célula se clicou duas vezes) ou `Ctrl+Shift+C` para forçar a cópia da célula.
   - Clique em **Ver Detalhes na Página de Resultado** para carregar instantaneamente o arquivo gerado na nova página de visualização detalhada.

5. **Página "Visualizar Resultado" (Nova Aba):**
   - Permite carregar qualquer arquivo resultado gerado (`.xlsx` ou `.csv`).
   - **KPI Cards Executivos:** Mostra o total de itens da Planilha 1, Planilha 2, Duplicados, Apenas P1 e Apenas P2 (extraídos da aba `Resumo` ou calculados automaticamente).
   - **Faixa de Indicadores Extras:** Exibe as contagens de `Localizado = Sim` (verde), `Localizado = Não` (vermelho), itens de `Origem Dataflex` (amarelo), data/hora de geração e filtros aplicados.
   - **Seletor de Abas / Tabelas:** Alterne com um clique entre qualquer aba da planilha (`Terceira Tabela (Geral)`, `Duplicados (Em Ambas)`, `Apenas Planilha 1`, `Apenas Planilha 2`, `Resumo`, `Sem Plaqueta`).
   - **Filtros por Situação:** Filtre por `Todos`, `Duplicados`, `Apenas P1`, `Apenas P2`, `Sem Plaqueta`, `Não Encontrado (Vermelho)` ou `Dataflex (Amarelo)`.
   - **Busca em Tempo Real e Ordenação:** Digite no campo de busca para filtrar registros instantaneamente e clique nos cabeçalhos das colunas para ordenar de forma crescente (▲) ou decrescente (▼).
   - **Destaque Visual Idêntico ao Excel:** Linhas vermelhas para itens não encontrados (`Localizado = Não`), amarelas para `origem = dataflex`, verdes para duplicados, azuis para P1 e laranjas para P2.
   - **Botões Rápidos:** Recarregar o arquivo ou **Abrir no Excel** diretamente pela interface.

## Estrutura da Terceira Tabela Gerada

Por padrão, todas as abas de comparação geradas contêm as seguintes colunas essenciais:
`Tabela de Origem`, `Situação`, `Número da Plaqueta`, `Plaqueta P1 (plaquetasgiig)`, `Plaqueta P2 (PLAQUETA)`, `Resumo Planilha 1` e `dsestadoconservacao` (vinda da Planilha 1; caso precise de todas as colunas originais das duas tabelas, basta marcar a opção **Incluir colunas extras originais na saída** na tela).

- Caso a Planilha 2 contenha a coluna opcional **`Localizado`** (`Sim` / `Não`), o relatório inclui automaticamente as colunas **`Localizado`**, **`Qtd Encontrado (Sim)`** e **`Qtd Não Encontrado (Não)`** (além dos totais na aba **Resumo**), destacando em **vermelho** a linha inteira dos itens marcados como **`Não`**.
- Caso a Planilha 1 possua a coluna **`origem`** com valor **`dataflex`**, a linha correspondente na planilha resultado (e na pré-visualização) é destacada em **amarelo**.

- **Terceira Tabela (Geral):** Lista consolidada contendo todos os itens, identificando a tabela de origem e a situação de cada item.
- **Duplicados (Em Ambas):** Apenas os itens presentes nas duas planilhas.
- **Apenas Planilha 1:** Itens da primeira tabela que **não foram encontrados** na segunda tabela.
- **Apenas Planilha 2:** Itens da segunda tabela que **não foram encontrados** na primeira tabela.
- **Resumo:** Totais, contagens de duplicidades internas e linhas sem número de plaqueta.

## Testes automatizados

Para executar os testes unitários e de interface:
```cmd
python tests.py
```

