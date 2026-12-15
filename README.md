# RAG local com Ollama

Consulte [DOCUMENTACAO.md](DOCUMENTACAO.md) para a descrição detalhada da arquitetura, ingestão de arquivos, busca, cálculos, relatórios, gráficos e configuração.

Aplicativo Streamlit para consultar arquivos `.xlsx`, `.csv`, `.json` e `.pdf` da pasta `data` usando embeddings e um modelo de conversa servidos pelo Ollama.

Os cálculos de soma, média, contagem, filtros e agrupamentos usam Pandas para operar em colunas e grupos, em vez de percorrer cada registro em loops Python.

## Executar

1. Instale e inicie o [Ollama](https://ollama.com/).
2. Baixe os modelos padrão:

   ```bash
   ollama pull llama3.2
   ollama pull nomic-embed-text
   ```

3. Instale as dependências Python e inicie a interface:

   ```bash
   python -m venv .venv
   source .venv/bin/activate
   pip install -r requirements.txt
   streamlit run app/main.py
   ```

No Windows, ative o ambiente com `.venv\Scripts\activate`.

Os CSVs são lidos diretamente em DataFrames Pandas, mantidos em cache enquanto os arquivos não mudarem. A busca indexa os registros em `.search_index.sqlite3`; primeiro localiza candidatos por texto e usa embeddings do Ollama apenas para reordenar até 40 candidatos. Assim, o app não gera nem guarda um embedding por registro. A criação inicial do índice SQLite ainda percorre os dados e mostra progresso, mas não ocupa a GPU gerando um milhão de embeddings; nas próximas execuções, o índice é reutilizado. Alterações nos arquivos causam uma reconstrução. Para usar outro endereço do Ollama, defina `OLLAMA_URL`; os modelos podem ser selecionados na barra lateral.

Essa busca é híbrida: a etapa textual ordena os registros por relevância BM25 à pergunta. Até 40 registros, embeddings fazem um reranking semântico. Amostras maiores usam os primeiros resultados BM25 e são analisadas em lotes, com uma chamada ao Ollama por lote e chamadas adicionais para sintetizar lotes grandes; por isso, 10.000 registros podem levar bastante tempo. A ordenação identifica relevância para a pergunta, não uma importância global dos registros. Uma busca textual também pode deixar passar registros quando a pergunta usa apenas sinônimos sem termos em comum com os dados.

CSV usa a primeira linha como cabeçalho; o app identifica separadores comuns (vírgula, ponto e vírgula, tabulação ou barra vertical) e tenta ler UTF-8 ou Windows-1252. JSON pode conter uma lista de objetos, um objeto único, ou um objeto com listas de registros. Objetos JSON aninhados são convertidos em colunas com nomes como `cliente.nome`.

## Como as respostas são calculadas

Pedidos de relatório (por exemplo, “faça um relatório de todos os tipos de crime”) criam um perfil Pandas calculado sobre a base inteira: distribuições de categorias, valores ausentes, estatísticas numéricas e períodos disponíveis. O app também apresenta gráficos de categorias, séries temporais e distribuições numéricas, além de mapas quando existem colunas de latitude e longitude. O Ollama transforma o perfil em texto; não recebe um milhão de linhas. Para contagens, somas, médias, mínimos, máximos e agrupamentos pedidos diretamente, o app calcula o resultado com Pandas sobre todos os registros da tabela escolhida; o modelo não calcula nem inventa o valor.

Perguntas descritivas usam busca híbrida e analisam por padrão uma amostra de 1.000 registros, ajustável entre 5 e 10.000 na barra lateral. Amostras acima de 40 são resumidas em lotes antes da resposta final para manter cada solicitação dentro do contexto do modelo. Uma amostra de 10.000 pode exigir muitas chamadas e demorar; para relatórios gerais, prefira o perfil Pandas da base completa.

O planejador usa o modelo para mapear a pergunta aos nomes das colunas. Se não conseguir identificar uma operação e uma tabela válidas, o app volta à busca semântica. Para consultas financeiras ou decisões importantes, confira a tabela e as linhas consideradas na resposta.
