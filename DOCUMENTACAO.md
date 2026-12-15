# Documentação do projeto

## Visão geral

Este projeto é um aplicativo local feito com Streamlit para explorar arquivos tabulares usando Pandas e conversar com um modelo servido pelo Ollama. Ele oferece três caminhos para responder perguntas:

1. **Relatórios gerais**, com estatísticas e distribuições calculadas sobre todos os registros por Pandas, acompanhados de gráficos quando há colunas adequadas.
2. **Cálculos e agrupamentos**, nos quais o modelo interpreta a pergunta e o Pandas executa a operação na tabela completa.
3. **Busca descritiva**, que encontra registros relevantes por texto e pede ao Ollama que os analise.

Os caminhos são distintos: o Ollama ajuda a interpretar e redigir respostas, enquanto os resultados numéricos de relatórios e agregações são calculados pelo Pandas.

## Componentes

- `app/main.py`: interface Streamlit, carregamento dos arquivos, indexação, busca, cálculos, relatórios e gráficos.
- `data/`: diretório de entrada. O app lê arquivos `.xlsx`, `.csv`, `.json` e `.pdf` encontrados diretamente nessa pasta.
- `.search_index.sqlite3`: índice local de texto completo usado na busca descritiva. É criado automaticamente na raiz do projeto.
- `requirements.txt`: dependências Python.

## Requisitos e configuração

### Requisitos do sistema

- **Sistema operacional:** Linux, macOS ou Windows, com suporte a Python e ao Ollama.
- **Python:** versão compatível com as dependências listadas em `requirements.txt` (Python 3.10 ou superior recomendado).
- **Memória e armazenamento:** espaço em disco para os arquivos em `data/`, o ambiente Python, os modelos Ollama e o índice `.search_index.sqlite3`. A memória necessária depende do tamanho das planilhas e PDFs carregados; bases grandes podem exigir vários gigabytes de RAM.
- **Ollama:** instalado e em execução, acessível pela máquina onde o Streamlit está rodando. O uso de GPU é opcional; sem GPU compatível, o Ollama pode executar os modelos pela CPU, geralmente com menor velocidade.
- **Modelos Ollama:** `llama3.2` para conversa e `nomic-embed-text` para reranking semântico em buscas pequenas.
- **OCR para PDFs digitalizados:** não está incluído no app. PDFs compostos por imagens precisam ter o texto reconhecido previamente por uma ferramenta de OCR.

Os modelos padrão são `llama3.2` para conversa e `nomic-embed-text` para embeddings. Baixe-os uma vez:

```bash
ollama pull llama3.2
ollama pull nomic-embed-text
```

Instale as dependências e inicie a aplicação na raiz do projeto:

```bash
python -m venv .venv
source .venv/bin/activate
pip install -r requirements.txt
streamlit run app/main.py
```

No Windows, ative o ambiente virtual com `.venv\Scripts\activate`.

Na barra lateral da aplicação é possível alterar o endereço do Ollama, o modelo de conversa, o modelo de embeddings e o número de registros usados na busca descritiva. As variáveis `OLLAMA_URL`, `OLLAMA_CHAT_MODEL` e `OLLAMA_EMBED_MODEL` também definem os valores iniciais; o endereço padrão é `http://localhost:11434`.

## Arquivos de entrada

Coloque os arquivos em `data/`. O programa detecta as extensões `.xlsx`, `.csv`, `.json` e `.pdf`, sem diferenciar maiúsculas de minúsculas.

- **Excel (`.xlsx`)**: cada planilha com cabeçalho é carregada como uma tabela independente. A primeira linha da planilha é usada como nomes das colunas.
- **CSV (`.csv`)**: a primeira linha é o cabeçalho. O separador é detectado entre vírgula, ponto e vírgula, tabulação e barra vertical. O leitor tenta UTF-8 com BOM e Windows-1252.
- **JSON (`.json`)**: aceita uma lista de registros, um objeto único ou um objeto com propriedades que contenham listas. Objetos aninhados são achatados em nomes de coluna como `cliente.nome`; listas dentro de um campo são guardadas como texto JSON.
- **PDF (`.pdf`)**: o texto é extraído página a página. Cada página vira um registro com o número da página e o texto extraído, podendo ser localizada pela busca descritiva. PDFs digitalizados como imagem não têm texto extraível; precisam passar por OCR antes de serem adicionados. O conteúdo PDF é destinado à busca e análise textual, não a agregações tabulares estruturadas.

Linhas totalmente vazias são descartadas. Se houver arquivos inválidos ou incompatíveis, a mensagem de erro aparece na página.

## Leitura, cache e barra de progresso

Ao abrir ou atualizar a página, o app calcula uma assinatura baseada nos nomes, tamanhos e datas de modificação dos arquivos. Os DataFrames ficam no estado da sessão Streamlit entre as atualizações da interface. Se a assinatura mudar, os dados são lidos novamente.

A área de status mostra duas etapas: leitura dos arquivos e preparação do índice textual. Isso permite acompanhar a carga inicial, que pode demorar em bases grandes. O cache de DataFrames fica associado à sessão do app; o índice SQLite é persistente no disco.

## Índice e busca descritiva

O índice SQLite usa FTS5 para indexar o texto de cada registro e procurar termos da pergunta. Na primeira execução, ou quando os arquivos mudam, o app percorre as tabelas e recria esse índice em lotes de até 2.000 linhas. Nas execuções seguintes, se a assinatura da base não mudou, o índice existente é reutilizado.

Na busca descritiva, os resultados textuais são ordenados por relevância BM25. Para buscas pequenas (até 40 registros), o app também solicita embeddings ao Ollama e os usa para reordenar semanticamente os candidatos. Para amostras maiores, usa os primeiros resultados textuais e os processa em lotes, sem gerar embedding para cada linha da base.

O controle **Registros enviados ao modelo** varia de 5 a 10.000 e começa em 1.000. Amostras grandes são divididas em lotes de até 100 registros e aproximadamente 20.000 caracteres; o Ollama resume os lotes e, se necessário, sintetiza as sínteses antes de produzir a resposta. Isso pode exigir muitas chamadas e levar tempo. A busca prioriza correspondência textual com a pergunta, não uma medida de importância geral; sinônimos sem termos em comum podem não ser encontrados.

## Cálculos exatos com Pandas

Para perguntas reconhecidas como agregações, o modelo recebe o esquema das tabelas e propõe uma operação, uma coluna, possíveis agrupamentos e filtros. O programa valida a tabela, as colunas e os operadores contra o esquema carregado. O Pandas então executa o cálculo sobre todas as linhas filtradas da tabela selecionada.

Operações implementadas:

- soma, média, mínimo e máximo;
- contagem de linhas ou de valores preenchidos;
- contagem de valores distintos;
- contagem, soma ou média agrupadas por uma coluna;
- filtros de igualdade, texto contido e comparações numéricas (`>`, `>=`, `<`, `<=`).

Valores numéricos em formatos comuns com vírgula ou ponto decimal são convertidos antes do cálculo. A resposta indica a tabela e a quantidade de linhas consideradas. Se a pergunta não puder ser mapeada com segurança para uma operação e colunas válidas, o app pede uma formulação mais específica.

## Relatórios gerais e gráficos

Perguntas com termos como “relatório”, “panorama”, “visão geral” ou “resumo geral” seguem o caminho de relatório. O Pandas calcula o perfil usando a tabela completa: número de linhas e colunas, campos com mais valores ausentes, períodos identificados, estatísticas numéricas e distribuições categóricas.

Em perguntas sobre crimes, o perfil dá prioridade às colunas relacionadas a crime, tipo ou categoria e inclui a distribuição completa quando há até 300 categorias distintas. Para outras análises, as distribuições são resumidas aos valores mais frequentes. Esse perfil compacto é enviado ao Ollama para redigir o texto; as linhas brutas da base inteira não são enviadas ao modelo.

Quando os dados permitem, o relatório também apresenta até seis gráficos por tabela:

- linha do tempo com contagens mensais, para colunas reconhecidas como datas;
- barras com as categorias mais frequentes;
- barras com faixas de distribuição de colunas numéricas;
- mapa quando existem colunas de latitude e longitude. O mapa usa uma amostra de até 3.000 pontos.

Os gráficos são montados com agregações Pandas e componentes nativos de gráficos do Streamlit. Nem toda tabela gera todos os tipos: é necessário que existam colunas adequadas e dados válidos. Como PDFs são importados como páginas com texto, em geral não possuem as colunas numéricas, de data e categoria necessárias para esses gráficos.

## Desempenho e limites práticos

O primeiro carregamento de uma base grande envolve leitura dos arquivos e criação do índice SQLite. Depois, o índice é reaproveitado enquanto os arquivos não mudarem. Relatórios e cálculos percorrem os dados com operações Pandas, sem enviar todas as linhas ao modelo.

A etapa que pode ser mais demorada numa pergunta descritiva é a geração de texto pelo Ollama. Amostras maiores implicam várias chamadas sequenciais para resumir lotes e sintetizar resultados. Para perguntas sobre a base inteira — como “faça um relatório de todos os tipos de crime” — prefira o caminho de relatório, que calcula as contagens com Pandas e envia ao modelo um perfil resumido.

Alterar um arquivo de entrada (nome, tamanho ou data de modificação) causa uma nova leitura e reconstrução do índice na próxima execução. O SQLite ocupa espaço adicional em disco.
