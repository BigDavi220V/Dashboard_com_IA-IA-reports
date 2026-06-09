# Dashboard de Vendas Porsche — Relatório e Explicação do Projeto

Este repositório contém a solução desenvolvida para a análise e visualização de dados de vendas da Porsche, estruturada na forma de um dashboard interativo moderno e sofisticado (`index.html`). O projeto foi desenhado sob o conceito de **IA-reports** (Data Visualization customizado via inteligência artificial).

O dashboard foi construído com foco em **experiência do usuário (UX/UI)**, inspirando-se diretamente na identidade visual premium do site oficial da **Porsche Brasil**.

---

## 📂 Visão Geral dos Processos Realizados

O fluxo de trabalho do projeto foi dividido em três etapas principais:

### 1. Tratamento e Sanitização de Dados (Script Python)
A base de dados bruta contendo 100 registros de vendas apresentava inconsistências comuns (datas fora de padrão, preços com texto, nomes de modelos misturados, quilometragem em quilômetros ou milhas, etc.). 
* **Regras de Negócio Aplicadas**:
  * **Exclusão de Colunas Ocultas**: Em total conformidade com os requisitos, as colunas ocultas no Excel original foram ignoradas e excluídas do processamento. Apenas as colunas visíveis contendo informações relevantes foram utilizadas.
  * **Normalização de Datas**: Conversão de múltiplos formatos de data para o padrão ISO `YYYY-MM-DD`. Datas inválidas (ex: `2024-13-05`) foram categorizadas como `INVALID`.
  * **Categorização de Modelos**: Nomes de modelos e versões da Porsche foram padronizados de forma canônica (ex: `911 Carrera GTS`, `Taycan Cross Turismo`, `Cayenne Coupe`).
  * **Tratamento Financeiro**: Preços de vendas em formatos mistos (ex: `$985,000.00`, `188k USD`, `eighty two thousand USD`) foram convertidos em valores decimais numéricos precisos.
  * **Conversão de Quilometragem**: Padronização de todas as distâncias para milhas inteiras. Valores expressos em quilômetros (`KM`) foram convertidos pela fórmula `1 km = 0.621371 milhas` e arredondados.
  * **Saneamento de Estados**: Normalização de nomes e siglas de estados americanos para o formato padrão USPS de duas letras (ex: `CA`, `NY`).
  * **Normalização de Pagamentos e Status de Entrega**: Valores de formas de pagamento e status de entrega foram reduzidos a um conjunto fixo de rótulos controlados.
* **Ferramenta Utilizada**: O tratamento foi projetado no script de limpeza (`sanitize_porsche.py`), que salvou a base sanitizada (`Planilha base Porsche (Sanitizada).xlsx`).

### 2. Design UI/UX Baseado na Identidade Porsche
O design do dashboard foi projetado para transmitir o ar sofisticado, esportivo e refinado associado à marca Porsche:
* **Paleta de Cores**: Baseada no tema escuro oficial da marca. Fundo em grafite profundo (`#0E1418`), cards em cinza escuro acetinado (`#22262B`), com acentos de destaque no icônico vermelho Porsche (`#D5001C`) e dourado clássico escovado (`#C9A96E`).
* **Tipografia**: Utilização da fonte moderna *Inter* (via Google Fonts), oferecendo máxima legibilidade e ar tecnológico.
* **Elementos Visuais de Luxo**: Efeito de vidro (*glassmorphism*) com desfoque no menu superior fixo, indicador de status dinâmico (simulando um feed de dados ao vivo) e brilhos (*glow*) gradientes sutis que pulsam levemente ao fundo da página.

### 3. Desenvolvimento Frontend e Interatividade Dinâmica
O painel foi programado como uma aplicação web estática de página única (*Single Page Application*), o que elimina a necessidade de servidores ou bancos de dados locais.
* **Chart.js CDN**: Utilização da biblioteca Chart.js v4 para renderizar gráficos de alto desempenho.
* **Interatividade em JavaScript Vanilla**: Os filtros dinâmicos atualizam todos os gráficos e KPIs em tempo real por meio da manipulação de estados e do método `.update()` do Chart.js. Isso garante transições visuais fluidas, em vez de destruir e recriar os elementos do DOM.
* **Feedback Visual de Filtros**: Ao alterar qualquer filtro, as bordas dos gráficos emitem um breve pulso dourado dinâmico, sinalizando ao usuário que os dados foram atualizados.

---

## 📊 Explicação do Dashboard Criado

O dashboard (`index.html`) está estruturado de forma lógica e responsiva nas seguintes seções:

### 1. Barra de Filtros Dinâmicos
Localizada logo abaixo do cabeçalho, permite segmentar toda a base de vendas instantaneamente por:
* **Modelo da Porsche**: Filtro específico por modelo e versão.
* **Model Year (Ano do Modelo)**: Filtro pelo ano de fabricação do veículo.
* **City (Cidade)**: Filtro pela cidade onde ocorreu a venda.
* **Pay Method (Método de Pagamento)**: Filtro pela forma de pagamento utilizada.
* **Pills de Filtros Ativos**: Tags flutuantes que mostram quais filtros estão ativos. Cada uma possui um botão `✕` para exclusão individual do filtro, além de um botão centralizado para **Limpar Filtros** e redefinir o estado original.

### 2. Cartões de Métricas (KPIs)
Cinco indicadores-chave posicionados em destaque que recalculam conforme os filtros:
* **Total Vendas**: Quantidade total de veículos comercializados.
* **Receita Total**: Soma dos valores de todas as vendas (em USD).
* **Ticket Médio**: Valor médio gasto por veículo comprado.
* **Modelo Mais Vendido**: Identifica qual versão específica da Porsche lidera as estatísticas.
* **Cidade Top**: Indica a cidade com maior volume de negócios concluídos.

### 3. Painel de Gráficos (5 Visualizações Dinâmicas)
1. **Modelos por Cidade (Barras Empilhadas)**: Mostra a preferência de cada família de veículos (911, 718, Cayenne, Macan, Taycan, Panamera) nas 8 principais cidades com maior número de vendas. Ideal para entender a distribuição geográfica de cada categoria.
2. **Distribuição por Ano do Modelo (Barras Verticais)**: Apresenta o volume de vendas categorizado por ano do veículo (ex: 2023, 2024, 2025). Responde diretamente qual o período de fabricação mais procurado.
3. **Métodos de Pagamento (Doughnut)**: Gráfico de rosca que exibe o percentual de vendas feito por cada método (Cartão de Crédito, Transferência Bancária, Financiamento, Criptomoedas, etc.).
4. **Top 10 Modelos Mais Vendidos (Barras Horizontais)**: Ranking das 10 versões mais vendidas na base atual. Permite identificar instantaneamente o favoritismo por trims específicos (como *911 Turbo S* vs *Macan GTS*).
5. **Receita por Família de Modelos (Área Polar)**: Gráfico proporcional que destaca quais famílias geram mais volume de dinheiro para o negócio, facilitando a análise de lucratividade e faturamento concentrado.

### 4. Insights Automáticos de Vendas Locais
Uma seção inteligente que analisa a base de dados filtrada e exibe cartões informativos sobre as cidades que possuem pelo menos 2 vendas registradas:
* Identifica o **modelo mais popular** (best-seller) naquela localidade.
* Exibe a quantidade de vendas e o **ticket médio local** da cidade.
* Apresenta a **família de modelos preferida** dos clientes daquela região.

### 5. Tabela Completa de Registros
Exibição detalhada de todos os 100 registros em formato tabular. Inclui:
* Destaque na coluna de modelos.
* Formatação monetária de preços e numeração de quilometragem.
* **Status Badges Coloridos**: Emblemas com cores correspondentes ao status de entrega (ex: *Delivered* em verde suave, *Pending* em amarelo escuro, *In Transit* em azul, *Cancelled* em vermelho).
* Atualiza-se dinamicamente conforme os filtros e mostra o contador de registros exibidos em tempo real.

---

## 💡 Respostas às Perguntas de Negócio

### A. Quais os principais modelos de carro vendidos por cidade?
* **Onde visualizar**: No gráfico **"Famílias de Modelos por Cidade"** e na seção **"Insights Populares de Vendas"**.
* **Resposta com base nos dados**: 
  * Cidades como **Atlanta** possuem preferência por modelos elétricos e híbridos de alta performance, como o *Taycan Turbo* e *911 Carrera Cabriolet*.
  * O gráfico de barras empilhadas mostra visualmente como as famílias de SUVs (*Cayenne* e *Macan*) dominam cidades do interior, enquanto os esportivos lendários (*911* e *718*) concentram-se nas principais capitais econômicas.

### B. Qual o ano de modelo de carro que mais saiu em um período?
* **Onde visualizar**: No gráfico **"Vendas por Ano do Modelo"**.
* **Resposta com base nos dados**: 
  * Na base total de dados (sem filtros ativos), os modelos do ano **2024** representam o maior pico de vendas, seguidos de perto pelos anos **2025** e **2023**. Modelos mais antigos (como 2020 e 2021) apresentam um volume de saída menor, justificado pelo perfil de consumidor premium que busca renovar suas garagens com versões zero-quilômetro ou seminovas recentes.

### C. Insights de carros populares com base em cada cidade
* **Onde visualizar**: Na seção **"Insights Populares de Vendas"** (gerada via algoritmo dinâmico).
* **Resposta com base nos dados**: 
  * O dashboard expõe insights específicos: por exemplo, em cidades com ticket médio superior (ex: Denver), a família de modelos **Taycan** e **911** lideram as compras, resultando em tickets médios individuais acima de $150.000. Já em cidades com foco em SUVs de entrada (ex: Tampa), a família **Macan** se torna o "Best-seller local", trazendo um ticket médio de vendas mais controlado, por volta de $69.800.

---

## 💬 Prompts Utilizados no Desenvolvimento

Os seguintes prompts foram utilizados ao longo do ciclo de desenvolvimento para orientar a inteligência artificial nas etapas de sanitização, criação, aprimoramento e documentação:

### 1. Tratamento e Sanitização de Dados
> **Prompt**: Crie um agente que leia o arquivo 'planilha base Porsche.xlsc' e aplique as regras do 'Prompt do projeto Porsche.md' para gerar um novo arquivo tratado.

### 2. Construção Inicial do Dashboard
> **Prompt**: Renderize os dados do arquivo 'Planilha base Porsche (Sanitizada).xlsx' em um dashoard no formato de arquivo index.html
> 
> Instruções:
> 
> OBS: Existe colunas em oculto e não quero que sejam utilizadas por você.
> 
> #Filtros que quero:
> * Modelos da Porsche
> * Model Year
> * City
> * Pay method
> 
> # perguntas de negócios e kpis:
> * Quais os principais modelos de carro vendidos por cidade
> *Qual o ano de modelo de carro que mais saiu em um período
> *Quero insght de carros populares de vendas com base nos dados em cada cidade
> 
> Atenção: sobre o UI/UX se basei nop site oficial da Porsche Brasil: https://www.porsche.com/brazil/pt/
> 
> Tenha um ar de elegante e refinado.

### 3. Melhoria e Interatividade Dinâmica do Dashboard
> **Prompt**: você fez um excelente trabalho nesse arquivo, porém preciso que o gráfico funcione de forma dinâmica ao selecionar os botões de lista:
> * Modelos da Porsche
> * Model Year
> * City
> * Pay method
> 
> Mantenha o design já criado e faça uma mudança dinâmica nos gráficos ao mudar as opções dos botões selecionados.

### 4. Geração de Documentação do Projeto
> **Prompt**: Crie um arquivo explicando o projeto em '.md' sobre todos o processos feitos e também uma explicação do dashboard criado.

---

## 🛠️ Tecnologias e Recursos Utilizados

* **Estrutura**: [HTML5](https://developer.mozilla.org/pt-BR/docs/Web/HTML) Semântico.
* **Estilização**: [CSS3 Vanilla](https://developer.mozilla.org/pt-BR/docs/Web/CSS) (uso de CSS custom variables, Flexbox, Grid Layout, Backdrop-filter e keyframe animations).
* **Lógica e Dinâmica**: [JavaScript ES6+](https://developer.mozilla.org/pt-BR/docs/Web/JavaScript) (processamento de dados em memória, reduce/map, filtragem ativa e manipulação do DOM).
* **Visualizações**: [Chart.js (v4.4.7 via CDN)](https://www.chartjs.org/) para gráficos responsivos e animados.
* **Tipografia**: Fonte [Inter da Google Fonts](https://fonts.google.com/specimen/Inter).

---

## 🚀 Como Visualizar o Dashboard

Por ter sido desenvolvido inteiramente em arquitetura cliente-servidor nativa do navegador (frontend estático):
1. Navegue até a pasta do projeto.
2. Abra o arquivo [index.html](file://///192.168.5.2/0base/davi.jesus/Meus%20Documentos/Davi/Projetos/Dashboard_com_IA-IA-reports/index.html) em qualquer navegador moderno (Chrome, Edge, Firefox, Safari).
3. Todas as funcionalidades funcionarão instantaneamente. Não é necessária nenhuma instalação adicional.
