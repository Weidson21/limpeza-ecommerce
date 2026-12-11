# 🚀 Pipeline de Engenharia de Dados — Limpeza, Padronização e Qualidade de Dados



\


## 📌 Sobre o projeto

Este projeto consiste no desenvolvimento de um **pipeline de Engenharia de Dados utilizando Python**, com foco na ingestão, limpeza, padronização, transformação e validação de dados comerciais.

O objetivo é transformar uma base de vendas desestruturada, contendo inconsistências textuais, problemas de tipagem, valores monetários em diferentes formatos, registros incompletos e duplicidades, em uma estrutura de dados organizada e preparada para análises.

O pipeline utiliza técnicas de manipulação e transformação de dados para automatizar o processo de tratamento, reduzir inconsistências e estabelecer critérios de qualidade.

Além da limpeza, o projeto implementa uma camada de enriquecimento dos dados, com cálculos financeiros e classificação de qualidade dos registros.

---

## 🎯 Objetivos

- Automatizar o processo de limpeza e padronização de dados.
- Tratar inconsistências em campos textuais e categóricos.
- Normalizar datas em diferentes formatos.
- Converter valores monetários e quantitativos para tipos numéricos.
- Identificar e tratar registros duplicados.
- Aplicar regras de validação e qualidade de dados.
- Criar novas variáveis por meio de cálculos financeiros.
- Separar registros aprovados daqueles que necessitam de revisão.
- Gerar arquivos Excel estruturados para utilização posterior.

---

## ⚙️ Arquitetura do pipeline

O processamento está organizado em etapas sequenciais:

```text
                 BASE ORIGINAL
                       |
                       v
              INGESTÃO DE DADOS
                       |
                       v
                DATA PROFILING
                       |
                       v
              LIMPEZA E TRATAMENTO
                       |
          +------------+------------+
          |            |            |
          v            v            v
      TEXTOS        DATAS       NUMÉRICOS
          |            |            |
          +------------+------------+
                       |
                       v
             PADRONIZAÇÃO DE DADOS
                       |
                       v
              DEDUPLICAÇÃO
                       |
                       v
             ENRIQUECIMENTO
                       |
                       v
            VALIDAÇÃO DE QUALIDADE
                       |
             +---------+---------+
             |                   |
             v                   v
          APROVADO             REVISAR
             |                   |
             +---------+---------+
                       |
                       v
                EXPORTAÇÃO XLSX
```

### 1. Ingestão de dados

Leitura da base original em formato Excel, utilizando Python e Pandas.

A estrutura inicial contém informações comerciais como identificadores de pedidos, datas, clientes, produtos, categorias, quantidades, valores e status de pagamento.

### 2. Limpeza e normalização textual

Tratamento de inconsistências nos campos textuais, incluindo:

- Remoção de espaços desnecessários.
- Padronização de letras maiúsculas e minúsculas.
- Normalização de caracteres especiais.
- Tratamento de acentuação.
- Padronização de nomes de clientes e produtos.
- Unificação de categorias com diferentes representações textuais.

### 3. Tratamento de datas

Conversão de diferentes representações de datas para o formato `datetime`.

O tratamento considera formatos heterogêneos, datas textuais e valores ausentes, buscando recuperar informações válidas sem comprometer a integridade dos registros.

### 4. Conversão de tipos de dados

Adequação dos campos para tipos compatíveis com operações analíticas.

Exemplos:

- Valores monetários convertidos para tipos numéricos.
- Quantidades convertidas para tipos numéricos.
- Datas convertidas para `datetime`.
- Padronização de campos categóricos.

### 5. Deduplicação

Identificação e tratamento de registros duplicados, incluindo inconsistências nos identificadores dos pedidos.

### 6. Enriquecimento de dados

Criação de novas colunas calculadas para ampliar a capacidade analítica da base.

**Valor bruto:**

`Valor_Bruto = Quantidade × Valor_Unitario`

**Valor líquido:**

`Valor_Liquido = Valor_Bruto - Desconto`

Essas transformações permitem obter informações financeiras estruturadas diretamente durante o processamento.

### 7. Validação e qualidade dos dados

Implementação de critérios para identificar registros que apresentam inconsistências ou informações incompletas.

Cada registro recebe uma classificação:

- `APROVADO`: registro aprovado pelas regras de qualidade implementadas.
- `REVISAR`: registro que apresenta algum problema e necessita de análise.

Os problemas identificados são documentados na coluna `Problemas_Qualidade`, permitindo rastrear as inconsistências encontradas.

---

## 📊 Resultados do processamento

O pipeline foi executado sobre uma base comercial contendo 1.000 registros e 9 colunas originais.

Após o processamento, a estrutura resultante apresenta 960 registros e 13 colunas.

| Indicador                   | Resultado |
| --------------------------- | --------: |
| Registros originais         |     1.000 |
| Registros na base tratada   |       960 |
| Registros aprovados         |       772 |
| Registros para revisão      |       188 |
| Colunas originais           |         9 |
| Colunas após enriquecimento |        13 |

### Classificação da qualidade

| Classificação | Registros | Percentual |
| ------------- | --------: | ---------: |
| APROVADO      |       772 |     80,42% |
| REVISAR       |       188 |     19,58% |
| **Total**     |   **960** |   **100%** |

### Distribuição das categorias

| Categoria           | Registros |
| ------------------- | --------: |
| Suplementos         |       471 |
| Acessórios Fitness  |       203 |
| Vestuário Esportivo |       189 |
| Alimentos Saudáveis |        97 |

### Estrutura final

As 13 colunas da base processada são:

| Coluna              | Descrição                                   |
| ------------------- | ------------------------------------------- |
| ID_Pedido           | Identificador padronizado do pedido         |
| Data_Venda          | Data da venda                               |
| Cliente             | Nome do cliente                             |
| Produto             | Nome padronizado do produto                 |
| Categoria           | Categoria comercial                         |
| Quantidade          | Quantidade comercializada                   |
| Valor_Unitario      | Valor unitário do produto                   |
| Desconto            | Desconto aplicado                           |
| Valor_Bruto         | Valor total antes do desconto               |
| Valor_Liquido       | Valor total após o desconto                 |
| Status_Pagamento    | Situação do pagamento                       |
| Status_Qualidade    | Classificação do registro                   |
| Problemas_Qualidade | Descrição das inconsistências identificadas |

---

## 📁 Estrutura do projeto

```text
pipeline-engenharia-dados/
│
├── base_vendas_baguncada.xlsx
├── pipeline_limpeza.py
├── README.md
└── .gitignore
```

**Organização:**

- arquivo .xslx: armazena a base original utilizada como entrada.
- `pipeline_limpeza.py`: script responsável pelo processamento.
- `.gitignore`: arquivos e diretórios ignorados pelo Git.

---

## 💻 Tecnologias e bibliotecas

| Tecnologia | Aplicação                                                   |
| ---------- | ----------------------------------------------------------- |
| Python     | Linguagem principal                                         |
| Pandas     | Manipulação, limpeza e transformação de dados               |
| NumPy      | Operações numéricas e tratamento de dados, quando utilizado |
| OpenPyXL   | Leitura e escrita de arquivos Excel, quando utilizado       |
| Regex      | Identificação e tratamento de padrões textuais              |

---

## ▶️ Como executar o projeto

### 1. Clone o repositório

```bash
git clone https://github.com/Weidson21/limpeza-ecommerce.git
```

### 2. Acesse o diretório

```bash
cd limpeza-ecommerce
```

### 3. Crie um ambiente virtual

```bash
python -m venv .venv
```

### 4. Ative o ambiente virtual

**Linux:**

```bash
source .venv/bin/activate
```

**Windows:**

```bash
.venv\Scripts\activate
```

### 5. Instale as dependências

```bash
pip install -r requirements.txt
```

### 6. Execute o pipeline

```bash
python pipeline_vendas_avancado.py
```

Após a execução, os arquivos processados serão disponibilizados no diretório de saída configurado no projeto.

---

## 🔍 Considerações sobre qualidade de dados

A existência de registros classificados como `REVISAR` não representa necessariamente uma falha no processamento.

O pipeline preserva a identificação de inconsistências para evitar alterações indevidas ou perda de informações potencialmente relevantes.

A classificação de qualidade permite distinguir registros que atendem aos critérios estabelecidos daqueles que necessitam de intervenção.

Essa abordagem prioriza a rastreabilidade, a consistência e a confiabilidade das informações processadas.

---

## 📈 Possíveis evoluções

O projeto pode ser expandido para incorporar novas funcionalidades de Engenharia de Dados:

- Implementação de testes automatizados com Pytest.
- Criação de logs de execução e monitoramento.
- Relatórios automatizados de qualidade de dados.
- Validação de esquemas e contratos de dados.
- Processamento de múltiplos arquivos.
- Integração com bancos de dados SQL.
- Implementação de pipelines incrementais.
- Orquestração de tarefas.
- Containerização com Docker.

---

## 👨‍💻 Autor

**Weidson Iarley**

Estudante de Engenharia de Dados, com interesse em processamento, transformação, qualidade e estruturação de dados.

Este projeto faz parte do meu desenvolvimento prático em Engenharia de Dados, com foco na construção de soluções automatizadas para problemas reais de inconsistência e padronização de informações.



---

⭐ Se este projeto foi útil ou interessante, considere deixar uma estrela no repositório!
