# 📊 Índice de Saúde Econômica (ISE)

Sistema para **cálculo e visualização do Índice de Saúde Econômica** dos estados brasileiros.
Transforma dados de **renda e despesas** em indicadores acessíveis e interativos, apresentados em um **mapa dinâmico**.

---

## 🚀 Tecnologias Utilizadas

- **Python 3** – tratamento e análise de dados
- **Pandas e NumPy** – manipulação estatística
- **Flask** – backend e APIs REST
- **HTML, CSS, JavaScript** – frontend interativo
- **Leaflet.js** – visualização cartográfica
- **GeoJSON** – dados geográficos dos estados

---

## 📂 Estrutura do Projeto

```
├── Dados/                     # Planilhas originais (entrada)
├── Filtrados/                 # Planilhas processadas (saída)
├── static/                    # Arquivos estáticos (CSS, JS, imagens)
│   ├── style.css              # Estilo visual
│   ├── ise.js                 # Lógica do cliente
│   └── brasil.json            # Malha geográfica dos estados
├── templates/                 # Páginas HTML
│   ├── index.html             # Página inicial
│   └── ISE.html               # Painel interativo
├── Analise-Despesa.py         # Processamento de despesas
├── Analise-Renda.py           # Processamento de rendimentos
├── Analise-ISE.py             # Cálculo e classificação do ISE
├── app.py                     # Núcleo da aplicação Flask
└── README.md
```

---

## ⚙️ Como Executar

### 1. Clone o repositório

```bash
git clone https://github.com/usuario/ISE.git
cd ISE
```

### 2. Crie um ambiente virtual e instale dependências

```bash
python -m venv venv
source venv/bin/activate   # Linux/Mac
venv\Scripts\activate      # Windows
pip install -r requirements.txt
```

### 3. Gere os arquivos processados

Execute os scripts para preparar os dados:

```bash
python Analise-Despesa.py
python Analise-Renda.py
python Analise-ISE.py
```

### 4. Inicie o servidor Flask

```bash
python app.py
```

### 5. Acesse no navegador

```
http://127.0.0.1:5000/
```

---

## 📊 Funcionalidades

- Processamento de planilhas de **despesas** e **rendimentos** estaduais
- Cálculo do **percentual de renda gasta** e sobra de renda
- Classificação em faixas: _Muito saudável, Saudável, Médio, Arriscado, Problemático, Perigoso_
- Visualização em **mapa interativo** com filtros, KPIs e tabela resumo
- Arquitetura **modular** para fácil manutenção e expansão

---

## 📌 Futuras Melhorias

- Integração com **bancos de dados em tempo real**
- Inclusão de **novos indicadores socioeconômicos**
- Visualizações comparativas entre períodos

---

## 📖 Referências

- PRESSMAN, R.; MAXIM, B. _Software Engineering: A Practitioner’s Approach_. McGraw-Hill, 2016.
- WICKHAM, H. _Tidy Data_. Journal of Statistical Software, 2014.
- MCKINNEY, W. _Python for Data Analysis_. O'Reilly Media, 2017.
- GRINBERG, M. _Flask Web Development_. O'Reilly Media, 2018.
- TANENBAUM, A.; VAN STEEN, M. _Distributed Systems: Principles and Paradigms_. Pearson, 2016.

---

🔗 Desenvolvido para fins acadêmicos como projeto de análise e visualização de dados socioeconômicos.

---
