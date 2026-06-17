# 🔄 Reconciliação de Estoque — DHL x Sistema Cliente

> Projeto de portfólio — compara duas bases Excel de estoque (sistema DHL x sistema do cliente), identifica divergências, valida snapshots e gera um relatório Excel formatado enviado por e-mail automaticamente.

---

## 📌 Sobre o Projeto

Na operação logística, é comum que o saldo de estoque do nosso sistema (DHL) e o saldo registrado pelo cliente apresentem divergências causadas por falhas de integração, atrasos de lançamento ou erros de contagem.

Este projeto automatiza essa comparação, identificando:
- SKUs com **divergência de saldo, entradas ou saídas**
- SKUs presentes em **apenas um dos sistemas**
- Erros de **snapshot** (quando Saldo Inicial + Entradas - Saídas ≠ Saldo Atual)

> ⚠️ Todos os dados são **fictícios**, criados apenas para fins de demonstração.

---

## 🛠️ Tecnologias Utilizadas

| Tecnologia  | Finalidade                                      |
|-------------|-------------------------------------------------|
| Python 3.x  | Linguagem principal                             |
| Pandas      | Merge e análise das duas bases (full outer join)|
| OpenPyXL    | Leitura dos Excels de entrada e geração do relatório |
| smtplib     | Envio do e-mail com anexo (simulado)            |
| logging     | Registro de logs de execução                    |

---

## 📁 Estrutura do Projeto

```
reconciliacao-estoque/
│
├── main.py                          # Ponto de entrada
│
├── scripts/
│   ├── reconciliacao.py             # Lógica de comparação e snapshot
│   ├── gerar_excel.py               # Geração do Excel formatado (4 abas)
│   ├── email_sender.py              # Envio do e-mail com anexo
│   └── gerar_dados.py               # Gerador dos dados fictícios
│
├── dados/
│   ├── sistema_dhl.xlsx             # Base do sistema DHL (entrada)
│   └── sistema_cliente.xlsx         # Base do sistema cliente (entrada)
│
├── relatorios/
│   └── reconciliacao_AAAAMMDD.xlsx  # Relatório gerado (saída)
│
├── logs/                            # Logs de execução
├── requirements.txt
├── .gitignore
└── README.md
```

---

## 📊 O Que é Analisado

### Comparativo DHL x Cliente
Merge completo (full outer join) por SKU, calculando a diferença campo a campo:

| Campo         | DHL | Cliente | Diferença |
|---------------|-----|---------|-----------|
| Saldo Inicial | 320 | 320     | 0         |
| Entradas      | 150 | 160     | **-10**   |
| Saídas        | 80  | 80      | 0         |
| Saldo Atual   | 390 | 400     | **-10**   |

### Classificação de Status

| Status          | Significado                             |
|-----------------|-----------------------------------------|
| ✅ OK            | Sem nenhuma divergência                |
| ⚠️ DIVERGENTE    | Diferença em saldo, entradas ou saídas |
| 🔵 SOMENTE DHL   | SKU existe apenas no sistema DHL       |
| 🟣 SOMENTE CLIENTE | SKU existe apenas no sistema cliente |

### Validação de Snapshot
Verifica internamente se cada sistema está consistente:
```
Saldo Esperado = Saldo Inicial + Entradas - Saídas
Divergência    = Saldo Real - Saldo Esperado
```

---

## 📋 Abas do Excel Gerado

| Aba                | Conteúdo                                           |
|--------------------|----------------------------------------------------|
| Resumo Executivo   | KPIs, semáforo de acurácia e gráfico de pizza      |
| Comparativo        | Linha a linha DHL x Cliente com status colorido    |
| Snapshot DHL       | Validação interna do sistema DHL                   |
| Snapshot Cliente   | Validação interna do sistema do cliente            |

---

## ▶️ Como Executar

**1. Clone o repositório**
```bash
git clone https://github.com/Heitor-Xavier/reconciliacao-estoque.git
cd reconciliacao-estoque
```

**2. Instale as dependências**
```bash
pip install -r requirements.txt
```

**3. Gere os dados fictícios**
```bash
python scripts/gerar_dados.py
```

**4. Execute a reconciliação**
```bash
python main.py
```

**Para usar suas próprias bases:** substitua os arquivos em `dados/` mantendo as colunas:
`SKU | Produto | Categoria | Saldo_Inicial | Entradas | Saidas | Saldo_Atual | Unidade`

---

## ⚙️ Configuração para Envio Real de E-mail

Em `scripts/email_sender.py`, altere:
```python
MODO_SIMULACAO = False
EMAIL_DESTINATARIOS = ["seu@email.com"]
```

E configure as variáveis de ambiente:
```bash
export EMAIL_REMETENTE="seu@email.com"
export EMAIL_SENHA="sua_senha_ou_token_de_app"
```

---

## 👤 Autor

Heitor Xavier Galvão
Analista de Inventário Jr | Transição para Desenvolvimento

[![LinkedIn](https://img.shields.io/badge/LinkedIn-blue?logo=linkedin)](https://linkedin.com/in/heitor-galvão-723431205)
[![GitHub](https://img.shields.io/badge/GitHub-black?logo=github)](https://github.com/Heitor-Xavier)

