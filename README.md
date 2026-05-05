# 📊 Automação de Relatórios de Chamados de TI

Projeto Python que consolida logs mensais de chamados de TI exportados de sistemas como **GLPI, Zendesk ou Freshdesk** em um relatório Excel profissional e automatizado — sem precisar abrir uma planilha manualmente.

> 💼 Desenvolvido com base em experiência real de suporte técnico e gestão de chamados.

---

## 🎯 Problema que resolve

Equipes de suporte TI frequentemente precisam consolidar dados de chamados mensais para apresentar métricas a gestores — tempo de resolução, cumprimento de SLA, desempenho por técnico, volume por categoria. Fazer isso manualmente é lento e sujeito a erros.

Este projeto automatiza todo esse processo: lê os CSVs, calcula os indicadores e gera um relatório Excel formatado e com gráficos.

---

## 🚀 Funcionalidades

| Aba | Conteúdo |
|---|---|
| **Dashboard** | KPIs principais, top categorias, SLA por prioridade |
| **Dados Brutos** | Todos os chamados consolidados com filtros e zebrado |
| **Por Categoria** | Volume, resolução, tempo médio e satisfação por categoria |
| **Por Técnico** | Ranking de desempenho com % SLA e satisfação média |
| **Tendência Mensal** | Evolução mês a mês com gráfico de linha |

**KPIs calculados automaticamente:**
- Total de chamados consolidados
- Taxa de resolução (%)
- Cumprimento de SLA por prioridade
- Tempo médio de resolução (horas)
- Nota média de satisfação do usuário

---

## 🛠️ Tecnologias

- **Python 3.10+**
- **pandas** — consolidação e análise dos dados
- **openpyxl** — geração e formatação do Excel
- CSVs como fonte de dados (compatível com exportações de GLPI, Zendesk, Freshdesk)

---

## ⚙️ Como usar

### 1. Clone o repositório
```bash
git clone https://github.com/seu-usuario/automacao-chamados.git
cd automacao-chamados
```

### 2. Instale as dependências
```bash
pip install -r requirements.txt
```

### 3. Adicione seus CSVs
Coloque os arquivos na pasta `data/logs/` com o padrão de nome:
```
chamados_2025_01.csv
chamados_2025_02.csv
...
```

> Não tem dados ainda? Gere exemplos realistas:
> ```bash
> python scripts/gerar_logs_exemplo.py
> ```

### 4. Execute a automação
```bash
python scripts/gerar_relatorio.py
```

O relatório será salvo em `reports/relatorio_chamados.xlsx`.

### Opções avançadas
```bash
python scripts/gerar_relatorio.py --entrada data/logs --saida reports/meu_relatorio.xlsx
```

---

## 📁 Estrutura do projeto

```
automacao-chamados/
├── data/
│   └── logs/                   # CSVs de chamados mensais
│       ├── chamados_2025_02.csv
│       └── chamados_2025_03.csv
├── reports/                    # Relatórios gerados
│   └── relatorio_chamados.xlsx
├── scripts/
│   ├── gerar_relatorio.py      # Script principal
│   └── gerar_logs_exemplo.py   # Gerador de dados de teste
├── requirements.txt
└── README.md
```

---

## 📋 Formato esperado dos CSVs

| Coluna | Tipo | Exemplo |
|---|---|---|
| ID | texto | CHM-202502-0001 |
| Data_Abertura | datetime | 2025-02-03 09:15 |
| Data_Encerramento | datetime | 2025-02-03 11:30 |
| Categoria | texto | Hardware |
| Descricao | texto | Computador não liga |
| Prioridade | texto | Alta |
| Status | texto | Resolvido |
| Tecnico | texto | Ana Lima |
| Departamento | texto | Financeiro |
| Tempo_Resolucao_Horas | número | 2 |
| Dentro_SLA | texto | Sim |
| Satisfacao | número (1–5) | 4 |

---

## 🔄 Como adaptar para o seu ambiente

1. Exporte seus chamados do sistema atual como CSV
2. Renomeie as colunas para o padrão acima (ou ajuste o script)
3. Execute — o relatório é gerado automaticamente

---

## 📌 Próximas melhorias (roadmap)

- [ ] Agendamento automático com `schedule` ou cron job
- [ ] Envio do relatório por e-mail automaticamente
- [ ] Suporte a múltiplas fontes (banco de dados, API REST)
- [ ] Dashboard web com Streamlit

---

## 👤 Autor

Feito com experiência real em suporte de TI e gestão de chamados.  
Conecte no [LinkedIn](https://linkedin.com/in/seu-perfil) | [GitHub](https://github.com/seu-usuario)
