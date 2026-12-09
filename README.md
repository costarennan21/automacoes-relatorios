# ⚙️ Automações de Relatórios em Python

Scripts que uso para **eliminar trabalho manual** na rotina de BI: tratar bases com regras de negócio, atualizar planilhas com Power Query, montar relatórios em Excel e extrair dados de PDFs.

![Python](https://img.shields.io/badge/Python-3776AB?style=flat-square&logo=python&logoColor=white)
![Pandas](https://img.shields.io/badge/Pandas-150458?style=flat-square&logo=pandas&logoColor=white)
![NumPy](https://img.shields.io/badge/NumPy-013243?style=flat-square&logo=numpy&logoColor=white)
![openpyxl](https://img.shields.io/badge/openpyxl-217346?style=flat-square)
![pywin32](https://img.shields.io/badge/pywin32-0078D4?style=flat-square)
![pdfplumber](https://img.shields.io/badge/pdfplumber-B30B00?style=flat-square)

> Os caminhos, e-mails e IDs de contrato nos scripts são fictícios — basta ajustar o bloco `CONFIG` no topo de cada arquivo.

## 📁 Scripts

### 📊 `relatorio_risco_trabalhista.py`
Pipeline que gera o relatório mensal de **risco trabalhista** de contratos de fornecedores.

- Lê a base bruta e valida as colunas obrigatórias
- Aplica regras de negócio com pandas (remove subcontratos, zera riscos por regra e data, calcula risco proporcional e amostra de efetivos analisados)
- Preenche a tabela do template Excel, atualiza as tabelas dinâmicas e monta a aba **RESUMO** formatada
- Gera um **Excel de auditoria** com tudo o que foi removido ou zerado, para rastreabilidade

### 📬 `relatorio_diario_outlook.py`
Automatiza o relatório diário de ponta a ponta.

- Abre o Outlook, localiza o e-mail do dia (remetente e assunto, com várias tentativas) e salva o anexo numa pasta organizada por ano/mês
- Atualiza a planilha de acompanhamento (consultas **Power Query**) sem abrir o Excel na tela
- Monta o e-mail de envio já pronto para revisão — nada é enviado sem conferência
- Registra cada etapa num arquivo de log

### 📄 `extrair_dados_cnd.py`
Extrai dados de **certidões negativas de débito (CND)** em PDF para uma tabela Excel.

- Lê os PDFs em paralelo (`ThreadPoolExecutor`) com pdfplumber
- Captura nome, CNPJ, emissão, validade e status com expressões regulares
- Classifica cada certidão como *Regular*, *Vencida* ou *Sem Data*
- Salva uma tabela Excel formatada, pronta para alimentar o Power BI
- Uso via linha de comando: `python extrair_dados_cnd.py <pasta_pdfs> -o Certidoes.xlsx`

## ▶️ Requisitos

```bash
pip install pandas numpy openpyxl pywin32 pdfplumber
```

Os scripts com `pywin32` exigem Windows com Excel e o Outlook clássico instalados.

## 💡 Impacto

Tarefas que eram feitas manualmente todo dia ou todo mês passaram a rodar com um comando, com menos risco de erro e histórico auditável.

---
Feito por [Rennan Costa](https://github.com/costarennan21)
