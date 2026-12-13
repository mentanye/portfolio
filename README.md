# Portfólio | Miguel Dias

Automações em Python, planilhas inteligentes e páginas de venda. Juiz de Fora - MG.

Página do portfólio: https://mentanye.github.io/portfolio/

Todos os projetos abaixo são demonstrações feitas com **dados fictícios**, para mostrar o tipo de entrega que faço.

## 1. Controle Financeiro PME (Excel / Google Planilhas)
![Painel](planilha-financeira/painel.png)

- Aba de lançamentos com listas prontas (tipo, categoria, forma de pagamento) e cores automáticas.
- Painel que se calcula sozinho: entradas, saídas, lucro, margem, resumo mês a mês, saldo acumulado e gráficos.
- Funciona no Excel e no Google Planilhas.
- Arquivo: [`controle-financeiro-pme.xlsx`](planilha-financeira/controle-financeiro-pme.xlsx) · gerador em Python: [`gerar_planilha.py`](planilha-financeira/gerar_planilha.py)

## 2. Organizador de planilhas de clientes (Python)
![Antes e depois](organizador-de-planilhas/antes-depois.png)

Recebe uma planilha bagunçada e devolve tudo padronizado:
- nomes com maiúsculas certas, telefones no formato (DD) 9XXXX-XXXX, CPF validado, e-mails corrigidos, datas em DD/MM/AAAA;
- clientes duplicados unidos automaticamente;
- uma aba "Problemas" com o que precisa de revisão humana.

```bash
pip install pandas openpyxl
python organizar.py entrada.xlsx saida.xlsx
```

## 3. Landing page para clínica (HTML + CSS)
![Landing page](landing-page/preview.png)

Página de captação com formulário de agendamento, máscara de telefone, botão de WhatsApp, FAQ e layout para celular. Sem frameworks, carrega rápido.

Ver ao vivo: https://mentanye.github.io/portfolio/landing-page/

---
Contato: pelas plataformas 99Freelas e VintePila (usuário **mentanye**).
