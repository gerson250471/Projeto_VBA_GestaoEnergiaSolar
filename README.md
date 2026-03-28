## MBF - Energia Renovável (Gestão de Geração Solar)

Sistema especializado para gestão de Unidades Geradoras (UG) e Unidades Consumidoras (UC) de energia fotovoltaica, com foco em controle de rateio, créditos excedentes e faturamento.

## 🚀 Sobre o Projeto

Este sistema foi desenvolvido para automatizar o processamento de faturas de energia renovável, permitindo o acompanhamento detalhado de quanto cada beneficiário (UC) recebeu de crédito em relação à produção total da usina (UG).

Atualmente, a solução é baseada em Excel e VBA, servindo como uma base de dados estruturada e funcional para a futura migração para tecnologias web (Google Apps Script / Node.js), prevista para o roadmap de 2029.

## 📸 Demonstração Visual

Abaixo, os principais módulos do sistema em operação:

🏠 Painel Principal (Capa)
![Capa](./screenshots/capa.png)
Interface centralizada para navegação rápida entre os módulos de gestão de usinas, beneficiárias e relatórios.

## ⚡ Gestão de Unidades Geradoras (UG)

Módulo para cadastro de usinas.
![Unidade Geradora](./screenshots/frmGeradora_aberto.png)

## 👥 Gestão de Beneficiárias (UC)

Configuração do relacionamento entre Usina e Cliente, definindo percentuais de rateio, dias de vencimento e fatores de repasse.
![Beneficiária](./screenshots/frmBeneficiaria_aberto.png)

## 📊 Lançamento de Consumo Energético

Formulário dinâmico que processa a fatura do cliente. Ele calcula automaticamente a demanda atendida, saldo acumulado e créditos solar em tempo real.
![Beneficiária](./screenshots/frmLancarConsumo_aberto.png)

## ⚡Geração de Energia

Formulário dinâmico que processa a Geração de Energia.
![Beneficiária](./screenshots/frmLancarGeracao_aberto.png)

## 🏗️ Arquitetura de Tabelas (Back-end)

Estrutura de dados robusta com histórico detalhado (P0), garantindo integridade para auditoria e futura migração para SQL.
![Histórico](./screenshots/bdHistoricoDetalhado.png)

## 🛠️ Destaques Técnicos

Interface Adaptativa: O formulário de consumo utiliza lógica de visibilidade (Ocultar_X / Mostrar_X), ajustando-se automaticamente ao número de unidades vinculadas à usina selecionada.

Integridade de Dados: Validação visual de rateio; se a soma dos percentuais não for exatamente 100%, o sistema gera alertas visuais para evitar erros de lançamento.

Automação via VBA: Utilização de somas condicionais (SumIfs) processadas diretamente no código, garantindo alta performance mesmo com grandes volumes de dados.

Segurança de Entrada: Implementação de máscaras de digitação para datas (vencimento) e tratamento de erros (On Error Resume Next) para garantir a continuidade da operação.

## 💻 Tecnologias Utilizadas

Microsoft Excel (Interface e Base de Dados)

VBA (Visual Basic for Applications) (Lógica de Negócio e UI)

GitHub (Controle de Versão e Documentação)

## 📈 Roadmap de Desenvolvimento

- [x] Implementação da lógica de rateio em VBA.

- [x] Interface de lançamento de faturas e produção solar.

- [ ] Refatoração para padrões modulares de programação.

- [ ] Migração para Google Apps Script (Meta: 31/07/2026).

- [ ] Implementação de Dashboards em Looker Studio.

## 👤 Autor

<img src="./screenshots/Gerson 02.jpeg" width="100" height="75">

Gerson Bernardo
Analista de Desenvolvimento de Sistemas (MAJB Sistemas)

🏢 Microempreendedor Individual (MEI) focado em soluções de gestão.

🎓 Formado em 2020, em busca da Certificação Google Developer.

```
"Tudo o que fizerem, façam de todo o coração, como para o Senhor." - Colossenses 3:23
```
