# 🏛️ Painel de Performance Pós-Evento

Aplicação web desenvolvida em Python e Streamlit para automatizar o fechamento operacional, financeiro e de experiência do cliente (CX) na gestão de espaços e eventos.

🔗 **Acesse o aplicativo ao vivo:** [ppp-eventos.streamlit.app](https://streamlit.app)

---

## 🎯 Contexto e Problema Resolvido
Idealizado a partir de uma demanda real vivenciada no meu estágio na Contabilidade e gestão do auditório da faculdade de Direito da UFBA, o sistema elimina o cruzamento manual entre Solicitação de Reserva de cessão do espaço, pesquisas de satisfação pós-evento e planilhas de controle de custos operacionais.

## ⚙️ Funcionalidades Principais
* **Leitura de Solicitação de Reserva Não Estruturados:** Extração automatizada de dados-chave (nome do evento, horário previsto e estrutura contratada) a partir de arquivos `.pdf` e `.docx`.
* **Governança e Proteção LGPD:** Higienização automática via Regex antes do envio para a IA, mascarando CPFs, CNPJs, RGs, e-mails, telefones e dados bancários (Agência, Conta e PIX).
* **Monitoramento de Qualidade e NPS:** Cruzamento automático com respostas de formulários (`.csv`/`.xlsx`) para cálculo de índice de pontualidade, conformidade estrutural, média de satisfação e classificação de NPS (Promotores, Neutros e Detratores).
* **Consolidação Financeira Determinística:** Cruzamento via Pandas entre a receita de cada evento e os gastos granulares de insumos operacionais, garantindo o cálculo exato de saldo líquido.
* **IA Estruturada & Relatório Executivo:** Uso de `Pydantic` (`response_schema`) com Google Gemini para garantir saídas padronizadas, gráficos interativos em Altair e exportação completa em Excel (`.xlsx`).

## 🛠️ Tecnologias Utilizadas
* **Interface & Visualização:** Streamlit, Altair
* **Processamento & Validação:** Python, Pandas, Pydantic
* **Inteligência Artificial:** Google GenAI SDK (Gemini)
* **Leitura & Exportação de Arquivos:** PyPDF, python-docx, OpenPyXL
