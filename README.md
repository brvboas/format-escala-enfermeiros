# Processador de Escala Mensal 📋

Este projeto simples foi feito para automatizar a extração e formatação de escalas de serviço para uma empresa específica a partir de arquivos CSV, gerando planilhas Excel e oferecendo uma interface web. Foi anexado ao repositório para compartilhamento.

## 👤 Autor
**Bruno Villas Boas**

---

## 🚀 Funcionalidades

- **Extração Inteligente**: Identifica automaticamente as listas de Enfermeiros e Técnicos/Auxiliares.
- **Formatação Profissional**: Gera planilhas Excel transpostas (Dias nas colunas) com:
  - Cabeçalhos coloridos e bordas.
  - Ajuste automático de largura de colunas.
  - Separadores destacados para cada categoria.
  - Nomes simplificados (Primeiro e Último nome).
- **Interface Web**: App Streamlit para upload de arquivos e visualização online.
- **Nomes Únicos**: Arquivos gerados com timestamp para evitar substituições acidentais.

---

## 🛠️ Como Usar

### 1. Script Local (Terminal)
Ideal para processamento rápido via linha de comando com seletor de arquivos do Windows.
```powershell
python get_escala.py
```
*Um seletor de arquivos abrirá para você escolher o CSV.*

### 2. Interface Web (Streamlit)
Interface visual para upload, visualização prévia e download.
```powershell
python -m streamlit run app_escala.py
```

---

## 📦 Requisitos

Certifique-se de ter as seguintes bibliotecas instaladas:
- `pandas`
- `xlsxwriter`
- `openpyxl`
- `rich`
- `streamlit`

Você pode instalá-las via pip:
```powershell
pip install pandas xlsxwriter openpyxl rich streamlit
```

---

## 📄 Estrutura de Arquivos

- `get_escala.py`: Script principal para execução via terminal.
- `app_escala.py`: Aplicação web interativa.
- `README.md`: Documentação do projeto.
