# Excel to HTML Contact List Sync

Este projeto automatiza a atualização de uma lista de contatos em HTML utilizando dados de uma planilha Excel.

O objetivo é manter uma página HTML sempre atualizada com informações como nome, departamento, ramal e e-mail, evitando alterações manuais e reduzindo erros.

---

## 🚀 Funcionalidades

- Lê dados de uma planilha Excel (.xlsx)
- Atualiza automaticamente contatos já existentes no HTML
- Adiciona novos contatos que não estavam no HTML
- Ordena a tabela pelo número do ramal (crescente)
- Mantém o layout original do HTML
- Gera um novo arquivo HTML atualizado

---

## 🛠 Tecnologias utilizadas

- Python 3
- BeautifulSoup4 (manipulação de HTML)
- OpenPyXL (leitura de Excel)

---

## 📂 Estrutura do projeto

```txt
project/
│
├── atualizar_ramais.py
├── README.md
├── requirements.txt
│
├── data/
│   ├── ramais.xlsx
│   └── ramais.html
│
├── output/
│   └── ramais_atualizado.html
│
└── assets/
    ├── favicon.png
    └── logo.png

---

## 📌 Como usar

´´´1. Instale as dependências

 pip install -r requirements.txt

´´´2. Coloque os arquivos de entrada na pasta data/

 * ramais.xlsx

 * ramais.html

´´´3. Execute o script

 python atualizar_ramais.py

´´´4. Resultado
 # O arquivo atualizado será gerado em:

  * output/ramais_atualizado.html

## 🧾 Formato esperado no Excel

A planilha deve conter as seguintes colunas:

* Nome

* Departamento

*  Ramal

* Email

🎯 Objetivo do projeto

Esse projeto foi criado para automatizar a manutenção de listas internas de ramais/contatos, eliminando a necessidade de editar HTML manualmente.

⚠️ Observações

Este repositório utiliza dados fictícios para demonstração