# Gerador Interno de Usuários

Aplicação desktop desenvolvida em Python para automatizar a geração de usuários internos utilizados no onboarding de clientes.

## 📌 Sobre o projeto

Este projeto foi criado para facilitar e agilizar o processo de criação de usuários para os clientes, gerando automaticamente logins e senhas para diferentes perfis de acesso utilizados pelos clientes.

O sistema foi desenvolvido utilizando **Python + Tkinter**, sendo posteriormente transformado em um executável (`.exe`) para uso interno da equipe, sem necessidade de instalar Python na máquina.

## ⚙️ Funcionalidades

* Geração automática de usuários:

  * Gestores
  * Caixas
  * Garçons
  * Atendentes (SmartPOS)
  * KDS

* Geração de senhas aleatórias seguras

* Exportação para:

  * Excel (`.xlsx`)
  * PDF (`.pdf`)

* Histórico automático dos últimos usuários gerados

* Interface gráfica simples e intuitiva

* Formatação automática do domínio da loja

* Copiar usuários rapidamente para envio ao cliente

## 🛠️ Tecnologias utilizadas

* Python
* Tkinter
* OpenPyXL
* ReportLab
* JSON

## 💡 Objetivo

O principal objetivo deste projeto foi reduzir tarefas repetitivas da operação interna, diminuindo erros manuais e acelerando o envio de acessos para clientes.

## 🚀 Executável

O sistema pode ser compilado em `.exe` utilizando:

```bash
pyinstaller --onefile --windowed nome_do_arquivo.py
```

## 👨‍💻 Desenvolvido por

Lucas Tesser

