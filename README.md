<p align="center">
  <img src="docs/logo.png" width="110" alt="Mathools">
</p>

<h1 align="center">Mathools</h1>

<p align="center">
  Aplicativo desktop de automação para a rotina operacional da Itapoá Saneamento.
</p>

---

> **Projeto descontinuado.** Foi desenvolvido para uso interno da Itapoá Saneamento e deixou de ser mantido em novembro de 2026, com o fim do meu contrato na empresa.

## 🎯 Sobre

O Mathools nasceu da rotina do atendimento interno da Itapoá Saneamento: relatórios extraídos à mão do sistema comercial, avisos enviados um a um para clientes e ordens de serviço finalizadas manualmente. Criei o app por iniciativa própria para automatizar essas tarefas, e ele foi usado pela equipe no dia a dia até a descontinuação.

## ⚙️ Funcionalidades

**Dados e operação de campo**
- **Extração de relatórios do Waterfy** — busca os relatórios direto do sistema comercial, sem precisar exportar manualmente, e gera CSV/Excel e gráficos
- **Processamento de CSV** — trata e analisa os relatórios exportados
- **Finalizar OS** — finalização de ordens de serviço direto pelo app, sem passar pelo sistema web
- **Logística e rotas** — geocodificação de endereços das OS e organização de rotas de campo

**Comunicação com clientes**
- **Disparo de e-mails** pelo Outlook, com templates HTML, mala direta e 2ª via da fatura em anexo
- **Disparo de SMS** e **WhatsApp**, com controle de envio para evitar bloqueios

**Administração**
- **Login com perfis de acesso** — cada usuário só vê os módulos liberados para ele
- **Registro de auditoria** das ações feitas no sistema
- **Atualização automática** — o app verificava novas versões neste repositório e se atualizava sozinho

## 🔌 Integração com o Waterfy

O Waterfy, sistema comercial usado pela empresa, não tem API pública. Todas as funções que dependiam dele seguiam o mesmo caminho:

1. As requisições foram mapeadas a partir do próprio site (capturando as chamadas cURL no navegador)
2. O app pedia o usuário e a senha do Waterfy de quem está operando
3. Fazia o login e guardava o token de sessão gerado
4. Usava esse token para consultar e enviar dados via `requests`, reproduzindo as chamadas do site

Assim, cada ação ficava registrada no nome do próprio usuário no Waterfy, com as mesmas permissões que ele já tinha lá.

## 🛠️ Tecnologias

| | |
|---|---|
| Interface | Python + [Flet](https://flet.dev) |
| Integrações | Waterfy (requests com token de sessão), Outlook (COM), WhatsApp, SMS |
| Empacotamento | PyInstaller + Inno Setup |
| Distribuição | GitHub Releases + atualizador próprio |

## 🔄 Distribuição e atualizações

Este repositório foi o canal de distribuição do Mathools. O código-fonte é privado.

- Cada versão era publicada como uma **release** com o instalador (`MathoolsSetup.exe`), num total de 95 versões
- O arquivo [`version.json`](version.json) indicava a versão mais recente
- Ao abrir, o app consultava esse arquivo e, se houvesse versão nova, oferecia baixar e instalar

## 👤 Autor

**Matheus Marques** — Itapoá, SC
[LinkedIn](https://www.linkedin.com/in/matheus-marques-610046198/) · [GitHub](https://github.com/MatheyPY)
