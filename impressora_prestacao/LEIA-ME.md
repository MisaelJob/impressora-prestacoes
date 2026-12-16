# Impressora de Prestações

Programa separado, portátil (pasta com `.exe`, sem instalação), que faz só a impressão automática das prestações de
contas: a coluna 1 do painel de prestação (`recebimentos/`). É a prévia para os colegas usarem antes do projeto
completo. Instruções para quem usa: `LEIA-ME.txt` (vai dentro do zip).

## O que ele faz

As mesmas regras do projeto, copiadas em 08/12/2026 (o programa **não importa nada** do resto do repositório):

| Aqui | Copiado de |
|---|---|
| `egarra.py` (consultas dos anexos, download, login) | `recebimentos/deteccao.py`, `anexos.py`, `comuns/egarra_extrato/sessao.py` |
| `classificador.py`, `tabela_prestacao.py` | os de mesmo nome em `recebimentos/` |
| `documento.py` (texto, páginas, valor do processo) | `recebimentos/texto.py`, `ficha.py` |
| `conversao.py` (Word → PDF) | `recebimentos/conversao.py` |
| `impressao.py` (GDI, escolha da impressora) | `recebimentos/impressao.py` |
| `rotina.py` (decisão da impressão) | `recebimentos/rotina.py` (`_decidir_coluna1`, `_ja_impressa`, câmera 2) |

Mudanças em relação ao projeto:

- Download pelo **Microsoft Edge do Windows** (Playwright, canal `msedge`), não pelo Chromium baixado.
- Configuração (inclusive senhas) em `%LOCALAPPDATA%\ImpressoraPrestacoes\config.json`, editada pela tela. Não lê
  `.env` ao rodar: os dados do banco vêm **embutidos na montagem** (`gerar_padrao_banco.py` lê o `.env` da máquina que
  monta e gera o módulo `impressora_padrao_banco`, apagado depois e fora do git); valem enquanto o campo estiver vazio.
- Senhas do `config.json` (eGarra e banco) cifradas pelo Windows (DPAPI, escopo do usuário; 11/12/2026): ficam como
  `dpapi:...` e só o mesmo usuário, na mesma máquina, as lê. Config antigo em texto puro é regravado cifrado ao abrir.
  Copiar o `config.json` para outra máquina ou usuário perde as senhas: preencha de novo na tela. A senha do banco
  continua embutida no .exe (decisão pendente do Misael sobre usuário de banco restrito).
- Login do eGarra opcional: a sessão aberta pelo botão "Entrar no eGarra" fica no perfil do Edge do programa; com
  e-mail e senha nas Configurações, entra sozinho (até 3 vezes por dia).
- No lugar da linha do painel, um "grupo" por tarefa; o anexo de parcela entra no grupo do mesmo caso criado nos
  últimos 30 dias (no projeto: a linha ativa do caso). Consequência: a mesma prestação anexada de novo na parcela
  mais de 30 dias depois sai de novo. Com um só grupo do caso já decidido, o anexo de parcela com outro valor vira grupo
  novo (11/12/2026), e o PDF de um grupo já impresso não é trocado. "Resolvido na tela" conta como impresso nessa
  regra.
- Estado "📤 Enviando", gravado logo antes de mandar à impressora: se o programa cair no meio, na rodada seguinte vira
  "Conferir a impressora" e nunca imprime de novo sozinho (11/12/2026).
- Dúvida do classificador e anexo que não baixa aparecem na lista da tela, com botões.
- Desde 10/12/2026 (como no projeto) a prestação vale em qualquer lugar do eGarra: andamento do caso ou do processo
  sem tarefa, tarefa de outra classificação, documentos da tarefa, anexo do caso (fonte `outro_lugar`, 20 por
  rodada). Dali, a dúvida só aparece com nome de prestação, o que não é prestação é apagado, e a cópia de uma
  prestação que já tem item no caso (mesmos valores e datas no documento) não sai de novo. ⚠️ Vale a partir da
  próxima montagem do programa (`montar.ps1`).
- **Resumo por e-mail** (só deste programa): o que foi impresso e o que pede atenção, à mão ou sozinho nos dias úteis
  (`resumo.py`). Envio por `email_outlook.py`, num processo filho com limite de tempo, por dois caminhos:
  - **Outlook na web** (padrão; `email_web.py`): Edge escondido com perfil próprio (`perfil_outlook`), link direto de
    e-mail novo, corpo HTML colado, clique em "Enviar". Testado em 09/12/2026: login sozinho pela conta do Windows. É
    o caminho de quem usa o **novo Outlook**, que não aceita automação. ⚠️ Depende da tela do Outlook na web.
  - **Outlook clássico** (COM). ⚠️ Não testado de ponta a ponta (sem Outlook clássico configurado na máquina de teste).
  - Login pelo Graph com o app do Azure do projeto foi testado e recusado (app confidencial, sem `http://localhost`).

O que mudar no projeto **não** chega aqui sozinho: é preciso copiar de novo e montar outra versão.

## Montar o .exe

Na raiz do repositório:

```powershell
powershell -ExecutionPolicy Bypass -File .\impressora_prestacao\montar.ps1
```

Cria (se faltar) o venv `%USERPROFILE%\venvs\impressora-prestacao`, instala `requirements.txt` e
`requirements-montagem.txt` (versões travadas) e gera `impressora_prestacao\dist\ImpressoraPrestacoes.zip` (a pasta
`dist/` fica fora do git). Envie o zip.

Rodar pelo código, sem montar: `python -m impressora_prestacao` (com o venv acima). Testes:
`tests/test_impressora_prestacao.py` (com eGarra, navegador e impressora falsos).
