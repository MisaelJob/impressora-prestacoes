# Impressora de Prestações

Programa portátil (pasta com `.exe`, sem instalação) da Garrastazu Advogados: imprime as prestações de contas anexadas
no eGarra e envia por e-mail o aviso das prestações a pagar. Projeto provisório, isolado do repositório
`Garra-Automacoes` em 16/12/2026.

- Documentação do programa, regras copiadas e montagem do `.exe`: [impressora_prestacao/LEIA-ME.md](impressora_prestacao/LEIA-ME.md)
- Instruções para quem usa (vão dentro do zip): [impressora_prestacao/LEIA-ME.txt](impressora_prestacao/LEIA-ME.txt)

## Montar o .exe

```powershell
powershell -ExecutionPolicy Bypass -File .\impressora_prestacao\montar.ps1
```

## Testes

```powershell
python -m venv .venv
.\.venv\Scripts\python -m pip install -r requirements-dev.txt
.\.venv\Scripts\python -m pytest
```

## Segredos

Nunca versionar senha, usuário de banco ou token. O banco padrão é lido do `.env` da máquina que monta e embutido só
no `.exe` (`gerar_padrao_banco.py`); o módulo gerado fica fora do git.
