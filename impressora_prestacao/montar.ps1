# Monta a pasta portátil da Impressora de Prestações (.exe + tudo o que ele usa) e o .zip para enviar aos colegas.
# Uso (na raiz do repositório):  powershell -ExecutionPolicy Bypass -File .\impressora_prestacao\montar.ps1
# Resultado: impressora_prestacao\dist\ImpressoraPrestacoes\ (pasta) e impressora_prestacao\dist\ImpressoraPrestacoes.zip

$ErrorActionPreference = "Stop"
$pasta = $PSScriptRoot
$raiz = Split-Path $pasta -Parent
$venv = Join-Path $env:USERPROFILE "venvs\impressora-prestacao"
$python = Join-Path $venv "Scripts\python.exe"

if (-not (Test-Path $python)) {
    Write-Host "Criando o ambiente de montagem em $venv ..."
    $base = (Get-Command py -ErrorAction SilentlyContinue)
    if ($base) { & py -3 -m venv $venv } else { & python -m venv $venv }
}
& $python -m pip install -q --disable-pip-version-check -r (Join-Path $pasta "requirements.txt") -r (Join-Path $pasta "requirements-montagem.txt")
if ($LASTEXITCODE -ne 0) { throw "Falhou a instalação das dependências." }

$trabalho = Join-Path $env:LOCALAPPDATA "Temp\impressora-prestacao-montagem"
$icone = Join-Path $trabalho "icone.ico"
New-Item -ItemType Directory -Force $trabalho | Out-Null
& $python -c "import sys; sys.path.insert(0, r'$raiz'); from impressora_prestacao.app import _imagem_icone, VERDE; _imagem_icone(VERDE).save(r'$icone', sizes=[(16,16),(32,32),(48,48),(64,64)])"
if ($LASTEXITCODE -ne 0) { throw "Falhou a criação do ícone." }

# Banco padrão: lido do .env desta máquina e embutido só no .exe (módulo gerado fora do repositório, apagado no fim)
$gerado = Join-Path $trabalho "gerado"
New-Item -ItemType Directory -Force $gerado | Out-Null
$envArq = Join-Path $env:LOCALAPPDATA "Garra-Automacoes\.env"
& $python (Join-Path $pasta "gerar_padrao_banco.py") $envArq $gerado
if ($LASTEXITCODE -ne 0) { throw "Falhou a leitura do banco padrão." }

$dist = Join-Path $pasta "dist"
& $python -m PyInstaller --noconfirm --clean --windowed --name ImpressoraPrestacoes `
    --icon $icone --paths $raiz --paths $gerado --hidden-import impressora_padrao_banco `
    --distpath $dist --workpath (Join-Path $trabalho "build") --specpath $trabalho `
    --collect-all playwright `
    --hidden-import pystray._win32 `
    --hidden-import dxpdf `
    (Join-Path $pasta "__main__.py")
$resultado = $LASTEXITCODE
Remove-Item -Recurse -Force $gerado, (Join-Path $trabalho "build") -ErrorAction SilentlyContinue  # credenciais fora
if ($resultado -ne 0) { throw "Falhou o PyInstaller." }

Copy-Item (Join-Path $pasta "LEIA-ME.txt") (Join-Path $dist "ImpressoraPrestacoes\LEIA-ME.txt") -Force
# zip pelo Python, com novas tentativas: logo depois da montagem o antivírus costuma estar lendo os arquivos
& $python -c @"
import shutil, time, pathlib
dist = pathlib.Path(r'$dist')
for tentativa in range(6):
    try:
        shutil.make_archive(str(dist / 'ImpressoraPrestacoes'), 'zip', dist, 'ImpressoraPrestacoes')
        break
    except PermissionError:
        time.sleep(10)
else:
    raise SystemExit('arquivo em uso: rode de novo daqui a pouco')
"@
if ($LASTEXITCODE -ne 0) { throw "Falhou o zip." }
Write-Host "Pronto: $(Join-Path $dist 'ImpressoraPrestacoes.zip')"
