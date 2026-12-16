import sys
from pathlib import Path

if not __package__:  # rodado como script (início com o Windows sem o .exe): põe a pasta de cima no caminho
    sys.path.insert(0, str(Path(__file__).resolve().parent.parent))

from impressora_prestacao.app import main  # noqa: E402

sys.exit(main())
