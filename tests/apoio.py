"""Auxiliar de teste: .docx mínimo e válido (copiado de tests/test_recebimentos_impressao.py do Garra-Automacoes)."""

from pathlib import Path


def _docx_real(caminho: Path, paragrafos: list[str], alteracao: bool = False) -> Path:
    """.docx mínimo e válido (o dxpdf exige content types e rels)."""
    import zipfile

    w = "http://schemas.openxmlformats.org/wordprocessingml/2006/main"
    corpo = "".join(f"<w:p><w:r><w:t>{p}</w:t></w:r></w:p>" for p in paragrafos)
    if alteracao:
        corpo += '<w:p><w:ins w:id="1" w:author="x"><w:r><w:t>novo</w:t></w:r></w:ins></w:p>'
    with zipfile.ZipFile(caminho, "w") as z:
        z.writestr("[Content_Types].xml", (
            '<?xml version="1.0" encoding="UTF-8"?><Types xmlns="http://schemas.openxmlformats.org/package/2006/'
            'content-types"><Default Extension="rels" ContentType="application/vnd.openxmlformats-package.'
            'relationships+xml"/><Default Extension="xml" ContentType="application/xml"/><Override PartName="/word/'
            'document.xml" ContentType="application/vnd.openxmlformats-officedocument.wordprocessingml.document.main'
            '+xml"/></Types>'))  # fmt: skip
        z.writestr("_rels/.rels", (
            '<?xml version="1.0" encoding="UTF-8"?><Relationships xmlns="http://schemas.openxmlformats.org/package/'
            '2006/relationships"><Relationship Id="rId1" Type="http://schemas.openxmlformats.org/officeDocument/2006/'
            'relationships/officeDocument" Target="word/document.xml"/></Relationships>'))  # fmt: skip
        z.writestr("word/document.xml", f'<w:document xmlns:w="{w}"><w:body>{corpo}</w:body></w:document>')
    return caminho
