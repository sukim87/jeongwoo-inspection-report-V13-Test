"""Render existing Excel report pages to PNG for inline Outlook mail."""
from io import BytesIO
from pathlib import Path
import subprocess
import tempfile
from PIL import Image


def excel_to_mail_images(excel_bytes, include_second=False):
    """Return [('갑지', png_bytes), ('을지', png_bytes)] when requested.

    The workbook's quick-entry sheet must remain hidden, and the two
    report sheets must each print on one page as in the V13 template.
    """
    with tempfile.TemporaryDirectory(prefix='jimc_mail_') as directory:
        folder = Path(directory)
        source = folder / 'report.xlsx'
        source.write_bytes(excel_bytes)
        profile = (folder / 'lo_profile').as_uri()
        subprocess.run(
            ['libreoffice', f'-env:UserInstallation={profile}', '--headless',
             '--convert-to', 'pdf', '--outdir', str(folder), str(source)],
            check=True, stdout=subprocess.PIPE, stderr=subprocess.PIPE, timeout=90,
        )
        pdf = folder / 'report.pdf'
        if not pdf.exists():
            raise RuntimeError('Excel PDF 변환 결과가 없습니다.')
        # Render only the pages actually required by the email.
        end_page = 2 if include_second else 1
        subprocess.run(
            ['pdftoppm', '-f', '1', '-l', str(end_page), '-r', '145',
             '-png', str(pdf), str(folder / 'page')],
            check=True, stdout=subprocess.PIPE, stderr=subprocess.PIPE, timeout=90,
        )
        files = sorted(folder.glob('page-*.png'))
        if len(files) != end_page:
            raise RuntimeError('보고서 인쇄 페이지가 예상한 1~2페이지와 다릅니다. 인쇄 영역을 확인하세요.')
        result = []
        for label, filename in zip(['갑지', '을지'], files):
            with Image.open(filename) as image:
                output = BytesIO()
                image.convert('RGB').save(output, format='PNG', optimize=True)
                result.append((label, output.getvalue()))
        return result
