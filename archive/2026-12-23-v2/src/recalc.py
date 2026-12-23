"""LibreOffice로 수식을 계산해 결과값을 파일에 저장한다. Excel에서 열면 다시 계산된다."""
import shutil
import subprocess
import tempfile
from pathlib import Path
import openpyxl

F = Path(__file__).resolve().parents[1] / "model" / "Vitzrocell_Financial_Model.xlsx"


def values(path):
    """파일을 바꾸지 않고 계산된 값만 읽는다."""
    exe = shutil.which("soffice") or shutil.which("libreoffice")
    if not exe:
        raise SystemExit("LibreOffice가 없습니다. Excel에서 파일을 열어 저장하면 됩니다.")
    with tempfile.TemporaryDirectory() as d:
        subprocess.run([exe, f"-env:UserInstallation=file://{d}/p", "--headless", "--convert-to", "xlsx:Calc MS Excel 2007 XML", "--outdir", d, str(path)], check=True, capture_output=True, timeout=300)
        return openpyxl.load_workbook(Path(d) / Path(path).name, data_only=True)


if __name__ == "__main__":
    exe = shutil.which("soffice") or shutil.which("libreoffice")
    with tempfile.TemporaryDirectory() as d:
        subprocess.run([exe, f"-env:UserInstallation=file://{d}/p", "--headless", "--convert-to", "xlsx:Calc MS Excel 2007 XML", "--outdir", d, str(F)], check=True, capture_output=True, timeout=300)
        shutil.copy(Path(d) / F.name, F)
    print("계산 완료:", F)
