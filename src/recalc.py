"""LibreOffice로 수식을 계산해 값을 저장한다. Excel에서 열고 저장해도 같은 결과가 된다."""
import shutil
import subprocess
import tempfile
from pathlib import Path

F = Path(__file__).resolve().parents[1] / "model" / "Vitzrocell_Financial_Model.xlsx"

if __name__ == "__main__":
    exe = shutil.which("soffice") or shutil.which("libreoffice")
    if not exe:
        raise SystemExit("LibreOffice가 없습니다. Excel에서 파일을 열어 저장하면 됩니다.")
    with tempfile.TemporaryDirectory() as d:
        subprocess.run([exe, "--headless", "--convert-to", "xlsx:Calc MS Excel 2007 XML", "--outdir", d, str(F)], check=True, capture_output=True, timeout=300)
        shutil.copy(Path(d) / F.name, F)
    print("계산 완료:", F)
