"""Genera la vista animada de los README a partir de los PNG que exporta PowerPoint en Windows.

Uso, desde la raíz del repo:
    python scripts/presentacion_ejecutiva.py --salida tmp_deck      # el deck con la última fila de Supabase
    python Assets/arquitectura/montaje_presentacion.py "tmp_deck/Reporte Ejecutivo.pptx"
"""

import argparse
import subprocess
import sys
import tempfile
from pathlib import Path

from PIL import Image

DESTINO = Path(__file__).resolve().parent.parent / "Presentacion.gif"


def exportar(pptx: Path, carpeta: Path) -> list[Path]:
    """Exporta a PNG con PowerPoint a mayor resolución que el GIF final."""
    archivo_ps = str(pptx).replace("'", "''")
    carpeta_ps = str(carpeta).replace("'", "''")
    script = (
        "$pp = New-Object -ComObject PowerPoint.Application; "
        "try { "
        f"$p = $pp.Presentations.Open('{archivo_ps}', -1, 0, 0); "
        f"for ($i = 1; $i -le $p.Slides.Count; $i++) {{ "
        f"$p.Slides.Item($i).Export('{carpeta_ps}\\slide' + $i + '.png', "
        "'PNG', 1120, 630) }; "
        "$p.Close() } finally { $pp.Quit() }"
    )
    subprocess.run(["powershell", "-NoProfile", "-Command", script], check=True)
    return sorted(carpeta.glob("slide*.png"), key=lambda r: int(r.stem.removeprefix("slide")))


def guardar_gif(diapositivas: list[Path], destino: Path) -> None:
    """Reproduce el deck en orden, con un cuadro por diapositiva."""
    cuadros = []
    for ruta in diapositivas:
        with Image.open(ruta) as slide:
            cuadro = slide.convert("RGB").resize((896, 504), Image.Resampling.LANCZOS)
        cuadros.append(cuadro.quantize(colors=256))
    cuadros[0].save(destino, save_all=True, append_images=cuadros[1:],
                    duration=[2600] + [3200] * (len(cuadros) - 1), loop=0, optimize=True)


def main(argv: list[str]) -> None:
    parser = argparse.ArgumentParser(description=__doc__, formatter_class=argparse.RawDescriptionHelpFormatter)
    parser.add_argument("pptx", type=Path)
    parser.add_argument("--salida", type=Path, default=DESTINO, help="Ruta del GIF")
    args = parser.parse_args(argv)
    with tempfile.TemporaryDirectory() as temporal:
        diapositivas = exportar(args.pptx.resolve(), Path(temporal))
        if not diapositivas:
            parser.exit(1, "PowerPoint no exportó ninguna diapositiva.\n")
        guardar_gif(diapositivas, args.salida)
    print(f"{args.salida}: {len(diapositivas)} diapositivas, {args.salida.stat().st_size / 1024:,.0f} KB")


if __name__ == "__main__":
    main(sys.argv[1:])
