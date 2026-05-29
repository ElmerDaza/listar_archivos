import ast
import io
import shutil
import zlib
from pathlib import Path

import olefile

try:
    from PIL import Image
except ImportError:
    Image = None


def list_ole_streams(ruta_emb):
    """Devuelve los nombres de los streams OLE dentro del archivo .EMB."""
    with olefile.OleFileIO(ruta_emb) as ole:
        return ["/".join(stream) for stream in ole.listdir()]


def parse_bytes_literal_file(txt_path):
    """Lee un archivo que contiene un literal bytes y devuelve esos bytes."""
    path = Path(txt_path)
    text = path.read_text(encoding="utf-8")
    data = ast.literal_eval(text)
    if not isinstance(data, (bytes, bytearray)):
        raise ValueError(f"El archivo {txt_path} no contiene un literal bytes válido.")
    return bytes(data)


def decode_img_txt_to_png(txt_path, output_png_path=None):
    """Decodifica img.txt y guarda la imagen como PNG."""

    data = parse_bytes_literal_file(txt_path)
    if len(data) < 5:
        raise ValueError("Los datos son demasiado cortos para contener el bloque comprimido.")

    compressed = data[4:]
    try:
        decoded = zlib.decompress(compressed)
    except zlib.error as err:
        raise ValueError("No se pudo descomprimir el bloque zlib desde img.txt.") from err

    if output_png_path is None:
        output_png_path = Path(txt_path).with_suffix(".png")
    output_png_path = Path(output_png_path)

    if Image is None:
        jpeg_path = output_png_path.with_suffix(".jpg")
        jpeg_path.write_bytes(decoded)
        raise ImportError(
            f"Pillow no está instalado. Se guardó el contenido descomprimido como JPEG en: {jpeg_path}. "
            "Instala Pillow para convertir a PNG: python -m pip install pillow"
        )

    with Image.open(io.BytesIO(decoded)) as img:
        img.save(output_png_path, "PNG")

    return output_png_path


def create_txt_file(file_path, content):
    """Crea un archivo de texto con el contenido especificado."""
    path = Path(file_path)
    path.parent.mkdir(parents=True, exist_ok=True)  # Crea directorios si no existen
    with open(path, 'w', encoding='utf-8') as f:
        f.write(content)
    return path


def delete_file(file_path):
    """Borra el archivo especificado si existe."""
    path = Path(file_path)
    if path.exists() and path.is_file():
        path.unlink()
        return True
    return False


def delete_folder(folder_path):
    """Borra la carpeta especificada y todo su contenido si existe."""
    path = Path(folder_path)
    if path.exists() and path.is_dir():
        shutil.rmtree(path)
        return True
    return False


if __name__ == "__main__":
    base_dir = Path(__file__).resolve().parent
    txt_file = base_dir / "img.txt"
    png_file = base_dir / "img.png"

    path = Path(txt_file)
    text = path.read_text(encoding="utf-8")
    print("Decodificando", txt_file)
    try:
        resultado = decode_img_txt_to_png(text, png_file)
        print("PNG guardado en:", resultado)
    except Exception as exc:
        print("Error:", exc)
