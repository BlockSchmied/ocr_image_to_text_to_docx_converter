
from pathlib import Path
from PIL import Image, ImageOps
from docx import Document
from docx.shared import Pt
from docx.enum.text import WD_ALIGN_PARAGRAPH
from docx.enum.section import WD_SECTION
from docx.oxml import OxmlElement
from docx.oxml.ns import qn
import subprocess
import re
import string


# --------------------------------------------------
# EINSTELLUNGEN
# --------------------------------------------------

INPUT_FOLDER = Path("./Eingabe")
SORTED_FOLDER = Path("./Sortiert")
OUTPUT_FOLDER = Path("./Ausgabe")

MODEL = "glm-ocr-8k:latest"

MAX_IMAGE_SIZE = 1600
JPEG_QUALITY = 92
TIMEOUT = 600

IMAGE_EXTENSIONS = {
    ".png", ".jpg", ".jpeg", ".webp",
    ".bmp", ".tiff", ".tif"
}


# --------------------------------------------------
# HILFSFUNKTIONEN
# --------------------------------------------------

def natural_sort_key(path):
    """Sortiert Dateinamen natürlich: 1, 2, 10 statt 1, 10, 2."""
    return [
        int(part) if part.isdigit() else part.lower()
        for part in re.split(r"(\d+)", path.name)
    ]


def clean_filename(text):
    """Entfernt Zeichen, die in Dateinamen problematisch sind."""
    text = re.sub(r'[<>:"/\\|?*]', "_", text)
    return text.strip().rstrip(".")


def letter_sequence(number):
    """Erzeugt a, b, ... z, aa, ab usw."""
    result = ""

    while number > 0:
        number -= 1
        result = chr(97 + number % 26) + result
        number //= 26

    return result


def prepare_image(source, destination):
    """Dreht und verkleinert ein Bild und speichert es als JPG."""

    with Image.open(source) as image:
        image = ImageOps.exif_transpose(image)

        image.thumbnail(
            (MAX_IMAGE_SIZE, MAX_IMAGE_SIZE),
            Image.Resampling.LANCZOS
        )

        # Transparente Bilder auf weißen Hintergrund setzen
        image = image.convert("RGBA")
        background = Image.new("RGBA", image.size, "white")
        background.alpha_composite(image)

        image = background.convert("RGB")

        image.save(
            destination,
            "JPEG",
            quality=JPEG_QUALITY,
            optimize=True
        )


def run_ocr(image_path):
    """Übergibt ein Bild an Ollama und liefert den erkannten Text."""

    command = [
        "ollama",
        "run",
        MODEL,
        f"Text Recognition: {image_path.resolve()}"
    ]

    result = subprocess.run(
        command,
        capture_output=True,
        text=True,
        encoding="utf-8",
        errors="replace",
        timeout=TIMEOUT
    )

    if result.returncode != 0:
        raise RuntimeError(result.stderr or "Unbekannter Ollama-Fehler")

    return result.stdout.strip()


# --------------------------------------------------
# WORD-DOKUMENT
# --------------------------------------------------

def add_page_number_footer(section):
    """Fügt im Fußbereich das Feld 'Seite 1' ein."""

    section.footer.is_linked_to_previous = False

    paragraph = section.footer.paragraphs[0]
    paragraph.alignment = WD_ALIGN_PARAGRAPH.CENTER

    paragraph.add_run("Seite ")

    field = OxmlElement("w:fldSimple")
    field.set(qn("w:instr"), "PAGE")

    paragraph._p.append(field)


def restart_page_numbering(section):
    """Beginnt die Seitennummerierung in diesem Abschnitt bei 1."""

    section_properties = section._sectPr

    page_numbering = OxmlElement("w:pgNumType")
    page_numbering.set(qn("w:start"), "1")

    section_properties.append(page_numbering)


def add_text_page(document, text):
    """Fügt einen OCR-Text in das Word-Dokument ein."""

    if not text.strip():
        text = "[Kein Text erkannt]"

    for line in text.splitlines():
        paragraph = document.add_paragraph()
        paragraph.paragraph_format.space_after = Pt(4)

        run = paragraph.add_run(line)
        run.font.size = Pt(10)


def create_word_document(results, title, output_path):
    """Erstellt ein Word-Dokument mit einer OCR-Seite pro Bild."""

    document = Document()

    document.core_properties.title = title

    # Grundlegende Formatierung
    style = document.styles["Normal"]
    style.font.name = "Arial"
    style.font.size = Pt(10)

    # Erste Buchseiten: Seite0_a, Seite0_b usw.
    zero_pages = [r for r in results if r["type"] == "zero"]

    # Normale Buchseiten: Seite_1, Seite_2 usw.
    numbered_pages = [r for r in results if r["type"] == "numbered"]

    # Erster Abschnitt: ohne Seitenzahlen
    first_section = document.sections[0]

    for index, result in enumerate(zero_pages):
        add_text_page(document, result["text"])

        if index < len(zero_pages) - 1:
            document.add_page_break()

    # Zweiter Abschnitt: mit Seitenzahlen
    if numbered_pages:
        if zero_pages:
            section = document.add_section(WD_SECTION.NEW_PAGE)
        else:
            section = first_section

        restart_page_numbering(section)
        add_page_number_footer(section)

        for index, result in enumerate(numbered_pages):
            add_text_page(document, result["text"])

            if index < len(numbered_pages) - 1:
                document.add_page_break()

    document.save(output_path)


# --------------------------------------------------
# HAUPTPROGRAMM
# --------------------------------------------------

def main():

    print("\n===================================")
    print("       BUCH-OCR MIT OLLAMA")
    print("===================================\n")

    # Benutzereingaben
    book_title = input("Buchtitel: ").strip()

    if not book_title:
        print("Kein Buchtitel eingegeben. Abbruch.")
        return

    first_page_name = input(
        "Name der 1. Seite (Dateiname oder ohne Endung): "
    ).strip()

    if not first_page_name:
        print("Kein Name der ersten Seite angegeben. Abbruch.")
        return

    while True:
        ascending = input(
            "Aufsteigend sortieren? (J/N): "
        ).strip().upper()

        if ascending in ("J", "N"):
            break

        print("Bitte J oder N eingeben.")

    book_title = clean_filename(book_title)

    # Ordner anlegen
    INPUT_FOLDER.mkdir(exist_ok=True)
    SORTED_FOLDER.mkdir(exist_ok=True)
    OUTPUT_FOLDER.mkdir(exist_ok=True)

    # Bilder einsammeln
    images = [
        file for file in INPUT_FOLDER.iterdir()
        if file.is_file()
        and file.suffix.lower() in IMAGE_EXTENSIONS
    ]

    if not images:
        print("\nKeine Bilder im Ordner Eingabe gefunden.")
        return

    # Sortieren
    images.sort(key=natural_sort_key, reverse=(ascending == "N"))

    # Bild der ersten Buchseite finden
    target_name = Path(first_page_name).stem.lower()

    start_index = None

    for index, image in enumerate(images):
        if image.stem.lower() == target_name:
            start_index = index
            break

    if start_index is None:
        print(
            f"\nDie angegebene erste Seite '{first_page_name}' "
            "wurde im Eingabe-Ordner nicht gefunden."
        )
        return

    print(f"\n{len(images)} Bilder gefunden.")
    print(f"Erste Buchseite: {images[start_index].name}")
    print("Starte Verarbeitung...\n")

    results = []

    success_count = 0
    error_count = 0

    # Alle Bilder der Reihe nach verarbeiten
    for index, image_path in enumerate(images):

        # Dateinamen festlegen
        if index < start_index:
            page_type = "zero"
            new_name = (
                f"{book_title}_Seite0_"
                f"{letter_sequence(index + 1)}"
            )
        else:
            page_type = "numbered"
            page_number = index - start_index + 1
            new_name = f"{book_title}_Seite_{page_number}"

        sorted_image = SORTED_FOLDER / f"{new_name}.jpg"
        output_txt = OUTPUT_FOLDER / f"{new_name}.txt"

        print(f"[{index + 1}/{len(images)}] {image_path.name}")
        print(f"  Neuer Name: {new_name}")

        try:
            # Bild vorbereiten und in Sortiert ablegen
            prepare_image(image_path, sorted_image)

            # OCR durchführen
            print("  OCR läuft...")

            recognized_text = run_ocr(sorted_image)

            # Text speichern
            output_txt.write_text(
                recognized_text,
                encoding="utf-8"
            )

            results.append({
                "name": new_name,
                "type": page_type,
                "text": recognized_text
            })

            success_count += 1
            print("  Fertig.\n")

        except subprocess.TimeoutExpired:
            error_count += 1
            print("  FEHLER: Zeitüberschreitung.\n")

            results.append({
                "name": new_name,
                "type": page_type,
                "text": "[OCR-Fehler: Zeitüberschreitung]"
            })

        except Exception as error:
            error_count += 1
            print(f"  FEHLER: {error}\n")

            results.append({
                "name": new_name,
                "type": page_type,
                "text": f"[OCR-Fehler: {error}]"
            })

    # Word-Dokument erstellen
    print("\nErstelle Word-Dokument...")

    docx_path = OUTPUT_FOLDER / f"{book_title}.docx"

    try:
        create_word_document(
            results,
            book_title,
            docx_path
        )

        print(f"Word-Dokument erstellt: {docx_path}")

    except Exception as error:
        print(f"Word-Dokument konnte nicht erstellt werden: {error}")

    # Abschluss
    print("\n===================================")
    print("             FERTIG")
    print("===================================")
    print(f"Bilder insgesamt: {len(images)}")
    print(f"Erfolgreich:      {success_count}")
    print(f"Fehler:           {error_count}")
    print(f"Sortierte Bilder: {SORTED_FOLDER}")
    print(f"Texte und DOCX:   {OUTPUT_FOLDER}")
    print("===================================\n")


if __name__ == "__main__":
    main()

