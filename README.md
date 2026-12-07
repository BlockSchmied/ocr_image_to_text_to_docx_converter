# ocr_image_to_text_to_docx_converter
OCR Script to automatical convert images to small images, then to txt files and as result to docx 

# Buch-OCR mit GLM-OCR

**Automatisierte Texterkennung für Buchseiten und Dokumente mit GLM-OCR und Ollama**

Buch-OCR ist ein Python-Skript zur automatisierten Texterkennung (OCR) von eingescannten oder fotografierten Buchseiten und Dokumenten.

Das Programm verwendet das lokale KI-Modell **GLM-OCR über Ollama**, um Texte aus Bildern zu erkennen. Die Bilder werden automatisch optimiert, sortiert und umbenannt. Die erkannten Texte werden einzeln als TXT-Dateien gespeichert und zusätzlich zu einem zusammenhängenden Word-Dokument (DOCX) verarbeitet.

Das Projekt eignet sich insbesondere zur Digitalisierung älterer Bücher, Tagebücher, historischer Dokumente und umfangreicher Bildersammlungen.

## Funktionen

- **KI-gestützte Texterkennung:** Verwendung von GLM-OCR über Ollama.
- **Automatische Bildoptimierung:** Bilder werden auf maximal 1600 Pixel Kantenlänge verkleinert.
- **Unterstützte Bildformate:** JPG, JPEG, PNG, WEBP, BMP, TIFF und TIF.
- **Natürliche Dateisortierung:** Beispielsweise 1, 2, 3, 10 statt 1, 10, 2, 3.
- **Flexible Sortierung:** Aufsteigend oder absteigend.
- **Individuelle Buchbenennung:** Der Benutzer gibt den Buchtitel und das erste nummerierte Seitenbild vor.
- **Automatische Dateibenennung:** Vorsatzseiten erhalten Buchstaben, reguläre Buchseiten fortlaufende Nummern.
- **Einzelne TXT-Dateien:** Jede erkannte Seite wird als eigene Textdatei gespeichert.
- **Automatische Word-Erstellung:** Alle erkannten Texte werden in einem DOCX-Dokument zusammengeführt.
- **Seitennummerierung:** Vorsatzseiten ohne Seitenzahlen, reguläre Buchseiten mit fortlaufender Nummerierung.
- **Einzelverarbeitung:** Die Bilder werden nacheinander verarbeitet, um unnötige gleichzeitige GPU-Belastung zu vermeiden.
- **Fehlerbehandlung:** Zeitüberschreitungen und OCR-Fehler werden protokolliert und im Word-Dokument kenntlich gemacht.

## Voraussetzungen

Das Programm benötigt folgende Komponenten:

| Komponente | Verwendung |
|---|---|
| Python 3 | Ausführung des Skripts |
| Ollama | Lokale Bereitstellung des KI-Modells |
| GLM-OCR | Texterkennung |
| Pillow | Bildbearbeitung |
| python-docx | Erstellung der Word-Dokumente |

### Hardware

Die benötigte Hardware hängt insbesondere von der Bildauflösung, dem Context und der verfügbaren GPU bzw. dem Arbeitsspeicher ab.

Das verwendete Modell benötigt ausreichend verfügbaren Speicher. Eine CUDA-fähige NVIDIA-Grafikkarte kann die Verarbeitung beschleunigen.

Die Konfiguration mit 8192 Context ist eine Ausgangseinstellung und muss gegebenenfalls an die vorhandene Hardware angepasst werden.

## Installation

Die folgende Anleitung beschreibt die Installation unter Linux Mint bzw. Ubuntu.

### 1. Python installieren

Falls Python noch nicht installiert ist:

```bash
sudo apt update
sudo apt install python3 python3-full python3-venv
```

### 2. Ollama installieren

Ollama wird benötigt, um GLM-OCR lokal auszuführen.

Die Installationsanleitung befindet sich auf der offiziellen Webseite:

https://ollama.com/

Nach der Installation überprüfen:

```bash
ollama --version
```

### 3. GLM-OCR herunterladen

Das Basismodell herunterladen:

```bash
ollama pull glm-ocr
```

Anschließend überprüfen:

```bash
ollama list
```

Das Modell sollte unter folgendem Namen erscheinen:

```text
glm-ocr:latest
```

### 4. Optional: GLM-OCR mit 8K Context erstellen

Für dieses Projekt wird standardmäßig das Modell `glm-ocr-8k:latest` verwendet.

Dazu muss eine Datei namens `Modelfile` erstellt werden.

```bash
nano Modelfile
```

Folgenden Inhalt einfügen:

```text
FROM glm-ocr:latest
PARAMETER num_ctx 8192
```

Speichern mit:

- STRG + O
- Enter
- STRG + X

Anschließend das neue Modell erstellen:

```bash
ollama create glm-ocr-8k -f Modelfile
```

Überprüfen:

```bash
ollama list
```

Das Modell sollte nun als `glm-ocr-8k:latest` angezeigt werden.

**Hinweis:** Der größere Context benötigt zusätzlichen Speicher. Ob 8192 Context mit der vorhandenen Hardware zuverlässig funktionieren, muss praktisch getestet werden.

### 5. Projekt herunterladen

Das Repository herunterladen oder klonen.

Beispielsweise:

```bash
git clone DEINE-GITHUB-REPOSITORY-URL
```

Anschließend in den Projektordner wechseln:

```bash
cd Buch-OCR-mit-GLM-OCR
```

### 6. Virtuelle Python-Umgebung erstellen

Empfohlen wird eine virtuelle Umgebung, damit die systemweite Python-Installation nicht verändert wird.

```bash
python3 -m venv venv
```

Aktivieren:

```bash
source venv/bin/activate
```

Die Terminalzeile sollte nun mit `(venv)` beginnen.

### 7. Python-Abhängigkeiten installieren

```bash
python -m pip install --upgrade pip
python -m pip install Pillow python-docx
```

Installation überprüfen:

```bash
python -c "from PIL import Image; from docx import Document; print('Installation erfolgreich!')"
```

## Ordnerstruktur

Das Projekt erwartet folgende Verzeichnisstruktur:

```text
Buch-OCR-mit-GLM-OCR/
│
├── ocr_batch.py
├── Modelfile
│
├── Eingabe/
│
├── Sortiert/
│
├── Ausgabe/
│
└── venv/
```

Die Ordner haben folgende Aufgaben:

| Ordner | Funktion |
|---|---|
| Eingabe | Ursprüngliche Bilder |
| Sortiert | Optimierte und umbenannte JPG-Bilder |
| Ausgabe | Erkannte TXT-Dateien und Word-Dokument |

Die Ordner `Eingabe`, `Sortiert` und `Ausgabe` werden bei Bedarf automatisch angelegt.

Die ursprünglichen Bilder im Ordner `Eingabe` bleiben unverändert.

## Verwendung

### 1. Bilder vorbereiten

Alle Bilder des zu digitalisierenden Buches in den Ordner `Eingabe` kopieren.

Die ursprünglichen Dateinamen sind dabei unerheblich. Wichtig ist lediglich, dass sie sich durch ihre Namen in die gewünschte Reihenfolge bringen lassen.

### 2. Programm starten

Zunächst in den Projektordner wechseln:

```bash
cd Buch-OCR-mit-GLM-OCR
```

Virtuelle Umgebung aktivieren:

```bash
source venv/bin/activate
```

Programm starten:

```bash
python ocr_batch.py
```

### 3. Benutzereingaben

Das Programm stellt nacheinander drei Fragen.

**Frage 1:**

```text
Buchtitel:
```

Hier wird der gewünschte Buchtitel eingegeben.

Beispiel:

```text
Uropas Kriegstagebuch
```

**Frage 2:**

```text
Name der 1. Seite (Dateiname oder ohne Endung):
```

Hier wird der Dateiname des Bildes eingegeben, mit dem die reguläre Seitennummerierung beginnen soll.

Beispiel:

```text
20260909_225851
```

Die Dateiendung kann angegeben werden, muss aber nicht.

Alle Bilder, die in der sortierten Reihenfolge vor diesem Bild liegen, werden als Vorsatzseiten behandelt.

**Frage 3:**

```text
Aufsteigend sortieren? (J/N):
```

Hier wird die Sortierrichtung festgelegt.

- J = Aufsteigend
- N = Absteigend

Anschließend beginnt die automatische Verarbeitung.

## Automatische Dateibenennung

Die Benennung erfolgt abhängig von der Position des ersten regulären Buchseitenbildes.

### Vorsatzseiten

Alle Bilder vor der angegebenen ersten Buchseite erhalten Buchstaben:

```text
Uropas_Kriegstagebuch_Seite0_a.jpg
Uropas_Kriegstagebuch_Seite0_b.jpg
Uropas_Kriegstagebuch_Seite0_c.jpg
```

Die Buchstabenfolge funktioniert auch über 26 Seiten hinaus:

```text
..._Seite0_y
..._Seite0_z
..._Seite0_aa
..._Seite0_ab
```

### Reguläre Buchseiten

Ab dem angegebenen ersten Buchseitenbild beginnt die Nummerierung bei 1:

```text
Uropas_Kriegstagebuch_Seite_1.jpg
Uropas_Kriegstagebuch_Seite_2.jpg
Uropas_Kriegstagebuch_Seite_3.jpg
Uropas_Kriegstagebuch_Seite_4.jpg
```

## Verarbeitung der Bilder

Jedes Bild wird einzeln verarbeitet.

Dabei passieren folgende Schritte:

1. Bild aus `Eingabe` laden.
2. Bild anhand der EXIF-Informationen korrekt ausrichten.
3. Bild auf maximal 1600 Pixel Kantenlänge verkleinern.
4. Transparente Bereiche auf weißen Hintergrund setzen.
5. Bild als JPG mit Qualität 92 speichern.
6. Optimiertes Bild im Ordner `Sortiert` ablegen.
7. Bild an GLM-OCR übergeben.
8. Erkannten Text als TXT-Datei speichern.

Die Verarbeitung erfolgt nacheinander und nicht parallel.

## Erstellung des Word-Dokuments

Nach Abschluss der OCR-Verarbeitung wird automatisch ein Word-Dokument erstellt.

Der Dateiname entspricht dem eingegebenen Buchtitel:

```text
Uropas_Kriegstagebuch.docx
```

Das Dokument enthält sämtliche erkannten Texte in der ursprünglichen Verarbeitungsreihenfolge.

Dabei gelten folgende Regeln:

- Jeder OCR-Text beginnt auf einer neuen Word-Seite.
- Vorsatzseiten erhalten keine Seitenzahlen.
- Die reguläre Buchseitennummerierung beginnt bei 1.
- Die Seitenzahl wird unten im Fußbereich zentriert als `Seite 1`, `Seite 2` usw. angezeigt.
- Leere OCR-Ergebnisse werden als `[Kein Text erkannt]` gekennzeichnet.
- OCR-Fehler werden im Dokument kenntlich gemacht.

**Hinweis:** Sehr lange OCR-Texte können innerhalb von Word über mehrere physische Seiten laufen. Die Seitenumbrüche markieren jeweils den Beginn eines neuen Bildtextes.

## Ergebnis

Nach erfolgreicher Verarbeitung sieht die Ordnerstruktur beispielsweise so aus:

```text
Buch-OCR-mit-GLM-OCR/
│
├── Eingabe/
│   ├── bild001.jpg
│   ├── bild002.jpg
│   └── bild003.jpg
│
├── Sortiert/
│   ├── Uropas_Kriegstagebuch_Seite0_a.jpg
│   ├── Uropas_Kriegstagebuch_Seite_1.jpg
│   └── Uropas_Kriegstagebuch_Seite_2.jpg
│
└── Ausgabe/
    ├── Uropas_Kriegstagebuch_Seite0_a.txt
    ├── Uropas_Kriegstagebuch_Seite_1.txt
    ├── Uropas_Kriegstagebuch_Seite_2.txt
    └── Uropas_Kriegstagebuch.docx
```

Damit stehen sowohl die optimierten Originalbilder als auch die einzelnen OCR-Texte und das zusammenhängende Word-Dokument zur Verfügung.

## Konfiguration

Die wichtigsten Einstellungen können direkt am Anfang von `ocr_batch.py` angepasst werden.

| Einstellung | Standardwert | Bedeutung |
|---|---|---|
| `MODEL` | `glm-ocr-8k:latest` | Verwendetes Ollama-Modell |
| `MAX_IMAGE_SIZE` | `1600` | Maximale Bildkantenlänge |
| `JPEG_QUALITY` | `92` | JPEG-Bildqualität |
| `TIMEOUT` | `600` | Maximale OCR-Verarbeitungszeit in Sekunden |

Beispielsweise kann die Bildauflösung reduziert werden, wenn die Grafikkarte zu wenig Speicher besitzt:

```python
MAX_IMAGE_SIZE = 1280
```

## Fehlerbehebung

### Modell nicht gefunden

Fehlermeldung:

```text
pulling manifest
Error: pull model manifest: file does not exist
```

Lösung:

```bash
ollama list
```

Prüfen, ob das Modell `glm-ocr-8k:latest` vorhanden ist.

Falls nicht, die Modelfile überprüfen und das Modell erneut erstellen.

### CUDA Out of Memory

Wenn der Grafikspeicher nicht ausreicht:

- Bildgröße von 1600 auf 1280 Pixel reduzieren.
- Andere GPU-intensive Anwendungen schließen.
- Verfügbaren Grafikspeicher überprüfen.
- Gegebenenfalls eine kleinere Modellvariante verwenden.

### Python-Modul nicht gefunden

Fehlermeldung:

```text
ModuleNotFoundError: No module named 'docx'
```

Lösung:

```bash
source venv/bin/activate
python -m pip install python-docx Pillow
```

### Externally managed environment

Wenn Python die Installation mit `externally-managed-environment` verweigert, sollte eine virtuelle Umgebung verwendet werden.

Nicht empfohlen ist die Installation mit `--break-system-packages`.

### OCR dauert zu lange

Die maximale Verarbeitungszeit beträgt standardmäßig 600 Sekunden.

Dieser Wert kann in der Konfiguration angepasst werden:

```python
TIMEOUT = 600
```

## Hinweise

- Die Bilder im Ordner `Eingabe` werden nicht verändert.
- Die optimierten Bilder werden dauerhaft im Ordner `Sortiert` gespeichert.
- Die Textdateien und das Word-Dokument werden im Ordner `Ausgabe` abgelegt.
- Bereits vorhandene Dateien mit identischen Ausgabenamen können überschrieben werden.
- Die Verarbeitung erfolgt lokal über Ollama. Es ist kein externer OCR-Dienst erforderlich.
- Eine Internetverbindung wird für die erstmalige Installation und den Download des Modells benötigt.

## Lizenz

Die Lizenz für dieses Projekt wird vom Repository-Betreiber festgelegt.

---

**Entwickelt für die Digitalisierung von Büchern, Tagebüchern und historischen Dokumenten.**

Technologie: Python · Ollama · GLM-OCR · Pillow · python-docx

---

## Hinweis zur Dokumentation

Diese Dokumentation wurde mithilfe von ChatGPT erstellt und redaktionell überarbeitet. 

