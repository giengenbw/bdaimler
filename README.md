<p align="center">
  <img src="assets/logo.png" alt="Daimler FG code comparison" width="128" />
</p>

<h1 align="center">Daimler FG code comparison</h1>

<p align="center">Internal scripts that extract Daimler chassis codes from local PDFs into Excel and compare those workbooks. No SAP connection.</p>

<p align="center">
  <a href="#readme-en"><img alt="English" src="https://img.shields.io/badge/English-EN-0F766E?style=for-the-badge" /></a>
  <a href="#readme-de"><img alt="Deutsch" src="https://img.shields.io/badge/Deutsch-DE-0F766E?style=for-the-badge" /></a>
  <a href="#readme-zh"><img alt="中文" src="https://img.shields.io/badge/%E4%B8%AD%E6%96%87-ZH-0F766E?style=for-the-badge" /></a>
</p>

<p align="center">
  <img alt="Python" src="https://img.shields.io/badge/Python-3-3776AB?style=flat-square&logo=python&logoColor=white" />
  <img alt="version" src="https://img.shields.io/badge/version-n%2Fa-0F172A?style=flat-square" />
  <img alt="status" src="https://img.shields.io/badge/status-internal-B45309?style=flat-square" />
</p>

<a id="readme-en"></a>

## English

### Overview

This repository is a small internal toolkit for Daimler order documents (`Bestellunterlagen`) and an FG-Prüfung PDF. The Python files have hard-coded input names and no command-line arguments. There was no `README.md` before this file. There is no `requirements.txt` and no `LICENSE` file.

The `.txt` files (`FG_Bestellunterlagen_完整提示词.txt`, `提示词.txt`, `提示词2.txt`, `提示词3.txt`) are prompt notes. They are not runners and their text is not the program interface.

### What it does

Extractors write two columns, `Code` and `Description`. The code pattern is `^[A-Z][A-Z0-9]{2,4}$` (for example a token such as `F1X` followed by a description on the same line). Lines that contain `Gesamtpreis Fahrzeug netto` or `Kaufpreis` stop that page. Header fragments `Vor Übergabe an Kunden`, `Seite`, `Albert Ziegler GmbH`, and `Bestellung von` are skipped.

- `daimler_to_pdf.py` reads `daimler.pdf`, pages at index 1 through 5 (PDF pages 2–6), and writes `daimler_Daimler_Bestellunterlagen.xlsx`.
- `darius_daimler.py` reads `FG Prüfung Am Ettersberg.pdf`, pages at index 1 through 19 (PDF pages 2–20), and writes `FG Prüfung Am Ettersberg_DaimLER_FGPruefung.xlsx`. The `DaimLER` spelling is what the script uses.

`daimler_check_v2.py` is the comparison that matches those columns. It picks the newest `.xlsx` whose name contains `Daimler_Bestellunterlagen`, and the newest whose name contains `Daimler_FGPruefung`, `Daimler_FGPrüfung`, or `Daimler_FGPrufung` (skip `~$`). It resolves a code column named `Code` or `VCode` and a description column named `Description`, `Beschreibung`, or `Name`. It does not apply `OK` / `Entfall` rules. Status values are `MATCHED`, `ONLY_IN_FG`, and `ONLY_IN_BESTELLUNTERLAGEN`. Output: `Vergleich_<fg-stem>_vs_<bestell-stem>.xlsx` with sheets `Summary`, `Only_in_FG`, `Only_in_Bestell`, `Matched`, and `Details`.

`daimler_check.py` is a different, fixed-name comparison. It opens exactly `FG Prüfung Am Ettersberg_DaimLER_FGPruefung.xlsx` and `daimler_Daimler_Bestellunterlagen.xlsx`, then reads FG columns `Bemerkung von AZG`, `VCode`, and `Name`, and a `Code` column on both files. `OK` or `hinzufügen` must exist on the order side (`PASS` or `Missing in Daimler`). `Entfall` must not exist (`PASS` or `Entfall but exists`). Anything else is `SKIP`. Sheets: `Only_in_FG`, `Only_in_Daimler`, `Matched`, `Detailed_Comparison`. Output file: `FG_vs_Daimler_Vergleich.xlsx`. The extractors in this repository do not write `Bemerkung von AZG`, `VCode`, or `Name`, so this script does not match their Excel layout unless those columns are added by hand.

### Repository layout

- `daimler_to_pdf.py` — order PDF to Excel, pages 2–6.
- `darius_daimler.py` — FG PDF to Excel, pages 2–20.
- `daimler_check_v2.py` — latest matching workbooks, set comparison.
- `daimler_check.py` — fixed file names and remark rules; column layout differs from the extractors.
- Four prompt `.txt` files — not executed.

### Requirements

- Python 3 with `pdfplumber`, `pandas`, and `openpyxl`.
- The PDF names above must be exact, including spaces, and the files must sit in the current directory.
- Close the output workbook before running again. These scripts have no alternate output flag.

### Quick start

```bat
python -m pip install pdfplumber pandas openpyxl
python daimler_to_pdf.py
python darius_daimler.py
python daimler_check_v2.py
```

Use `py` if `python` is not on `PATH`. Read `Summary`, then `Only_in_FG` and `Only_in_Bestell`. Run `daimler_check.py` only when the FG workbook actually has `Bemerkung von AZG`, `VCode`, and `Name`.

### Notes

- A matched code is not a commercial or technical release. The v2 script ignores remarks such as `OK`, `Entfall`, and `hinzufügen`.
- Only the stated page ranges are read. Codes outside those pages are omitted. Duplicate codes in one PDF collapse to the first description in v2.
- Page text comes from pdfplumber `extract_text`. Scans without a text layer produce empty tables.
- Do not commit PDFs or workbooks that contain order, price, or customer data.
- This repository has no `LICENSE` file.

<a id="readme-de"></a>

## Deutsch

### Überblick

Dieses Repository ist ein kleines internes Werkzeug für Daimler-Bestellunterlagen und eine FG-Prüfung-PDF. Die Python-Dateien verwenden feste Eingabenamen und keine Kommandozeilenargumente. Vor dieser Datei gab es kein `README.md`. Eine `requirements.txt` und eine `LICENSE`-Datei fehlen.

Die `.txt`-Dateien (`FG_Bestellunterlagen_完整提示词.txt`, `提示词.txt`, `提示词2.txt`, `提示词3.txt`) sind Prompt-Notizen. Sie sind keine Laufprogramme, und ihr Text ist nicht die Programmschnittstelle.

### Funktionsumfang

Die Extraktoren schreiben zwei Spalten, `Code` und `Description`. Das Codemuster ist `^[A-Z][A-Z0-9]{2,4}$` (zum Beispiel ein Token wie `F1X` und die Beschreibung in derselben Zeile). Zeilen mit `Gesamtpreis Fahrzeug netto` oder `Kaufpreis` beenden diese Seite. Kopftexte `Vor Übergabe an Kunden`, `Seite`, `Albert Ziegler GmbH` und `Bestellung von` werden übersprungen.

- `daimler_to_pdf.py` liest `daimler.pdf`, Seiten mit Index 1 bis 5 (PDF-Seiten 2–6), und schreibt `daimler_Daimler_Bestellunterlagen.xlsx`.
- `darius_daimler.py` liest `FG Prüfung Am Ettersberg.pdf`, Seiten mit Index 1 bis 19 (PDF-Seiten 2–20), und schreibt `FG Prüfung Am Ettersberg_DaimLER_FGPruefung.xlsx`. Die Schreibweise `DaimLER` stammt aus dem Skript.

`daimler_check_v2.py` ist der Vergleich, der zu diesen Spalten passt. Es nimmt die neueste `.xlsx`, deren Name `Daimler_Bestellunterlagen` enthält, und die neueste mit `Daimler_FGPruefung`, `Daimler_FGPrüfung` oder `Daimler_FGPrufung` (`~$` wird übersprungen). Die Codespalte heißt `Code` oder `VCode`, die Beschreibung `Description`, `Beschreibung` oder `Name`. Regeln `OK` / `Entfall` werden nicht angewendet. Status: `MATCHED`, `ONLY_IN_FG`, `ONLY_IN_BESTELLUNTERLAGEN`. Ausgabe: `Vergleich_<FG-Stamm>_vs_<Bestell-Stamm>.xlsx` mit `Summary`, `Only_in_FG`, `Only_in_Bestell`, `Matched` und `Details`.

`daimler_check.py` ist ein anderer Vergleich mit festen Dateinamen. Es öffnet genau `FG Prüfung Am Ettersberg_DaimLER_FGPruefung.xlsx` und `daimler_Daimler_Bestellunterlagen.xlsx` und liest auf der FG-Seite `Bemerkung von AZG`, `VCode` und `Name` sowie auf beiden Dateien `Code`. `OK` oder `hinzufügen` muss auf der Bestellseite stehen (`PASS` oder `Missing in Daimler`). `Entfall` darf dort nicht stehen (`PASS` oder `Entfall but exists`). Alles andere ist `SKIP`. Blätter: `Only_in_FG`, `Only_in_Daimler`, `Matched`, `Detailed_Comparison`. Ausgabedatei: `FG_vs_Daimler_Vergleich.xlsx`. Die Extraktoren in diesem Repository schreiben `Bemerkung von AZG`, `VCode` und `Name` nicht. Das Skript passt daher nicht zu ihrem Excel-Aufbau, solange diese Spalten nicht von Hand ergänzt werden.

### Verzeichnisstruktur

- `daimler_to_pdf.py` — Bestell-PDF nach Excel, Seiten 2–6.
- `darius_daimler.py` — FG-PDF nach Excel, Seiten 2–20.
- `daimler_check_v2.py` — neueste passende Mappen, Mengenvergleich.
- `daimler_check.py` — feste Dateinamen und Bemerkungsregeln; Spaltenlayout weicht von den Extraktoren ab.
- Vier Prompt-`.txt`-Dateien — werden nicht ausgeführt.

### Voraussetzungen

- Python 3 mit `pdfplumber`, `pandas` und `openpyxl`.
- Die PDF-Namen müssen exakt stimmen, einschließlich Leerzeichen, und die Dateien müssen im aktuellen Verzeichnis liegen.
- Die Ausgabe-Arbeitsmappe vor einem erneuten Lauf schließen. Es gibt keinen Schalter für einen anderen Ausgabepfad.

### Schnellstart

```bat
python -m pip install pdfplumber pandas openpyxl
python daimler_to_pdf.py
python darius_daimler.py
python daimler_check_v2.py
```

`py` verwenden, wenn `python` nicht im `PATH` liegt. Zuerst `Summary`, dann `Only_in_FG` und `Only_in_Bestell` lesen. `daimler_check.py` nur starten, wenn die FG-Mappe tatsächlich `Bemerkung von AZG`, `VCode` und `Name` enthält.

### Hinweise

- Ein übereinstimmender Code ist keine kaufmännische oder technische Freigabe. Das Skript v2 ignoriert Bemerkungen wie `OK`, `Entfall` und `hinzufügen`.
- Gelesen werden nur die genannten Seitenbereiche. Codes außerhalb fehlen. Doppelte Codes in einer PDF fallen in v2 auf die erste Beschreibung zusammen.
- Seitentext kommt von pdfplumber `extract_text`. Scans ohne Textebene erzeugen leere Tabellen.
- PDFs oder Arbeitsmappen mit Bestell-, Preis- oder Kundendaten nicht committen.
- Eine `LICENSE`-Datei ist nicht vorhanden.

<a id="readme-zh"></a>

## 中文

### 概述

本仓库是小型内部工具，处理 Daimler 订购资料与 FG 检查 PDF。Python 文件使用写死的输入文件名，没有命令行参数。在本文件之前没有 `README.md`。没有 `requirements.txt`，也没有 `LICENSE` 文件。

`.txt` 文件（`FG_Bestellunterlagen_完整提示词.txt`、`提示词.txt`、`提示词2.txt`、`提示词3.txt`）是提示词笔记。它们不是可运行程序，其正文也不是程序接口。

### 功能

提取脚本写出两列：`Code` 与 `Description`。码的模式为 `^[A-Z][A-Z0-9]{2,4}$`（例如同一行上的 `F1X` 及后面的描述）。含 `Gesamtpreis Fahrzeug netto` 或 `Kaufpreis` 的行会结束该页。页眉片段 `Vor Übergabe an Kunden`、`Seite`、`Albert Ziegler GmbH`、`Bestellung von` 会被跳过。

- `daimler_to_pdf.py` 读取 `daimler.pdf` 的索引第 1 至第 5 页（PDF 第 2–6 页），写出 `daimler_Daimler_Bestellunterlagen.xlsx`。
- `darius_daimler.py` 读取 `FG Prüfung Am Ettersberg.pdf` 的索引第 1 至第 19 页（PDF 第 2–20 页），写出 `FG Prüfung Am Ettersberg_DaimLER_FGPruefung.xlsx`。`DaimLER` 这一写法来自脚本本身。

`daimler_check_v2.py` 是与这些列匹配的比较程序。它选取文件名含 `Daimler_Bestellunterlagen` 的最新 `.xlsx`，以及文件名含 `Daimler_FGPruefung`、`Daimler_FGPrüfung` 或 `Daimler_FGPrufung` 的最新 `.xlsx`（跳过 `~$`）。码列名为 `Code` 或 `VCode`，描述列为 `Description`、`Beschreibung` 或 `Name`。不应用 `OK` / `Entfall` 规则。状态为 `MATCHED`、`ONLY_IN_FG`、`ONLY_IN_BESTELLUNTERLAGEN`。输出：`Vergleich_<FG 主名>_vs_<订购资料主名>.xlsx`，工作表 `Summary`、`Only_in_FG`、`Only_in_Bestell`、`Matched`、`Details`。

`daimler_check.py` 是另一套固定文件名的比较。它只打开 `FG Prüfung Am Ettersberg_DaimLER_FGPruefung.xlsx` 和 `daimler_Daimler_Bestellunterlagen.xlsx`，并读取 FG 侧的 `Bemerkung von AZG`、`VCode`、`Name`，以及两侧的 `Code`。`OK` 或 `hinzufügen` 必须出现在订购资料侧（`PASS` 或 `Missing in Daimler`）。`Entfall` 不得出现（`PASS` 或 `Entfall but exists`）。其他为 `SKIP`。工作表：`Only_in_FG`、`Only_in_Daimler`、`Matched`、`Detailed_Comparison`。输出文件：`FG_vs_Daimler_Vergleich.xlsx`。本仓库的提取脚本并不写出 `Bemerkung von AZG`、`VCode` 或 `Name`，因此除非手工补上这些列，该脚本与提取结果的表格结构不一致。

### 目录结构

- `daimler_to_pdf.py` — 订购 PDF 转 Excel，第 2–6 页。
- `darius_daimler.py` — FG PDF 转 Excel，第 2–20 页。
- `daimler_check_v2.py` — 选取最新匹配工作簿，做集合比较。
- `daimler_check.py` — 固定文件名和备注规则；列结构与提取脚本不同。
- 四个提示词 `.txt` — 不会被执行。

### 运行环境

- Python 3，以及 `pdfplumber`、`pandas`、`openpyxl`。
- PDF 文件名必须完全一致（含空格），并且位于当前目录。
- 再次运行前关闭输出工作簿。这些脚本没有更换输出路径的参数。

### 快速开始

```bat
python -m pip install pdfplumber pandas openpyxl
python daimler_to_pdf.py
python darius_daimler.py
python daimler_check_v2.py
```

若 `python` 不在 `PATH` 中，改用 `py`。先看 `Summary`，再看 `Only_in_FG` 和 `Only_in_Bestell`。只有当 FG 工作簿确实含有 `Bemerkung von AZG`、`VCode` 和 `Name` 时，才运行 `daimler_check.py`。

### 说明

- 码一致并不等于商务或技术放行。v2 忽略 `OK`、`Entfall`、`hinzufügen` 等备注。
- 只读取上述页码范围，范围外的码会被漏掉。同一 PDF 中的重复码在 v2 中只保留第一次出现的描述。
- 页面文字来自 pdfplumber 的 `extract_text`。没有文本层的扫描件会得到空表。
- 不要提交含订单、价格或客户数据的 PDF 或工作簿。
- 本仓库没有 `LICENSE` 文件。
