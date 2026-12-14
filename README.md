# Convert-OfficeLegacyGUI

![PowerShell](https://img.shields.io/badge/PowerShell-5.1%2B-5391FE?logo=powershell&logoColor=white)
![Platform](https://img.shields.io/badge/Platform-Windows-0078D6?logo=windows&logoColor=white)
![ps2exe](https://img.shields.io/badge/ps2exe-Compatible-2EA043)
![Generated with Gemini](https://img.shields.io/badge/Code%20%26%20Docs-Gemini-8E75B2?logo=googlegemini&logoColor=white)

Utilitat gràfica d'escriptori per a Windows escrita en **PowerShell + Windows Forms** (sense dependències externes) per convertir per lots fitxers heretats **`.doc`** i **`.xls`** als formats moderns **`.docx`** i **`.xlsx`**.

Dissenyada per resistir escenaris reals d'entorns corporatius: rutes llargues o de xarxa UNC, fitxers procedents d'Internet marcats amb *Mark of the Web*, «falsos» `.xls`/`.doc` exportats per ERPs i bloquejos per directives *File Block* d'Office.

---

## Característiques principals

* **Interfície nativa High-DPI:** activació *Per-Monitor DPI Awareness v2* (`SetProcessDpiAwarenessContext(-4)`), escalat net de fonts i reajustament dinàmic de columnes i desplegables.
* **Drag & Drop complet:** admet arrossegar fitxers individuals i carpetes senceres (amb cerca recursiva opcional) i descarta automàticament fitxers temporals d'Office (`~$*`).
* **Destí flexible:** desa cada fitxer convertit a la **mateixa carpeta que l'original** o en una **carpeta en comú** (amb creació automàtica si no existeix) i control de sobreescriptura.
* **Motor híbrid en cascada (3 nivells):** combina `wordconv.exe` / `excelcnv.exe`, Microsoft Office COM i LibreOffice *headless*, escollint automàticament la millor via segons el format real del fitxer.
* **Espai de treball temporal curt (`%TEMP%\oc_xxxx\w\`):** evita el límit de 218 caràcters d'Excel, caigudes en recursos SMB/UNC i conflictes de bloqueig sobre fitxers en xarxa.
* **Detecció de *magic bytes*:** inspecciona els primers 512 bytes de cada fitxer abans de convertir-lo per identificar binaris OLE2 reals, formats antics o falsos `.doc`/`.xls` (HTML, XML, RTF, CSV/text, OOXML, PDF).
* **Gestió segura de *Mark of the Web* (`Zone.Identifier`):** indica amb `[MotW]` els fitxers marcats i permet eliminar el flux alternatiu **només a la còpia temporal**, mantenint intacte el fitxer original.
* **Compatible amb `ps2exe`:** preparat per compilar-se en un executable `.exe` autònom sense finestra de consola (`-noConsole -STA -DPIAware`).

---

## Arquitectura i flux de conversió

Cada fitxer de la cua passa per una seqüència aïllada per evitar bloquejos silenciosos i processos zombi:

1. **Inspecció prèvia:** en afegir fitxers, l'script llegeix els primers 512 bytes per determinar el format real i comprova el flux NTFS `Zone.Identifier`.
2. **Aïllament en carpeta temporal curta:** el fitxer es copia a `%TEMP%\oc_<id>\w\in.<ext_real>` (sense atribut `ReadOnly`). Si l'opció està marcada, s'elimina `Zone.Identifier` només d'aquesta còpia.
3. **Execució del motor (Mode Automàtic):**

```text
Fitxer .doc / .xls (copiat a %TEMP%\oc_xxxx\w\in.<ext>)
   │
   ├── Format OLE2 real ──► [1] Office CLI (wordconv.exe / excelcnv.exe) [timeout 90s]
   │                              │ (si falla o no existeix)
   │                              ▼
   └── Fals .doc/.xls /    [2] Microsoft Office COM (instància oculta reutilitzada)
       BIFF2-4 / Word 1-2         │ (si falla per File Block / error, excepte contrasenya)
                                  ▼
                           [3] LibreOffice Headless (perfil aïllat, filtres Calc) [timeout 120s]
                                  │
                                  ▼
                     Validació capçalera ZIP/OOXML (PK 03 04)
                                  │
                                  ▼
                     Còpia al destí final (suport rutes llargues \\?\)
```

4. **Validació i neteja:** abans de copiar `out.docx`/`out.xlsx` al destí final, verifica que el fitxer tingui una capçalera OOXML/ZIP vàlida (`50 4B 03 04`). En finalitzar o aturar el lot, tanca ordenadament les instàncies COM (`Quit` + `FinalReleaseComObject` + `[GC]::Collect()`) i elimina la carpeta temporal.

### Motors disponibles al selector

| Mode | Comportament |
| :--- | :--- |
| **Automàtic (CLI OLE2 → Office COM → LibreOffice)** | Prioritza `wordconv.exe`/`excelcnv.exe` per a OLE2 reals; utilitza Office COM per a falsos `.doc`/`.xls` o com a primer *fallback*, i LibreOffice com a rescat final. |
| **Només Office CLI (`wordconv` / `excelcnv`)** | Executa exclusivament els convertidors CLI d'Office amb *timeout* de 90 s. |
| **Només Microsoft Office (COM)** | Reutilitza una sola instància oculta de Word/Excel (`AutomationSecurity = 3`, sense macros ni alertes). |
| **Només LibreOffice (Headless)** | Llança `soffice.exe --headless` amb un perfil temporal independent per no interferir amb sessions obertes de LibreOffice. |

---

## Detecció de formats per *Magic Bytes*

| Format detectat | Signatura / Criteri | Extensió temporal | Tractament |
| :--- | :--- | :--- | :--- |
| **OLE2** | `D0 CF 11 E0 A1 B1 1A E1` | `.doc` / `.xls` | Prioritat Office CLI → COM → LibreOffice |
| **Antic: BIFF2-4 / Word 1-2** | Capçaleres BIFF2-4 o Word 1.x/2.x | `.xls` / `.doc` | Office COM → *Fallback* LibreOffice |
| **Fals: HTML** | `<!doctype html`, `<html`, `<table`, etc. | `.htm` | Office COM → LibreOffice (`HTML (StarCalc)` per a `.xls`) |
| **Fals: XML** | `<?xml`, `<Workbook`, `<w:wordDocument` | `.xml` | Office COM → LibreOffice |
| **Fals: RTF** | `{\rtf` | `.rtf` | Office COM → LibreOffice |
| **Fals: Text/CSV** | Text pla / UTF-8 / UTF-16 | `.csv` / `.txt` | Office COM → LibreOffice (`Text - txt - csv (StarCalc)`) |
| **Fals: OOXML/ZIP** | `50 4B 03 04` / `50 4B 05 06` | `.docx` / `.xlsx` | Reprocessat via Office COM → LibreOffice |
| **Fals: PDF** | `%PDF-` | `.pdf` | Rebutjat amb error informatiu (no convertible) |
| **Buit (0 B)** | Longitud 0 bytes | — | Rebutjat amb error informatiu |

---

## Requisits

* **Sistema operatiu:** Windows 10 o Windows 11.
* **PowerShell:** Windows PowerShell 5.1 (executat en mode **`-STA`**).
* **Almenys un motor instal·lat:**
  * **Microsoft Office** (Office 2010–2024 / Microsoft 365; l'script detecta automàticament `wordconv.exe` i `excelcnv.exe` al registre i a les rutes estàndard d'instal·lació), i/o
  * **LibreOffice** (`soffice.exe` a `Program Files`, `Program Files (x86)` o al `PATH`).

---

## Ús i execució

> **Important:** desa sempre `Convert-OfficeLegacyGUI.ps1` en format **UTF-8 amb BOM** perquè Windows PowerShell 5.1 interpreti correctament els accents i caràcters especials de la interfície.

### Execució directa com a script

```powershell
powershell.exe -NoProfile -ExecutionPolicy Bypass -STA -File .\Convert-OfficeLegacyGUI.ps1
```

### Dreceres de teclat a la llista

* **`Supr` (`Delete`):** treu de la cua els fitxers seleccionats.
* **`Ctrl + A`:** selecciona tots els fitxers de la cua.

---

## Compilació a executable amb `ps2exe`

```powershell
Invoke-PS2EXE `
    -InputFile .\Convert-OfficeLegacyGUI.ps1 `
    -OutputFile .\Convert-OfficeLegacyGUI.exe `
    -noConsole `
    -STA `
    -DPIAware
```

* **`-STA`:** obligatori per habilitar *Drag & Drop* de Windows Forms i les crides COM d'Office.
* **`-noConsole`:** oculta la finestra de consola de PowerShell.
* **`-DPIAware`:** declara l'executable com a conscient de DPI al manifest de Windows, reforçant la crida nativa `SetProcessDpiAwarenessContext`.

---

## Configuració persistent

Les preferències es desen automàticament en iniciar la conversió o tancar la finestra a:

```text
%APPDATA%\Convert-OfficeLegacyGUI\Convert-OfficeLegacyGUI.config.json
```

Si l'entorn no permet escriure a `%APPDATA%`, l'script fa *fallback* automàtic a la carpeta de l'script/executable. Si existeix un fitxer JSON d'una versió anterior al costat de l'executable, en migra els valors automàticament.

```json
{
  "OutputMode": "SameFolder",
  "CommonFolder": "",
  "Overwrite": false,
  "IncludeSubfolders": true,
  "UnblockMotW": false,
  "Engine": "Auto"
}
```

| Clau | Valors admesos | Descripció |
| :--- | :--- | :--- |
| `OutputMode` | `SameFolder` \| `CommonFolder` | Desa al costat de cada original o en una carpeta única. |
| `CommonFolder` | Ruta de carpeta | Carpeta destí quan `OutputMode` és `CommonFolder`. |
| `Overwrite` | `true` \| `false` | Sobreescriu o omet els `.docx`/`.xlsx` ja existents. |
| `IncludeSubfolders` | `true` \| `false` | Cerca recursivament quan s'afegeixen o arrosseguen carpetes. |
| `UnblockMotW` | `true` \| `false` | Elimina `Zone.Identifier` només de la còpia temporal. |
| `Engine` | `Auto` \| `OfficeCLI` \| `Office` \| `LibreOffice` | Motor de conversió seleccionat. |

---

## Consideracions i limitacions conegudes

* **Fitxers protegits amb contrasenya:** l'script passa una contrasenya fictícia (`__nopwd__`) a Office COM per evitar diàlegs ocults; aquests fitxers es marquen com a error sense aturar la resta del lot.
* **Macros VBA:** en convertir un `.xls` amb macros a `.xlsx`, el codi VBA s'elimina silenciosament (el format `.xlsx` no admet macros).
* **Mode de compatibilitat amb `wordconv.exe`:** els `.docx` generats per `wordconv.exe` poden conservar el *Mode de compatibilitat* d'Office; si necessites una actualització completa d'esquema XML, selecciona el motor **Només Microsoft Office (COM)**.
* **Etiquetes de confidencialitat obligatòries (Microsoft Purview / IRM):** en entorns corporatius que forcen una finestra d'etiquetatge en desar fitxers nous, el mode COM pot requerir interacció o bloquejar-se; en aquests casos convé usar **Office CLI** o **LibreOffice**.
* **Alertes d'EDR amb `excelcnv.exe`:** alguns sistemes EDR vigilen l'execució d'`excelcnv.exe` perquè apareix a catàlegs LOLBAS; l'script només l'invoca sobre rutes locals curtes dins `%TEMP%`, però pots canviar el motor a **Office COM** si la directiva del teu entorn el restringeix.
