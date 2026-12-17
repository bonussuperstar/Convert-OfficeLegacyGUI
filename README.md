# Convert-OfficeLegacyGUI

![PowerShell](https://img.shields.io/badge/PowerShell-5.1%2B-5391FE?logo=powershell&logoColor=white)
![Platform](https://img.shields.io/badge/Platform-Windows-0078D6?logo=windows&logoColor=white)
![UI](https://img.shields.io/badge/GUI-WinForms-2B579A)
![License](https://img.shields.io/badge/License-MIT-green)

Eina gràfica portable en PowerShell (WinForms) per convertir fitxers antics de Microsoft Office (**`.doc`** i **`.xls`**) als formats moderns (**`.docx`** i **`.xlsx`**) amb suport per a *Drag & Drop*, arrossegament directe sobre l'executable amb autotancament, inspecció real de format (*magic bytes*), rescat binari en PowerShell pur per a fitxers **Excel 5.0/95 (BIFF5)** bloquejats per polítiques d'Office i compatibilitat amb entorns corporatius restringits.

---

## Característiques principals

### Interfície dual: Mode fàcil i Mode avançat
* **Mode fàcil (obertura per defecte):**
  * Zona d'arrossegament (*Drag & Drop* o clic per seleccionar fitxers) que inicia la conversió a l'instant i desa cada `.docx` / `.xlsx` a la **mateixa carpeta** del fitxer original.
  * Utilitza el motor automàtic en cascada i mostra l'estat per colors (verd en completar sense errors, daurat si s'han omès fitxers existents i vermell amb el motiu directe quan hi ha cap error).
  * Accés ràpid per **Aturar**, **Obrir carpeta** i commutar al **Mode avançat**.
* **Mode avançat:**
  * Gestió de cua amb detecció automàtica del format real del fitxer i de la marca *Mark of the Web* (`[MotW]`).
  * Selecció de fitxers o carpetes (amb opció d'incloure subcarpetes i drecera `Supr` / `Ctrl+A`).
  * Destí a la mateixa carpeta de cada original o en una **carpeta en comú**.
  * Selector manual de motor, control de sobreescriptura, desbloqueig segur de `Zone.Identifier` i registre opcional d'errors.

### Execució per paràmetres i arrossegament sobre l'executable
* Admet fitxers `.doc`/`.xls` o carpetes passats per línia d'ordres o arrossegats directament sobre la icona de `Convert-OfficeLegacyGUI.exe`.
* Inicia automàticament la conversió en Mode fàcil i **tanca la finestra en acabar** si tots els elements s'han processat sense errors ni cancel·lacions.
* Si es produeix qualsevol error, es prem **Aturar** o no es troba cap fitxer vàlid, la finestra **roman oberta** per revisar-ne el motiu.
* En versió compilada (`.exe`), llegeix els arguments crus del sistema operatiu per preservar rutes amb comes, parèntesis o apòstrofs.

### Confirmació de sobreescriptura
* Si el fitxer `.docx` o `.xlsx` de destí ja existeix, mostra un diàleg amb el nom, carpeta, data de modificació i mida del fitxer existent per demanar confirmació (**Sí** / **No**).
* En lots amb més d'un fitxer pendent, habilita automàticament les opcions **Sí a tot**, **No a tot** i **Aturar**.
* Al Mode avançat es pot activar la casella *«Sobreescriure automàticament si ja existeixen (sense preguntar)»* per ometre el diàleg.

### Motor híbrid en cascada (4 nivells)
En mode **Automàtic**, l'aplicació tria la ruta més fiable segons la signatura binària real de cada fitxer:

1. **Office CLI (`wordconv.exe` / `excelcnv.exe`):** prioritari per a fitxers binaris `OLE2` estàndard (Word/Excel 97–2003); conversió ràpida sense instanciar la interfície d'Office.
2. **Microsoft Office COM (`Word.Application` / `Excel.Application`):** gestiona fitxers falsos (HTML, XML, RTF, CSV/text reanomenat a `.doc`/`.xls`) i actua com a *fallback* si la CLI falla.
3. **LibreOffice Headless (`soffice.exe`):** si està instal·lat, actua com a *fallback* amb un perfil temporal aïllat (`-env:UserInstallation`) i filtres específics per a HTML/CSV.
4. **Rescat binari OLE2 + BIFF5 en PowerShell pur:** si un `.xls` d'**Excel 5.0 / 95** (*stream* `Book`) és bloquejat per la directiva *File Block* / GPO d'Office i no hi ha LibreOffice disponible, l'eina llegeix directament el contenidor binari OLE2 en memòria (sense drivers OLE DB ni `Workbooks.Open`) i reconstrueix un `.xlsx` nou preservant:
   * Tots els fulls, valors de cel·les i resultats calculats de fórmules.
   * Formats de data, hora, moneda i número traduïts a la configuració regional real d'Excel (`Application.International` + `NumberFormatLocal`).
   * Tipografies (nom, mida, negreta, cursiva, subratllat, ratllat i color), alineacions, ajust de text, colors de fons, vores i amplades de columna.
   * Detecció de fitxers BIFF5 protegits amb contrasenya (`FILEPASS`).

### Inspecció real de fitxers (*Magic Bytes*) i seguretat
* Identifica abans de convertir si un `.doc`/`.xls` és realment: `OLE2`, `Antic: Excel 5/95 (BIFF5)`, `Antic: BIFF2-4` / `Word 1-2`, `Fals: OOXML/ZIP`, `Fals: HTML`, `Fals: XML`, `Fals: RTF`, `Fals: Text/CSV`, `Fals: PDF` o `Buit (0 B)`.
* **Respecte als originals:** treballa sempre sobre una còpia dins una carpeta temporal curta (`%TEMP%\oc_xxxx\`) per evitar errors de longitud de ruta i no modifica mai els fitxers d'origen (tampoc en desbloquejar `Zone.Identifier`).
* **Disseny per a entorns protegits:**
  * **Zero accés a `%APPDATA%`:** la configuració (`Convert-OfficeLegacyGUI.config.json`) i els logs d'errors es desen únicament a la carpeta local de l'script/executable (si la carpeta és de només lectura, s'ignora silenciosament).
  * **Sense compilació dinàmica en arrencar:** no fa servir blocs C# (`Add-Type` / `csc.exe`), evitant alertes en entorns amb AppLocker, EDR o Accés controlat a carpetes.

### Registre local d'errors opcional
* Al Mode avançat es pot activar *«Generar log local si hi ha errors»*.
* Només si es produeix algun error durant el lot, es genera `Convert-OfficeLegacyGUI_errors_yyyyMMdd_HHmmss.log` al costat de l'executable amb la traça completa: versió del sistema, eines detectades, longituds de ruta, mida, format real, verificació real del desbloqueig `[MotW]`, codis de sortida CLI, `HRESULT` de COM i intents de *fallback* / rescat BIFF5.

---

## Requisits

* **Windows 10 / 11** amb **Windows PowerShell 5.1** en mode `-STA`.
* Almenys un motor disponible al sistema:
  * **Microsoft Office** (Word / Excel instal·lats; utilitza `wordconv.exe`, `excelcnv.exe` i COM, i també serveix per escriure el `.xlsx` en el rescat BIFF5), i/o
  * **LibreOffice** (`soffice.exe`).

---

## Ús

### Execució directa com a script (`.ps1`)

```powershell
# Obre la interfície gràfica en Mode fàcil
powershell.exe -NoProfile -ExecutionPolicy Bypass -STA -File .\Convert-OfficeLegacyGUI.ps1

# Converteix fitxers o carpetes directament i es tanca en acabar sense errors
powershell.exe -NoProfile -ExecutionPolicy Bypass -STA -File .\Convert-OfficeLegacyGUI.ps1 "C:\ruta\informe.xls" "C:\ruta\carpeta"

```

> **Important:** conserva sempre `Convert-OfficeLegacyGUI.ps1` desat en codificació **UTF-8 amb BOM** perquè Windows PowerShell 5.1 interpreti correctament els accents i caràcters catalans.

### Compilació a executable autònom (`.exe`) amb `ps2exe`

```powershell
Invoke-PS2EXE -InputFile .\Convert-OfficeLegacyGUI.ps1 `
              -OutputFile .\dist\Convert-OfficeLegacyGUI.exe `
              -noConsole -STA

```

### Integració opcional amb el menú contextual *Envia a* (`shell:sendto`)

1. Prem `Win + R`, escriu `shell:sendto` i prem `Intro`.
2. Crea una drecera a `Convert-OfficeLegacyGUI.exe` dins d'aquesta carpeta.
3. A partir d'aleshores podràs fer clic dret sobre qualsevol fitxer `.doc`/`.xls` o carpeta → **Envia a** → **Convert-OfficeLegacyGUI** per convertir-lo automàticament sense deixar la finestra oberta si no hi ha errors.

---

## Fitxers generats a la carpeta local

| Fitxer | Quan es crea | Descripció |
| --- | --- | --- |
| `Convert-OfficeLegacyGUI.config.json` | En convertir o tancar des del Mode avançat | Desa preferències (destí, sobreescriptura, subcarpetes, desbloqueig MotW, log d'errors i motor). |
| `Convert-OfficeLegacyGUI_errors_YYYYMMDD_HHMMSS.log` | Només si l'opció de log està marcada i hi ha errors | Informe detallat per diagnosticar fitxers bloquejats, malmesos o no convertits. |

---

## Limitacions conegudes

* Els fitxers protegits amb **contrasenya** o xifratge IRM no es poden convertir automàticament i queden marcats amb error.
* En el **rescat binari BIFF5 (Excel 5.0/95)** es recuperen les dades, estils, formats locals i els **valors calculats** de les fórmules, però no les expressions de fórmula vives ni gràfics/macros incrustats.
* Si s'executa en una carpeta protegida de només lectura, l'eina funciona normalment en memòria però no podrà escriure el JSON de configuració ni el log local d'errors.

---

## Llicència

Distribuït sota llicència **MIT**. Consulta el fitxer [`LICENSE`](https://www.google.com/search?q=LICENSE) per a més informació.

```