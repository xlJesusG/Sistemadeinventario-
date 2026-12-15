# Código.gs — Script de Google Apps Script para Instalación

Guarda este archivo en tu repositorio para tener siempre a mano el script completo de **Google Apps Script** (`Código.gs`) y copiarlo cuando necesites instalarlo en otra cuenta o proyecto.

---

## Cómo Instalarlo Rápidamente

1. Abre [Google Apps Script](https://script.google.com/) con la cuenta de Google donde se guardarán las carpetas y se enviará el correo.
2. Crea un proyecto nuevo y borra el contenido inicial del editor.
3. Copia el bloque `Código.gs` de abajo y pégalo en el editor.
4. Ajusta `ROOT_FOLDER_NAME` y `CORPORATE_EMAIL` al inicio del código.
5. Guarda (**Ctrl + S**) y ve a **Implementar** → **Nueva implementación** → **Aplicación web**.
6. Configura **Ejecutar como: Yo** y **Quién tiene acceso: Cualquier persona**, despliega y copia la URL terminada en `/exec`.
7. Pega esa URL en **6. Configuración → Enlace de Google Apps Script (/exec)** de la aplicación web.

---

## Código del Script (`Código.gs`)

```javascript
/* ============================================================================
   CONFIGURACIÓN DEL SCRIPT (EDITA ESTOS VALORES ANTES DE DESPLEGAR)
   ============================================================================ */
const ROOT_FOLDER_NAME = "Inventario Corporativo";
const IMAGES_SUBFOLDER_NAME = "Imágenes";
const CORPORATE_EMAIL = "correo.corporativo@empresa.com"; // Cambia a tu correo destino

/* ============================================================================
   PUNTO DE ENTRADA HTTP (POST DESDE index.html / app.js)
   ============================================================================ */
function doPost(e) {
  try {
    if (!e || !e.postData || !e.postData.contents) {
      return jsonResponse({ ok: false, error: "Sin datos POST recibidos." });
    }

    const payload = JSON.parse(e.postData.contents);
    const result = processInventoryPayload(payload);
    return jsonResponse(result);
  } catch (err) {
    return jsonResponse({ ok: false, error: String(err && err.message ? err.message : err) });
  }
}

function doGet() {
  return ContentService
    .createTextOutput(JSON.stringify({ ok: true, status: "Script de Inventario activo" }))
    .setMimeType(ContentService.MimeType.JSON);
}

function jsonResponse(obj) {
  return ContentService
    .createTextOutput(JSON.stringify(obj))
    .setMimeType(ContentService.MimeType.JSON);
}

/* ============================================================================
   PROCESAMIENTO PRINCIPAL Y JERARQUÍA EN GOOGLE DRIVE
   Carpeta Principal -> Carpeta Año -> Carpeta Mes
     ├── Reporte / Excel mensual (en la carpeta del mes)
     └── Subcarpeta Imágenes (CODIGO.jpg)
   ============================================================================ */
function processInventoryPayload(payload) {
  const companyName = String(payload.companyName || "").trim();
  const period = String(payload.period || "").trim(); // Ej: "2026-12"
  const now = new Date();

  const yearFolderName = String(
    payload.yearFolder ||
    (period && period.includes("-") ? period.split("-")[0] : now.getFullYear())
  ).trim();

  const monthFolderName = String(
    payload.monthFolder ||
    (period && period.includes("-") ? getSpanishMonthName(period.split("-")[1]) : getSpanishMonthName(now.getMonth() + 1))
  ).trim();

  const items = Array.isArray(payload.items) ? payload.items : [];
  const withdrawals = Array.isArray(payload.withdrawals) ? payload.withdrawals : [];
  const returnsList = Array.isArray(payload.returns) ? payload.returns : [];
  const loans = Array.isArray(payload.loans) ? payload.loans : [];

  // 1. Carpeta Principal (si existe continúa, si no la crea)
  const rootFolder = getOrCreateFolder(null, ROOT_FOLDER_NAME);

  // 2. Carpeta del Año (si existe continúa, si no la crea)
  const yearFolder = getOrCreateFolder(rootFolder, yearFolderName);

  // 3. Carpeta del Mes (si existe continúa, si no la crea)
  const monthFolder = getOrCreateFolder(yearFolder, monthFolderName);

  // 4. Subcarpeta Imágenes dentro de la carpeta del mes (si existe continúa, si no la crea)
  const imagesFolder = getOrCreateFolder(monthFolder, IMAGES_SUBFOLDER_NAME);

  // 5. Subir fotos CODIGO.jpg a la carpeta Imágenes
  let uploadedPhotos = 0;
  items.forEach(function (it) {
    const code = sanitizeCodeName(it.code || "ITEM");
    const photoData = String(it.photoData || "").trim();
    if (photoData && photoData.indexOf("base64,") !== -1) {
      const fileName = code + ".jpg";
      upsertBase64Image(imagesFolder, fileName, photoData);
      uploadedPhotos++;
    }
  });

  // 6. Crear o actualizar archivo de reporte/hoja en la propia carpeta del mes
  const spreadsheetInfo = upsertMonthlySpreadsheetInFolder(monthFolder, {
    companyName: companyName,
    yearFolderName: yearFolderName,
    monthFolderName: monthFolderName,
    period: period || (yearFolderName + "-" + monthFolderName),
    items: items,
    withdrawals: withdrawals,
    returnsList: returnsList,
    loans: loans
  });

  // 7. Enviar correo corporativo
  sendCorporateNotification({
    companyName: companyName,
    rootFolderName: ROOT_FOLDER_NAME,
    yearFolderName: yearFolderName,
    monthFolderName: monthFolderName,
    monthFolderUrl: monthFolder.getUrl(),
    imagesFolderUrl: imagesFolder.getUrl(),
    spreadsheetUrl: spreadsheetInfo.url,
    spreadsheetName: spreadsheetInfo.name,
    itemsCount: items.length,
    uploadedPhotos: uploadedPhotos,
    withdrawalsCount: withdrawals.length,
    returnsCount: returnsList.length,
    loansCount: loans.length
  });

  return {
    ok: true,
    rootFolder: rootFolder.getName(),
    yearFolder: yearFolder.getName(),
    monthFolder: monthFolder.getName(),
    imagesFolder: imagesFolder.getName(),
    spreadsheetName: spreadsheetInfo.name,
    spreadsheetUrl: spreadsheetInfo.url,
    uploadedPhotos: uploadedPhotos
  };
}

/* ============================================================================
   FUNCIONES AUXILIARES DE CARPETAS, IMÁGENES Y HOJA MENSUAL
   ============================================================================ */
function getOrCreateFolder(parentFolder, folderName) {
  const cleanName = String(folderName || "").trim();
  const iter = parentFolder
    ? parentFolder.getFoldersByName(cleanName)
    : DriveApp.getFoldersByName(cleanName);

  if (iter.hasNext()) {
    return iter.next();
  }
  return parentFolder
    ? parentFolder.createFolder(cleanName)
    : DriveApp.createFolder(cleanName);
}

function upsertBase64Image(folder, fileName, base64Uri) {
  const parts = base64Uri.split("base64,");
  const base64Clean = parts[1] || "";
  const bytes = Utilities.base64Decode(base64Clean);
  const blob = Utilities.newBlob(bytes, "image/jpeg", fileName);

  const existing = folder.getFilesByName(fileName);
  while (existing.hasNext()) {
    const oldFile = existing.next();
    oldFile.setTrashed(true);
  }
  folder.createFile(blob);
}

function upsertMonthlySpreadsheetInFolder(monthFolder, data) {
  const safeCompany = sanitizeFileToken(data.companyName || "Inventario");
  const sheetFileName = "Reporte_" + safeCompany + "_" + data.monthFolderName + "_" + data.yearFolderName;

  let ss = null;
  const existingFiles = monthFolder.getFilesByName(sheetFileName);
  if (existingFiles.hasNext()) {
    const file = existingFiles.next();
    ss = SpreadsheetApp.openById(file.getId());
  } else {
    ss = SpreadsheetApp.create(sheetFileName);
    const createdFile = DriveApp.getFileById(ss.getId());
    createdFile.moveTo(monthFolder);
  }

  // Hoja 1: Inventario
  const invSheet = getOrCreateSheet(ss, "Inventario");
  invSheet.clearContents();
  const invHeaders = [
    "Empresa", "Periodo", "Código", "Funcionario", "Categoría",
    "Ubicación", "Nombre", "Cantidad", "Estado", "Fecha",
    "Verificado", "Imagen", "Observaciones"
  ];
  const invRows = data.items.map(function (it) {
    return [
      data.companyName || "",
      it.period || "",
      it.code || "",
      it.officer || "",
      it.category || "",
      it.location || "",
      it.name || "",
      Number(it.qty || 0),
      it.condition || "",
      it.date || "",
      it.checked ? "Sí" : "No",
      it.photoData ? (sanitizeCodeName(it.code) + ".jpg") : "",
      it.obs || ""
    ];
  });
  writeTable(invSheet, invHeaders, invRows);

  // Hoja 2: Retiros
  const retSheet = getOrCreateSheet(ss, "Retiros");
  retSheet.clearContents();
  const retHeaders = [
    "Fecha", "Periodo", "Nombre", "Apellido", "Cédula",
    "Tipo", "Código Ítem", "Ítem", "Cantidad", "Observación"
  ];
  const retRows = data.withdrawals.map(function (w) {
    return [
      w.date || "",
      w.period || "",
      w.firstName || "",
      w.lastName || "",
      w.cedula || "",
      w.returnMode === "con_retorno" ? "Con retorno" : "Sin retorno / Consumible",
      w.itemCode || "",
      w.itemName || "",
      Number(w.qty || 0),
      w.obs || ""
    ];
  });
  writeTable(retSheet, retHeaders, retRows);

  // Hoja 3: Devoluciones
  const devSheet = getOrCreateSheet(ss, "Devoluciones");
  devSheet.clearContents();
  const devHeaders = [
    "Fecha", "Periodo", "Nombre", "Apellido", "Cédula",
    "Código Ítem", "Ítem", "Cantidad Devuelta", "Observación"
  ];
  const devRows = data.returnsList.map(function (r) {
    return [
      r.date || "",
      r.period || "",
      r.firstName || "",
      r.lastName || "",
      r.cedula || "",
      r.itemCode || "",
      r.itemName || "",
      Number(r.qty || 0),
      r.obs || ""
    ];
  });
  writeTable(devSheet, devHeaders, devRows);

  // Hoja 4: Materiales Prestados
  const loanSheet = getOrCreateSheet(ss, "Prestados");
  loanSheet.clearContents();
  const loanHeaders = [
    "Fecha", "Periodo", "Nombre", "Apellido", "Cédula",
    "Código Ítem", "Ítem", "Cantidad Prestada", "Pendiente", "Observación"
  ];
  const loanRows = data.loans.map(function (l) {
    return [
      l.date || "",
      l.period || "",
      l.firstName || "",
      l.lastName || "",
      l.cedula || "",
      l.itemCode || "",
      l.itemName || "",
      Number(l.totalQty || 0),
      Number(l.pendingQty || 0),
      l.obs || ""
    ];
  });
  writeTable(loanSheet, loanHeaders, loanRows);

  return {
    name: ss.getName(),
    url: ss.getUrl()
  };
}

function getOrCreateSheet(ss, sheetName) {
  let sh = ss.getSheetByName(sheetName);
  if (!sh) {
    sh = ss.insertSheet(sheetName);
  }
  const defaultSheet = ss.getSheetByName("Sheet1") || ss.getSheetByName("Hoja 1");
  if (defaultSheet && ss.getSheets().length > 1 && defaultSheet.getName() !== sheetName) {
    ss.deleteSheet(defaultSheet);
  }
  return sh;
}

function writeTable(sheet, headers, rows) {
  const allRows = [headers].concat(rows);
  sheet.getRange(1, 1, allRows.length, headers.length).setValues(allRows);
  sheet.getRange(1, 1, 1, headers.length).setFontWeight("bold");
  sheet.setFrozenRows(1);
}

/* ============================================================================
   CORREO CORPORATIVO
   ============================================================================ */
function sendCorporateNotification(info) {
  if (!CORPORATE_EMAIL || CORPORATE_EMAIL.indexOf("@") === -1) return;

  const empresaTxt = info.companyName ? " (" + info.companyName + ")" : "";
  const subject = "Reporte Mensual de Inventario" + empresaTxt + " - " + info.monthFolderName + " " + info.yearFolderName;

  const body = [
    "Se ha procesado el reporte mensual de inventario en Google Drive.",
    "",
    "Empresa: " + (info.companyName || "No especificada"),
    "Ruta: " + info.rootFolderName + " / " + info.yearFolderName + " / " + info.monthFolderName,
    "Ítems enviados: " + info.itemsCount,
    "Imágenes guardadas (CODIGO.jpg): " + info.uploadedPhotos,
    "Retiros del mes: " + info.withdrawalsCount,
    "Devoluciones del mes: " + info.returnsCount,
    "Préstamos registrados: " + info.loansCount,
    "",
    "Archivo del mes: " + info.spreadsheetUrl,
    "Carpeta del mes: " + info.monthFolderUrl,
    "Carpeta Imágenes: " + info.imagesFolderUrl
  ].join("\n");

  MailApp.sendEmail(CORPORATE_EMAIL, subject, body);
}

/* ============================================================================
   UTILIDADES DE TEXTO Y MESES
   ============================================================================ */
function getSpanishMonthName(monthNumOrStr) {
  const names = [
    "Enero", "Febrero", "Marzo", "Abril", "Mayo", "Junio",
    "Julio", "Agosto", "Septiembre", "Octubre", "Noviembre", "Diciembre"
  ];
  const idx = parseInt(String(monthNumOrStr || "1"), 10) - 1;
  return names[idx] || "Mes";
}

function sanitizeCodeName(code) {
  return String(code || "ITEM").replace(/[^a-zA-Z0-9_-]/g, "").toUpperCase() || "ITEM";
}

function sanitizeFileToken(str) {
  return String(str || "Inventario")
    .normalize("NFD")
    .replace(/[\u0300-\u036f]/g, "")
    .replace(/[^a-zA-Z0-9_-]+/g, "_")
    .replace(/^_+|_+$/g, "") || "Inventario";
}
```