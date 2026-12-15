# Guía para Usar tu Propio Google Drive y Correo

Esta guía explica cómo configurar el sistema de inventario para que los archivos, carpetas, fotos (`CODIGO.jpg`) y notificaciones por correo se guarden en **tu propio Google Drive** y lleguen a **tu propio correo**, usando el mismo archivo `Código.gs`.

---

## Por qué Necesitas tu Propio Enlace `/exec`

El enlace `/exec` de Google Apps Script se ejecuta con los permisos de la cuenta de Google que publicó la implementación. Si usas el enlace de otra persona, las carpetas y el reporte mensual se crearán en el Drive de esa persona y no en el tuyo.

---

## Paso 1: Pegar y Ajustar `Código.gs` en tu Cuenta de Google

1. Inicia sesión en tu cuenta de Google y abre [Google Apps Script](https://script.google.com/).
2. Crea un proyecto nuevo y borra cualquier código de ejemplo que aparezca en el editor.
3. Pega el contenido completo de `Código.gs` (es el mismo script del sistema, sin cambios en la lógica principal).
4. Revisa las constantes al inicio del archivo y ajusta:
   * `CORPORATE_EMAIL`: escribe el correo electrónico donde deseas recibir el aviso del reporte mensual.
   * `ROOT_FOLDER_NAME`: define el nombre de tu carpeta principal en Google Drive (por ejemplo, `"Inventario Corporativo"` o el nombre de tu área/empresa).
5. Guarda el proyecto (**Ctrl + S** o el ícono de guardar).

---

## Paso 2: Desplegar como Aplicación Web y Copiar el Enlace `/exec`

1. En la esquina superior derecha del editor de Apps Script, haz clic en **Implementar** → **Nueva implementación**.
2. Haz clic en el ícono de engranaje junto a **Seleccionar tipo** y elige **Aplicación web**.
3. Configura los campos de despliegue:
   * **Descripción:** opcional (por ejemplo, `Inventario v1`).
   * **Ejecutar como:** **Yo** *(tu cuenta de Google)*.
   * **Quién tiene acceso:** **Cualquier persona** *(necesario para que el formulario/app envíe los datos sin bloqueos)*.
4. Haz clic en **Implementar**.
5. Si Google muestra un aviso de verificación de permisos, autoriza el acceso a tu Google Drive, Hojas de Cálculo y envío de correo.
6. Copia la **URL de la aplicación web** generada (debe terminar en `/exec`).

---

## Paso 3: Poner el Enlace `/exec` en Configuración de la App

1. Abre la aplicación web de inventario en tu navegador o teléfono.
2. Entra en **6. Configuración**.
3. Pega tu enlace terminado en `/exec` dentro del campo **Enlace de Google Apps Script (/exec)**.
4. Pulsa **Guardar Enlaces**.

---

## Paso 4: Probar y Verificar en tu Google Drive

1. Asegúrate de tener al menos un ítem registrado en el mes actual.
2. En **6. Configuración**, pulsa **Enviar Mes a Script**.
3. Revisa tu **Google Drive**: deberás ver creada o continuada la ruta `Carpeta Principal` → `Año` → `Mes`, con el archivo del reporte mensual dentro de la carpeta del mes y las fotos `CODIGO.jpg` dentro de la subcarpeta `Imágenes`.
4. Revisa la bandeja de entrada (o spam) de la dirección configurada en `CORPORATE_EMAIL` para confirmar la llegada del aviso.

---

## Códigos de Acceso de Referencia

* **Fase Principal (por defecto):** operativa base (registro, catálogos, checklist, consulta, exportación y retiros/devoluciones/préstamos).
* **Fase Supervisor:** `Super123` (habilita edición de ítems del mes actual o futuros).
* **Fase Administrador:** `admin321` (habilita edición de ítems y borrado de registros en historiales).
