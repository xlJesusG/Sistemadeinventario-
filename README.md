# Sistemadeinventario-

# Sistema de Inventario y Control de Materiales

Aplicación web de inventario mensual, verificación mediante checklist, consulta con visor de imágenes y exportación, control de retiros y devoluciones con seguimiento de préstamos, respaldos JSON y sincronización automática hacia Google Drive y correo corporativo mediante Google Apps Script.

---

## Fases de Acceso y Códigos

El sistema funciona con **3 fases de acceso** configurables desde **Configuración**:

| Fase | Código | Permisos y Alcance |
| :--- | :--- | :--- |
| **Fase Principal** | *(Sin código o código no reconocido)* | Operativa base: registro de ítems, categorías y ubicaciones, checklist mensual, consulta, exportación, respaldo JSON y registro de retiros/devoluciones/préstamos. **Edición** y **borrado de historiales** deshabilitados. |
| **Fase Supervisor** | `Super123` | Habilita la **Edición** de ítems en el mes actual o meses futuros (datos, fecha y reemplazo/eliminación de foto `CODIGO.jpg`). **No** permite borrar historiales de retiros o devoluciones. |
| **Fase Administrador** | `admin321` | Acceso completo: habilita la **Edición** de ítems y además habilita el botón de **borrar historiales** en *Retiros* y *Devoluciones*. |

### Persistencia de Sesión
* En **Configuración**, puedes ingresar `Super123` o `admin321` y marcar **Mantener sesión**.
* Si **Mantener sesión** está activa, la fase se conserva al cerrar o abrir la pestaña o el navegador hasta que cierres sesión o desmarques la opción.
* Si **Mantener sesión** está desmarcada, al volver a abrir la aplicación se regresa a la **Fase Principal**.

---

## Estructura de Archivos del Proyecto

* `index.html`: Interfaz completa de usuario, estilos visuales, modales y estructura de vistas.
* `app.js`: Lógica del lado del cliente (opcional si ya usas la versión todo-en-uno de `index.html`; requerido si separas el JavaScript en archivo externo enlazado con `<script src="./app.js"></script>`).
* `Código.gs`: Backend en Google Apps Script que gestiona carpetas en Google Drive, guarda fotos `CODIGO.jpg`, crea/actualiza la hoja mensual y envía el aviso al correo corporativo.
* `README.md`: Documentación operativa y guía de despliegue.

---

## Despliegue en GitHub y GitHub Pages

1. Crea un repositorio en **GitHub** (público o privado según tu plan).
2. Sube `index.html` (y `app.js` junto con `README.md` si mantienes los archivos separados) a la rama principal (`main` o `master`).
3. Ve a **Settings** → **Pages** en el repositorio.
4. En **Build and deployment**, selecciona **Deploy from a branch**, elige tu rama principal y la carpeta `/(root)`, y guarda.
5. Espera a que GitHub publique la URL de **GitHub Pages** (`https://<usuario>.github.io/<repositorio>/`) y ábrela en el navegador o dispositivo móvil.

---

## Despliegue en Google Apps Script

1. Abre [Google Apps Script](https://script.google.com/) e inicia un proyecto nuevo.
2. Pega el contenido de `Código.gs` en el editor y guarda el proyecto.
3. Ajusta las constantes superiores en `Código.gs`:
   * `ROOT_FOLDER_NAME`: nombre de la carpeta principal en Google Drive.
   * `IMAGES_SUBFOLDER_NAME`: nombre de la subcarpeta de imágenes (`Imágenes`).
   * `CORPORATE_EMAIL`: correo corporativo que recibirá las notificaciones.
4. Haz clic en **Implementar** → **Nueva implementación**.
5. Selecciona el tipo **Aplicación web**.
6. Configura:
   * **Ejecutar como:** `Yo`
   * **Quién tiene acceso:** `Cualquier persona`
7. Haz clic en **Implementar**, autoriza los permisos de Google Drive, Hojas de Cálculo y Correo cuando lo solicite, y copia la **URL de la aplicación web** (termina en `/exec`).
8. En tu aplicación de inventario, ve a **Configuración**, pega la URL `/exec` en **Enlace de Google Apps Script (/exec)** y guarda.

---

## Flujo Operativo y Jerarquía en Google Drive

* **Códigos únicos permanentes:** cada ítem recibe un código de 6 dígitos (`PREFIJO_CATEGORIA + PREFIJO_UBICACIÓN + 000001`) que se mantiene al pasar a nuevos meses.
* **Mes actual y futuros:** al abrir la app en un mes nuevo, se generan automáticamente los ítems base del mes actual sin marcar como verificados. La vista **Edición** permite modificar ítems del mes actual o futuros.
* **Retiros y Devoluciones:** los movimientos *Con retorno* pasan a **Materiales prestados** hasta completar su devolución; los movimientos *Sin retorno / Consumible* quedan registrados en el historial de retiros sin quedar pendientes de devolución.
* **Organización en Drive:** el script busca o crea `Carpeta Principal` → `Año` → `Mes`, guarda el reporte/hoja mensual en la carpeta del mes, almacena las fotos como `CODIGO.jpg` en la subcarpeta `Imágenes` y envía el correo con los enlaces correspondientes.
