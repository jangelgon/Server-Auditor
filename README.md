# 🖥️ Auditor y Comparador de Servidores Redfish (1 a 5)

![Licencia](https://img.shields.io/badge/Licencia-MIT-blue.svg)
![Plataforma](https://img.shields.io/badge/Plataforma-Windows%20%7C%20PowerShell%205.1%2B-0078D6.svg)
![API](https://img.shields.io/badge/API-Redfish%20v1-success.svg)
![Fabricantes](https://img.shields.io/badge/BMC-Dell%20iDRAC%20%7C%20HPE%20iLO%20%7C%20Lenovo%20XClarity-orange.svg)

Herramienta gráfica en **PowerShell + Windows Forms** para auditar la configuración de hardware, firmware y sensores de salud de un único servidor o comparar de **2 a 5 servidores** lado a lado mediante la API estándar **Redfish (HTTPS)**.

Compatible de forma nativa con **Dell (iDRAC 9)**, **HPE (iLO 4/5/6)** y **Lenovo (XClarity / XCC)**.

---

## ✨ Características principales

* **Modo dinámico (1 a 5 servidores):** Selecciona si deseas auditar un solo equipo o comparar hasta 5 servidores simultáneamente desde una única ventana.
* **Prueba rápida de conexión:** Botón **Probar conexión** en cada fila para verificar conectividad HTTPS, credenciales, modelo y Service Tag antes de extraer toda la configuración.
* **Detección automática de fabricante:** Identifica si el BMC corresponde a Dell, HPE o Lenovo y adapta las rutas Redfish (`/Systems`, `/Managers`, `/Storage`, `/Chassis`).
* **Credenciales flexibles:** Permite usar un usuario y contraseña comunes para todos los nodos o introducir credenciales individuales por cada servidor.
* **Informes interactivos en HTML, Excel (.xlsx) y CSV:**
  * **Informe HTML:** Tarjetas de resumen (modelo, Service Tag, firmware BMC y BIOS) y tabla filtrable en tiempo real por subsistema (`Sistema`, `BMC`, `BIOS`, `NIC`, `RAID`, `Sensores`) o diferencias.
  * **Libro de Excel nativo (`.xlsx`):** Generado sin necesidad de tener Excel instalado, organizado en **7 pestañas separadas** (`Resumen_Total`, `Sistema`, `BMC`, `BIOS`, `NIC`, `RAID` y `Sensores`), con autofiltros activos y resaltado automático en amarillo para los parámetros con diferencias.
  * **Archivo CSV:** Exportación plana delimitada por punto y coma (`;`) compatible con scripts o importación rápida.
* **Historial local:** Guarda las últimas 20 direcciones IP o DNS consultadas en `historial_bmc.json` para agilizar futuras auditorías.

---

## 📋 Requisitos

* **Sistema operativo:** Windows 10 / Windows 11 o Windows Server 2016 o superior.
* **PowerShell:** Versión 5.1 o superior (incluido por defecto en Windows, sin módulos externos requeridos).
* **Conectividad:** Acceso HTTPS (puerto 443) desde el equipo de administración hacia las interfaces BMC (iDRAC, iLO o XCC) y un usuario con permisos de lectura.

---

## 🚀 Uso rápido

1. Descarga o clona este repositorio en una carpeta local o compartida:
   ```bash
   git clone https://github.com/jangelgon1/Auditor-Servidores-Redfish.git
   ```
2. Haz doble clic sobre **`Iniciar-Auditor-Servidor.bat`** (ejecuta la interfaz ocultando la consola de PowerShell y soporta rutas de red UNC).
3. Elige el número de servidores (`1` a `5`), introduce sus direcciones IP/DNS, alias y credenciales, y pulsa **Probar conexión** o **Auditar / Comparar**.
4. Al finalizar, el informe **HTML** se abrirá automáticamente en tu navegador y se guardarán las copias en **HTML**, **XLSX** y **CSV** en la misma carpeta del script.

---

## 📁 Estructura del proyecto

* `Auditar-Servidor-GUI.ps1` — Script principal con la lógica Redfish, interfaz Windows Forms, prueba de conexión, lectura de sensores y generador de informes HTML, XLSX y CSV.
* `Iniciar-Auditor-Servidor.bat` — Lanzador directo para ejecutar la aplicación con doble clic sin ventana de consola.
* `README.md` — Documentación principal del repositorio.
* `LICENSE` — Licencia MIT del proyecto.
* `.gitignore` — Evita subir informes generados (`.html`, `.xlsx`, `.csv`) o el historial local de IPs al repositorio.
