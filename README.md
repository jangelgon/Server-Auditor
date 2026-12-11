# 🖥️ Auditor y Comparador de Servidores Redfish (1 a 5)

Herramienta gráfica en **PowerShell + Windows Forms** para auditar la configuración de hardware y firmware de un único servidor o comparar de **2 a 5 servidores** lado a lado mediante la API estándar **Redfish (HTTPS)**.

Compatible de forma nativa con **Dell (iDRAC 9)**, **HPE (iLO 4/5/6)** y **Lenovo (XClarity / XCC)**.

---

## ✨ Características principales

* **Modo dinámico (1 a 5 servidores):** Selecciona si deseas auditar un solo equipo o comparar hasta 5 servidores simultáneamente desde una única ventana.
* **Detección automática de fabricante:** Identifica si el BMC corresponde a Dell, HPE o Lenovo y adapta las rutas Redfish (`/Systems`, `/Managers`, `/Storage`).
* **Credenciales flexibles:** Permite usar un usuario y contraseña comunes para todos los nodos o introducir credenciales individuales por cada servidor.
* **Informes interactivos en HTML y CSV:**
  * **Auditoría individual (1 servidor):** Tarjeta de resumen (modelo, Service Tag, firmware BMC y BIOS) y tabla filtrable por subsistema (`Sistema`, `BMC`, `BIOS`, `NIC`, `RAID`).
  * **Comparativa multi-servidor (2 a 5 servidores):** Añade el filtro **Solo Diferencias** para detectar discrepancias de configuración al instante y exportar el resultado a Excel/CSV.
* **Historial local:** Guarda las últimas 20 direcciones IP o DNS consultadas en `historial_bmc.json` para agilizar futuras auditorías.

---

## 📋 Requisitos

* **Sistema operativo:** Windows 10 / Windows 11 o Windows Server 2016 o superior.
* **PowerShell:** Versión 5.1 o superior (incluido por defecto en Windows).
* **Conectividad:** Acceso HTTPS (puerto 443) desde el equipo de administración hacia las interfaces BMC (iDRAC, iLO o XCC) y un usuario con permisos de lectura.

---

## 🚀 Uso rápido

1. Descarga o clona este repositorio en una carpeta local:
   ```bash
   git clone https://github.com
   ```
2. Haz doble clic sobre **`Iniciar-Auditor-Servidor.bat`** (ejecuta la interfaz ocultando la consola de PowerShell).
3. Elige el número de servidores (`1` a `5`), introduce sus direcciones IP/DNS, alias y credenciales, y pulsa **Auditar / Comparar**.
4. Al finalizar, el informe **HTML** se abrirá automáticamente en tu navegador y se guardará una copia junto al archivo **CSV** en la misma carpeta.

---

## 📁 Estructura del proyecto

* `Auditar-Servidor-GUI.ps1` — Script principal con la lógica Redfish, interfaz Windows Forms y generador de informes HTML/CSV.
* `Iniciar-Auditor-Servidor.bat` — Lanzador directo para ejecutar la aplicación con doble clic sin ventana de consola.
* `.gitignore` — Evita subir informes generados o el historial local de IPs al repositorio.
