# 🛡️ Auditor y Comparador de Servidores Redfish (GUI)

![Versión](https://img.shields.io/github/v/release/jangelgon1/Auditor-Servidores-Redfish?label=versi%C3%B3n&style=flat-square&color=purple)
![Última actualización](https://img.shields.io/github/last-commit/jangelgon1/Auditor-Servidores-Redfish?label=%C3%BAltima%20actualizaci%C3%B3n&style=flat-square&color=teal)
![Licencia](https://img.shields.io/github/license/jangelgon1/Auditor-Servidores-Redfish?label=licencia&style=flat-square&color=blue)
![Plataforma](https://img.shields.io/badge/plataforma-Windows%20%7C%20PowerShell%205.1%2B-0078D6?style=flat-square)
![Dependencias](https://img.shields.io/badge/dependencias-cero%20(nativo)-brightgreen?style=flat-square)
![Protocolo](https://img.shields.io/badge/API-Redfish%20v1-orange?style=flat-square)
![Exportación](https://img.shields.io/badge/exportaci%C3%B3n-XLSX%20%7C%20HTML%20%7C%20CSV-217346?style=flat-square)
![Tamaño](https://img.shields.io/github/repo-size/jangelgon1/Auditor-Servidores-Redfish?label=tama%C3%B1o&style=flat-square&color=lightgrey)

Herramienta gráfica (Windows Forms) escrita en **PowerShell nativo** para auditar el inventario de hardware, firmware y salud de servidores físicos a través de la API estándar **Redfish** (compatible con Dell iDRAC, HPE iLO, Lenovo XCC, Supermicro BMC, etc.) y comparar hasta **5 servidores simultáneamente**.

---

## 📸 Capturas de pantalla

### Interfaz principal y selector de carpeta de destino
![Interfaz principal con selector de carpeta](docs/screenshots/interfaz-principal.png)

### Vistas de resultados
| Exportación Excel (`.xlsx` multipestaña) | Informe HTML comparativo |
| :---: | :---: |
| ![Exportación Excel por subsistemas](docs/screenshots/resultado-excel.png) | ![Informe HTML con diferencias resaltadas](docs/screenshots/resultado-html.png) |

---

## ✨ Características principales

* **Auditoría individual o comparativa (1 a 5 servidores):**
  * Con **1 IP**: extrae una radiografía completa del servidor.
  * Con **2 a 5 IPs**: cruza todos los parámetros y marca automáticamente cada fila como `IGUAL` o `DIFERENTE`.
* **Exportación nativa a Excel (`.xlsx`) sin Microsoft Office:**
  * Genera un libro `.xlsx` real mediante `System.IO.Compression` con **7 pestañas separadas por subsistema**: `Resumen_Total`, `Sistema`, `BMC`, `BIOS`, `NIC`, `RAID` y `Sensores`.
  * Incluye encabezados con estilo, ancho de columnas ajustado, autofiltros activos y resaltado en amarillo para las filas `DIFERENTE`.
* **Informes complementarios automáticos:** Exporta simultáneamente un informe **HTML** visual y un archivo **CSV** delimitado por punto y coma (`;`).
* **Selector de carpeta de destino personalizada:** Permite elegir cualquier directorio de salida mediante el botón **Examinar...** (recordando la última ruta elegida entre sesiones) y abrir directamente la carpeta con el archivo Excel seleccionado al finalizar (**Abrir carpeta**).
* **Historial persistente local:** Guarda automáticamente las últimas IPs consultadas, el último usuario BMC y la carpeta de salida en `historial_bmc.json`.
* **Cero dependencias externas:** No requiere instalar módulos de PowerShell (`ImportExcel`, etc.) ni librerías de terceros.

---

## 📂 Estructura del repositorio

```text
├── Auditar-Servidor-GUI.ps1     # Script principal con interfaz gráfica y motor Redfish
├── Iniciar-Auditor-Servidor.bat # Lanzador directo con política ExecutionPolicy Bypass
├── README.md                    # Documentación del proyecto
├── LICENSE                      # Licencia MIT
├── .gitignore                   # Exclusión de informes locales (.xlsx, .html, .csv) e historial
└── docs/
    └── screenshots/             # Capturas de pantalla de la interfaz y los informes
```

---

## 🚀 Requisitos y uso rápido

### Requisitos
* **Windows 10 / 11** o **Windows Server 2016 / 2019 / 2022**.
* **PowerShell 5.1** o superior (incluido de serie en Windows).
* Conectividad HTTPS (puerto `443`) hacia las interfaces BMC/Redfish de los servidores.

### Ejecución
1. Descarga o clona este repositorio en tu equipo.
2. Haz doble clic sobre **`Iniciar-Auditor-Servidor.bat`** (o ejecuta `Auditar-Servidor-GUI.ps1` desde PowerShell).
3. Introduce de **1 a 5 direcciones IP** de las controladoras BMC.
4. Escribe el **usuario** y la **contraseña** con permisos de lectura en Redfish.
5. *(Opcional)* Pulsa **Examinar...** en el bloque *3. Carpeta de destino para los informes* si deseas guardar los resultados fuera de la carpeta del script.
6. Pulsa **Iniciar Auditoría / Comparativa** y, al terminar, haz clic en **Abrir carpeta** para acceder directamente a los archivos generados.

---

## 📊 Subsistemas auditados

| Pestaña / Subsistema | Datos recopilados |
| :--- | :--- |
| **`Resumen_Total`** | Vista consolidada de todas las métricas extraídas y estado de comparación. |
| **`Sistema`** | Fabricante, modelo, Service Tag / Nº de serie, SKU, hostname, estado de energía, salud global, versión BIOS, CPU y RAM total. |
| **`BMC`** | Tipo y modelo de controladora, versión de firmware BMC y estado de salud. |
| **`BIOS`** | Atributos clave de configuración (`BootMode`, `SysProfile`, virtualización, Hyper-Threading, SR-IOV, modo de memoria, Secure Boot). |
| **`NIC`** | Interfaces de red detectadas, dirección MAC, velocidad de enlace (Mbps) y estado físico del puerto. |
| **`RAID`** | Controladoras de almacenamiento, versión de firmware y recuento de discos físicos asociados. |
| **`Sensores`** | Temperaturas principales (°C), estado de ventiladores, consumo eléctrico actual (W) y estado de fuentes de alimentación (PSU). |

---

## 🔒 Seguridad y privacidad

* Las contraseñas introducidas en la interfaz **nunca se almacenan en disco** ni se guardan en `historial_bmc.json`.
* El archivo `.gitignore` está configurado para evitar subir por accidente informes locales (`.xlsx`, `.html`, `.csv`) o tu historial de direcciones IP internas al repositorio.

---

## 📄 Licencia

Este proyecto se distribuye bajo la licencia **MIT**. Consulta el archivo [LICENSE](LICENSE) para más información.
