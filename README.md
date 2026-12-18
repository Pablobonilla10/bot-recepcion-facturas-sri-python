# Bot Corporativo de Recepción y Organización de Facturas Electrónicas (SRI)

![Estado](https://img.shields.io/badge/Estado-Completado-0D9488?style=flat-square)
![Lenguaje](https://img.shields.io/badge/Python-3.8%2B%20%7C%20CustomTkinter-1E3A5F?style=flat-square)
![Integraciones](https://img.shields.io/badge/Integraciones-Microsoft%20Graph%20(OAuth2)%20%7C%20IMAP%20%7C%20Excel-0284C7?style=flat-square)
![Plataforma](https://img.shields.io/badge/Entorno-Windows%20%7C%20CLI%20%7C%20GUI%20%7C%20Task%20Scheduler-334155?style=flat-square)

> **Nota sobre propiedad intelectual y seguridad:** Este repositorio documenta la arquitectura técnica (*Case Study*) y la evidencia visual de una herramienta corporativa de automatización en Python. Por confidencialidad y protección de propiedad intelectual, el código fuente, los archivos de configuración XML, las credenciales, los tokens OAuth y los documentos tributarios se mantienen en entorno privado.

---

## 1. Resumen Ejecutivo

Aplicación de escritorio, herramienta CLI y proceso programado en **Python** diseñada para automatizar la recepción, validación, clasificación y registro de **facturas electrónicas emitidas bajo el estándar del SRI (Ecuador)** a través de múltiples buzones corporativos.

* **Estado:** Completado.
* **Problema resuelto:** Sustituir la revisión manual de correos, descarga de adjuntos XML/PDF, extracción de datos fiscales y números de orden de compra, verificación de duplicados y archivo manual por proveedor en un flujo automatizado, trazable y multi-entorno.
* **Alcance técnico:** Arquitectura modular orientada a servicios en **Python**, doble punto de entrada (**CLI `main.py`** + **GUI de escritorio `gui_main.py`** en CustomTkinter), conectores **IMAP** y **Microsoft Graph / OAuth2**, *parsing* de XML SRI (incluyendo nodos `CDATA` y *envelopes* autorizados), consolidación en **Excel maestro**, aislamiento por entornos (**Desarrollo, QA y Producción**) y automatización desatendida con el **Programador de tareas de Windows**.

---

## 2. Arquitectura del Sistema

```mermaid
flowchart LR
    subgraph ENTRY["Modos de Ejecución"]
        GUI["Interfaz de Escritorio (gui_main.py)<br/>CustomTkinter · 4 Módulos + Hilos"]
        CLI["Consola CLI (main.py)<br/>Selección de Entorno + Resumen"]
        SCH["Windows Task Scheduler<br/>(schtasks · VBScript / Batch)"]
    end

    subgraph CFG["Configuración Multi-Entorno"]
        XMLCFG["config_loader/<br/>Parsers XML (Rutas y Credenciales)<br/>Dev · QA · Producción"]
    end

    subgraph CORE["Núcleo de Negocio (core/)"]
        PROC["invoice_processor.py<br/>Orquestación, Validaciones,<br/>Archivo y Contadores"]
        MOD["models/<br/>Factura · Proveedor · Resultado · Estados"]
        PROC <--> MOD
    end

    subgraph SVC["Capa de Servicios (services/)"]
        MAIL["mail_service.py<br/>+ mail_connectors.py"]
        OAUTH["oauth_server.py<br/>Callback HTTP Localhost"]
        XML["xml_service.py<br/>Parseo y Validación SRI"]
        XLS["excel_service.py<br/>Excel Maestro + Duplicados"]
        TASK["task_scheduler_service.py<br/>Metadatos JSON + schtasks"]
        LOG["log_parser_service.py<br/>Histórico y Reportes"]
    end

    subgraph EXT["Buzones y Almacenamiento"]
        IMAP["Servidores IMAP<br/>(Gmail / Otros · SSL)"]
        M365["Outlook / Microsoft 365<br/>(Microsoft Graph · OAuth2)"]
        FS[("Sistema de Archivos<br/>Carpetas por Proveedor<br/>XML / PDF / Adjuntos / Logs")]
        MASTER[("Excel Maestro (.xlsx)<br/>Registro y Control")]
    end

    GUI --> PROC
    CLI --> PROC
    SCH --> CLI
    XMLCFG --> PROC
    PROC --> MAIL
    PROC --> XML
    PROC --> XLS
    MAIL <--> OAUTH
    MAIL <--> IMAP
    MAIL <--> M365
    PROC --> FS
    XLS <--> MASTER
    GUI --> TASK
    GUI --> LOG
    LOG --> FS
```

### Organización Modular del Proyecto
* **Puntos de entrada:** `main.py` (ejecución CLI con validación de entorno y resumen de métricas) y `gui_main.py` (aplicación de escritorio en CustomTkinter con cuatro secciones: configuración, ejecución manual, tareas programadas y reportes).
* **Núcleo y dominio:** `core/invoice_processor.py` coordina todo el ciclo de vida de cada factura apoyado en `models/` (`Factura`, `Proveedor`, resultado del procesamiento y estados de validación).
* **Servicios desacoplados (`services/`):** Gestión de buzones y adjuntos (`mail_service.py`), conectores IMAP y Microsoft Graph/OAuth (`mail_connectors.py`), servidor HTTP local temporal para autorización OAuth (`oauth_server.py`), validación y parseo XML SRI (`xml_service.py`), mantenimiento del Excel maestro y deduplicación (`excel_service.py`), administración del Programador de tareas (`task_scheduler_service.py`) y lectura de históricos (`log_parser_service.py`).
* **Configuración (`config_loader/`) e interfaz (`gui/`):** Parsers de configuración XML con separación entre rutas operativas y credenciales por entorno (Desarrollo, QA y Producción), y vistas gráficas con ejecución en segundo plano y consola de eventos en tiempo real.

---

## 3. Stack Tecnológico

| Capa | Tecnologías y Paquetes Principales |
| :--- | :--- |
| **Lenguaje y Entorno** | **Python** `3.8+` · Sistema operativo **Windows** (CLI, escritorio y ejecución desatendida) |
| **Interfaz Gráfica (GUI)** | `CustomTkinter 5.2.1` (hilos independientes para ejecución manual sin bloquear la interfaz) |
| **Datos y Hojas de Cálculo** | `pandas 2.1.4` · `openpyxl 3.1.2` · `python-dateutil 2.8.2` |
| **Conectividad de Correo y Auth** | `O365 2.0.27` · `MSAL 1.24.0` (Microsoft Graph / OAuth2 delegado) · `imaplib` y `email` (biblioteca estándar Python) |
| **Procesamiento XML** | `xml.etree.ElementTree` (soporte de XML directo, bloques `CDATA` y *envelopes* autorizados del SRI) |
| **Automatización en Windows** | **Windows Task Scheduler** (`schtasks`) · Scripts **Batch** y **VBScript** para ejecución oculta en segundo plano |
| **Formatos y Persistencia** | `XML`, `PDF`, `XLSX`, `CSV`, `JSON` y adjuntos binarios sobre sistema de archivos y **Excel maestro** (sin requerir motor de base de datos) |

---

## 4. Flujo Operativo Paso a Paso

1. **Inicio y validación de entorno:** Ejecución desde GUI, CLI o tarea programada con selección explícita de entorno (**Desarrollo, QA o Producción**), validación estructural de archivos XML de configuración y creación automática de directorios (temporales, destino, respaldos y logs).
2. **Conexión multi-buzón:** Establece enlace con cada buzón configurado —ya sea mediante **IMAP/SSL** (autenticación por aplicación) o **Microsoft 365 / Outlook** (OAuth2 delegado vía Microsoft Graph con *callback* temporal en `localhost` y caché local del token)— consultando correos no leídos hasta el límite configurado por buzón.
3. **Descarga segura e inspección:** Recupera el contenido MIME usando **`BODY.PEEK`** (sin marcar prematuramente como leído), almacena adjuntos en área temporal y filtra correos que contengan exactamente un archivo XML.
4. **Parseo fiscal y extracción de orden de compra:** Valida el XML SRI (incluyendo documentos encapsulados en `CDATA` o *envelopes* autorizados) y extrae número de factura, **RUC**, razón social del emisor, fecha de emisión, importe total y moneda; además identifica el número de **orden de compra (OC)** desde campos adicionales o patrones configurables en un archivo Excel.
5. **Control de integridad y duplicidad:** Verifica la presencia conjunta de XML y PDF, y comprueba unicidad contra el Excel maestro mediante la clave compuesta **`RUC + número de factura`**.
6. **Clasificación, archivo y registro:** Organiza XML, PDF y adjuntos adicionales en carpetas por proveedor (evitando sobrescrituras mediante sufijos numéricos), añade la fila al **Excel maestro**, marca los correos procesados o duplicados como leídos, limpia el directorio temporal (en CLI) y consolida contadores por estado y buzón en logs y reportes gráficos.

---

## 5. Integraciones y Confiabilidad Operativa

* **Aislamiento multi-entorno y administración visual:** Separación estricta de rutas, parámetros de lote, reintentos, *timeouts* y credenciales entre Desarrollo, QA y Producción, editables desde la GUI sin tocar el código fuente.
* **Resiliencia en lectura de correos:** Reintentos configurables y *timeouts* en conexiones IMAP, manejo aislado de errores por correo y por buzón (si un buzón falla, el procesamiento continúa con los demás) y uso de `BODY.PEEK` para no perder trazabilidad de pendientes.
* **Integridad documental y anti-duplicados:** Deduplicación estricta por `RUC + número de factura`, protección contra colisión de nombres mediante sufijos numéricos y preservación de adjuntos complementarios dentro del mismo expediente del proveedor.
* **Ejecución desatendida y observabilidad:** Creación, actualización y eliminación de tareas programadas en Windows (metadatos persistidos en JSON) con ejecución oculta vía VBScript, generación de logs con marca de tiempo, ejecución manual en hilo independiente con opción de detención controlada y visor histórico integrado en la interfaz gráfica.
* **Autenticación OAuth2 controlada:** Flujo interactivo mediante navegador local con servidor de *callback* temporal sujeto a *timeout* y persistencia local del token para ejecuciones posteriores sin reautenticación manual repetida.

---

## 6. Evidencia Visual

| Configuración general (entorno y rutas) | Parámetros de conexión y buzones |
| :---: | :---: |
| ![Configuración general del bot](./media/1.png) | ![Parámetros de conexión y buzones de correo](./media/2.png) |
| **Ejecución manual y registro de eventos** | **Programación de tareas (Windows)** |
| ![Ejecución manual y registro de eventos](./media/3.png) | ![Programación de tareas automáticas](./media/4.png) |

**Reportes y ejecuciones automáticas**
<p align="center">
  <img src="./media/5.png" width="600" alt="Vista de reportes y ejecuciones automáticas" />
</p>