# EFI Nexus 360° — Portal & Centro de Comando Analítico

Suite interactiva para la consulta de rutas de formación, ecosistema de software, comparador de cargos, simulación de cohortes Gantt y radar de brechas, conectada a **Google Drive** y **GitHub / GitHub Pages**.

## Archivos principales
- `index.html` / `EFI_Portal_Interactivo.html`: Portal web interactivo autocontenido (7 estudios + Copiloto local + conector Drive & GitHub).
- `efi_compact.json`: Base de datos consolidada (`cargos`, `software`, `rutas`, `brechas`, `kanban`).
- `EFI_Drive_AppsScript_Conector.gs`: Script para publicar el conector en Google Apps Script sobre la carpeta Drive [`1BcJzV5kgv5Pt9w12_s78-BJOtRvQm-t5`](https://drive.google.com/drive/folders/1BcJzV5kgv5Pt9w12_s78-BJOtRvQm-t5?usp=sharing).
- `EFI_Centro_Comando_Analitico.xlsm`: Libro Excel analítico (Simulador Gantt, Matriz de Calor Software, Comparador Gemelo Digital y Radar de Brechas).
- `EFI_Planificador_Rutas_Formacion.xlsm`: Planificador maestro de rutas de formación.
- `_vba_cmd_src/`: Módulos VBA y UserForms del Centro de Comando.
- `PASO_A_PASO_DRIVE.txt`: Guía paso a paso para operar desde Google Drive y GitHub.
