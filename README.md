# 📊 Compilador PIC

Motor de limpieza, validación y alertas inteligentes para bases de datos PIC (Plan de Intervenciones Colectivas).

## ✨ Características

- **Limpieza automática de nombres**: Normalización, eliminación de acentos, corrección de mayúsculas
- **Detección de género por diccionario**: Cruza nombres contra una base de +1,100 nombres y apellidos colombianos
- **Separación de nombres pegados**: Algoritmo Word Break para nombres como `JUANPABLOVEGAFLOREZ` → `JUAN PABLO VEGA FLOREZ`
- **Reordenamiento inteligente**: Detecta cuando los apellidos están antes que los nombres y los reordena automáticamente
- **Validación de documentos**: Limpieza de cédulas (CC, CE, TI, PPT, NUIP, RC, NES) con conversión a formato numérico
- **Validación cruzada**: Edad vs Fecha de Nacimiento, Ciclo Vital vs Edad, Género vs Condiciones Especiales
- **Alertas con colores**: Sistema de alertas CRÍTICAS y LEVES con formato condicional en Excel
- **Aprendizaje progresivo**: Aprende nombres nuevos y correcciones humanas entre compilaciones

## 🎨 Sistema de Alertas por Color

| Color | Significado |
|-------|------------|
| 🟠 Naranja | Sin género determinado — requiere revisión manual |
| 🔴 Rojo claro | Conflicto entre género del archivo y diccionario |
| 🟣 Morado | Nombre posiblemente invertido (apellido primero) |
| 🟡 Amarillo | Alerta leve: edad/ciclo vital/fecha inconsistente |
| 🔴 Rojo fuerte | Alerta crítica: género vs condición especial |

## 📋 Requisitos

- Python 3.10+
- Dependencias:

```bash
pip install pandas openpyxl python-calamine
```

## 🚀 Uso

### Ejecución directa
```bash
python compilador_pic.py
```

Se abre una interfaz gráfica donde puedes:
1. Seleccionar un archivo Excel PIC (`.xlsx`, `.xls`, `.xlsm`)
2. Hacer clic en **Compilar Base PIC** para procesarlo
3. Opcionalmente **Re-compilar** para aprender correcciones humanas
4. Abrir la carpeta de resultados

### Generar ejecutable (.exe)
```bash
pip install pyinstaller
pyinstaller CompiladorPIC.spec
```

## 📁 Estructura del Proyecto

```
├── compilador_pic.py          # Motor principal + interfaz gráfica
├── diccionario_base.json      # Base de nombres y apellidos (~1,150 entradas)
├── CompiladorPIC.spec          # Configuración de PyInstaller
├── .gitignore
└── README.md
```

## 📖 Archivos Generados (por corrida)

- `{nombre}_LIMPIA.xlsx` — Excel limpio con datos procesados, análisis y alertas
- `diccionario_aprendidos.xlsx` — Nombres nuevos aprendidos durante el procesamiento

## 🔧 Diccionario Base

El archivo `diccionario_base.json` contiene la base de conocimiento. Cada entrada tiene:

```json
{
    "nombre": "CAMILA",
    "genero": "FEMENINO",
    "es_apellido": false
}
```

**Reglas del diccionario:**
- Si `genero = "N/A"` → `es_apellido = true` (siempre)
- Si `genero = "MASCULINO"` o `"FEMENINO"` → `es_apellido = false` (siempre)

## 📝 Licencia

Uso interno.
