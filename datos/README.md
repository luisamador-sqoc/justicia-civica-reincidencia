# Datos de entrada

Esta carpeta no se sube a GitHub: las bases contienen datos personales.

| Archivo | Lo usa |
|---|---|
| `LIBRO ACTUALIZADO_Ene2025.xlsx` (hojas `2023` y `2024`) | `reincidencia_slp.R` |
| `LIBRO EXCEL ACTUALIZADO MAYO 2025 (44).xlsx` (hoja `2025`) | `reincidencia_slp.R` |
| `LIBRO CIM 2024_v2.xlsx` (hojas `2023` y `2024`) | `conteo_nombres_exactos_slp.R` |
| `AT JC_Datos Solidaridad 2023 adultos_20240223.xlsx` | `reincidencia_solidaridad.R` |
| `AT JC_Datos Solidaridad menores 1er semestre 23_20240301.xlsx` | `reincidencia_solidaridad.R` |
| `AT JC_Datos Solidaridad menores 2do semestre 23_20240401.xlsx` | `reincidencia_solidaridad.R` |

## Columnas principales

- **San Luis Potosí:** `FOLIO` (o `CONSECUTIVO`), `MES`, `FECHA DE INGRESO`, `HORA DE INGRESO`, `NOMBRES`, `1er. APELLIDO`, `2o. APELLIDO`, `FECHA DE NACIMIENTO`, `EDAD`, `SEXO`, `OCUPACION`, `DOMICILIO`, `CLASIFICACION`, `OBSERVACIONES`, `REMITIDO POR UNIDAD`, `SECTOR DE LA DETENCION`, `JUEZ CALIFICADOR`, `FECHA` y `HORA DE SALIDA`.
- **Solidaridad:** nombre, `PATERNO`, `MATERNO`, `EDAD`, `EXP`, fecha de ingreso, `RESPONSABILIDAD` y `NACIONALIDAD`.

Varios pasos reordenan las columnas por posición. Con una base de otra estructura hay que ajustar esos índices.
