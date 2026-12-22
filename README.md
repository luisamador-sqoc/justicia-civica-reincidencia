# Reincidencia en Justicia Cívica

Códigos en R y Python para estimar cuántas personas vuelven a pasar por un juzgado cívico cuando los registros no tienen un identificador único. Se aplicaron en San Luis Potosí y en Solidaridad, Quintana Roo.

**No incluye bases de datos ni nombres de personas.**

## Qué vas a encontrar

Los juzgados cívicos suelen capturar el nombre a mano, con errores y variantes. Contar solo nombres idénticos deja fuera a parte de quienes regresan. El método busca esas coincidencias en cuatro pasos:

1. **Limpieza:** nombres en mayúsculas, sin acentos ni espacios dobles.
2. **Nombres parecidos:** distancia de Levenshtein menor a 3 caracteres, con las coincidencias agrupadas en una red.
3. **Edad:** se descartan diferencias de más de 4 años respecto a la mediana del grupo (2 años en menores de edad).
4. **Tiempo:** se cuentan los registros separados por 180 días o menos. En San Luis Potosí, quienes suman 7 registros o más conservan todos.

## Contenido

| Archivo | Qué hace |
|---|---|
| [reincidencia_slp.R](san_luis_potosi/reincidencia_slp.R) | Limpia los registros de 2023 a 2025, identifica reincidencia y calcula tasas por semestre. |
| [conteo_nombres_exactos_slp.R](san_luis_potosi/conteo_nombres_exactos_slp.R) | Cuenta solo nombres idénticos, para comparar contra el método anterior. |
| [red_multirreincidencia.py](san_luis_potosi/red_multirreincidencia.py) | Red interactiva por sector de detención, sin nombres. |
| [reincidencia_solidaridad.R](solidaridad/reincidencia_solidaridad.R) | Aplica el método en Solidaridad, por separado para personas adultas y menores de edad. |

## Para quién es

Para municipios, juzgados cívicos y quienes investigan seguridad, y para cualquiera que necesite encontrar registros repetidos en una base sin identificador único.

## Por dónde empezar

1. Lee [reincidencia_slp.R](san_luis_potosi/reincidencia_slp.R): es la versión más completa del método.
2. Coloca tus bases en `datos/`; los archivos y columnas están en [datos/README.md](datos/README.md).
3. Ejecuta los scripts desde la carpeta principal del repositorio. Los resultados se guardan en `resultados/`.

```r
install.packages(c("igraph", "lubridate", "openxlsx", "readxl", "stringdist", "tidyverse"))
```

Para la red interactiva:

```
pip install -r requirements.txt
python -m streamlit run san_luis_potosi/red_multirreincidencia.py
```

## Publicación relacionada

El trabajo en San Luis Potosí se presenta en este libro, disponible en la Biblioteca Digital del municipio:

> Vizcaíno Zamora, Á., Amador García, L., Galván Padrón, A. P., de Alba Castañeda, J. M., Favennec, T., Valdés Pérez, D. y Zamora Belmontes, P. *[Justicia Cívica Inteligente: Cómo San Luis Capital redujo la reincidencia](https://sitio.sanluis.gob.mx/BibliotecaDigital/Libro?libro=Justicia%20Ci%CC%81vica%20Inteligente:%20C%C3%B3mo%20San%20Luis%20Capital%20redujo%20la%20reincidencia)* (1.ª ed.). H. Ayuntamiento de San Luis Potosí.

## Alcance y límites

- Una coincidencia es probable, no segura: puede haber homónimos o datos falsos. No debe usarse para sancionar ni señalar a una persona sin verificar su identidad.
- Los grupos dudosos requieren revisión manual. Los números en `grupos_conservar` corresponden a la base original y hay que volver a revisarlos con otros datos.
- Las cifras en los comentarios son de las bases originales y no se pueden reproducir solo con este repositorio.
- `resultados/` contiene nombres cuando se usan bases reales: no se debe publicar.

## Licencia

[MIT](LICENSE): puedes usar, adaptar y compartir este código, siempre que conserves el aviso de autoría.
