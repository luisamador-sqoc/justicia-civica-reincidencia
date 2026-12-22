# ======================================================================
# Identifica reincidencia en Justicia Cívica de Solidaridad, por separado para personas adultas y menores de edad.
#
# Entradas: datos/AT JC_Datos Solidaridad 2023 adultos_20240223.xlsx, datos/AT JC_Datos Solidaridad menores 1er semestre 23_20240301.xlsx, datos/AT JC_Datos Solidaridad menores 2do semestre 23_20240401.xlsx
# Salidas: resultados/JC_Sol_Adultos_Reinc.xlsx, resultados/JC_Sol_Menores_Reinc.xlsx
# Paquetes: igraph, lubridate, openxlsx, readxl, stringdist, tidyverse
# Nota: Tarda unos 15 minutos con las bases completas.
# Nota: Las coincidencias por nombre parecido son probables: no prueban que se trate de la misma persona.
# Ejecutar desde la carpeta principal del repositorio.
# ======================================================================

# Instalar y cargar la librería stringdist
# install.packages("stringdist")
library(stringdist)
library(tidyverse)
library(readxl)
library(lubridate)
library(openxlsx)
library(igraph)

# Script para identificar a personas que son reincidentes de Justicia Civica
# Condiciones: 1.Nombre con max 3 errores, 2. Edad con rango promedio de 4 años, 
# y 3. dentro del rango de 180 días

# Adultos ####

# Cargar base de datos 
Adultos_Sol <- read_excel("datos/AT JC_Datos Solidaridad 2023 adultos_20240223.xlsx")

# Crear id único - consecutivo
n <- length(Adultos_Sol$`FECHA INGRESO`)
ID <- seq(1, n, 1)

# Imputar variable ID a base de datos
Adultos_Sol$ID <- ID

# Creando variable de nombre completo 
# Crear variable de nombre completo
Adultos_Sol$NOMBRE_CORREGIDO <- paste(Adultos_Sol$NOMBRE...6,Adultos_Sol$PATERNO,
                                     Adultos_Sol$MATERNO)

# Reordenando base de datos
Adultos_Sol <- Adultos_Sol[,c(37,1,2,38,11,3:10,12:36)]

# Quitar "no responsables"
summary(as.factor(Adultos_Sol$RESPONSABILIDAD)) # absolutos 
prop.table(table(as.factor(Adultos_Sol$RESPONSABILIDAD))) * 100 # porcentaje 

# Reemplazar los NA por "SinDato" en la columna de responsabilidad
Adultos_Sol$RESPONSABILIDAD[is.na(Adultos_Sol$RESPONSABILIDAD)] <- "SD"

# Quitando los NO de la responsabilidad
Adultos_Sol_sancionados <- Adultos_Sol %>% filter(!RESPONSABILIDAD =="NO")
# Comprobación
15423-128

# Crear ID de reincidentes sancionados - consecutivo
n <- length(Adultos_Sol_sancionados$`FECHA INGRESO`)
ID_RE <- seq(1, n, 1)

# Imputar variable ID de reincidentes a base de datos
Adultos_Sol_sancionados$ID_RE <- ID_RE

# ¿Cuántos nombres tiene la base repetidos?
length(Adultos_Sol_sancionados$NOMBRE_CORREGIDO)-
  length(unique(Adultos_Sol_sancionados$NOMBRE_CORREGIDO))

# Verificar que los nombres estén en mayúsculas
Adultos_Sol_sancionados$NOMBRE_CORREGIDO <- toupper(Adultos_Sol_sancionados$NOMBRE_CORREGIDO)
# Quitar acentos
Adultos_Sol_sancionados$NOMBRE_CORREGIDO <- iconv(Adultos_Sol_sancionados$NOMBRE_CORREGIDO, 
                                            "UTF-8", "ASCII//TRANSLIT")
# Verificar que no haya espacios dobles
Adultos_Sol_sancionados$NOMBRE_CORREGIDO <- gsub("\\s+", " ",
                                                 Adultos_Sol_sancionados$NOMBRE_CORREGIDO)

# Calcular matriz de distancias de Levinstein
# 15 mins y 30 seg correr el modelo completo con 15,295 nombres
distancias <- adist(Adultos_Sol_sancionados$NOMBRE_CORREGIDO) # 233millones de cálculos

# Encontrar las posiciones coincidentes con menos de 3 caracteres diferentes
typos <- 3
posiciones <- which(distancias < typos, arr.ind = TRUE)
posiciones <- as.data.frame(posiciones)
posiciones <- posiciones %>% mutate(coincidencias = row != col) %>% 
  filter(coincidencias==TRUE)

# Comprobación
head(posiciones)
posiciones %>% filter(col==155)
posiciones %>% filter(row==155)
Adultos_Sol_sancionados %>% filter(ID_RE %in% c(4,257,452,740,877,1104,1150,
                                                1196,1276,1473,1771)) %>% 
  select(ID, EXP, `FECHA INGRESO`, RESPONSABILIDAD, NOMBRE_CORREGIDO, EDAD)

# Primero, creamos un grafo basado en las relaciones entre row y col
g <- graph_from_data_frame(posiciones[, c("row", "col")])
# Encontrar componentes conectados
components <- components(g)
# Asignar el ID del componente conectado como grupo
posiciones$GRUPO <- components$membership[match(posiciones$row, names(components$membership))]
# Si necesitas que los grupos comiencen en 1 y sean secuenciales
posiciones$GRUPO <- as.numeric(factor(posiciones$GRUPO))
# Revisar el resultado
head(posiciones)

# Prueba
posiciones %>% filter(col == 4)

# Comprobar cuantos usuarios reincidentes hay
length(unique(posiciones$GRUPO)) # 1,368 grupos de usuarios únicos
max(posiciones$GRUPO)

# Conservar solo 1 variable de posiciones
base1 <- posiciones %>% select(-col) # quitando columna 2
base2 <- posiciones %>% select(-row) # quitando columna 1
names(base1)[1] = "ID_RE" # Cambiando nombre de columna 1
names(base2)[1] = "ID_RE" # Cambiando nombre de columna 1
baseunificada <- rbind(base1, base2) %>% arrange(ID_RE) # Unir una bases y ordenar
length(unique(baseunificada$ID_RE)) # confirmación de ID´s únicos
baseunificada <- unique(baseunificada)
length(unique(baseunificada$GRUPO)) # 1,368 grupos de usuarios únicos
head(baseunificada)
# Conservar matriz con información de reincidentes
reincidentes <- right_join(Adultos_Sol_sancionados, baseunificada, by="ID_RE") %>% 
  arrange(GRUPO)

# Revisión de casos únicos
reincidentes %>% filter(GRUPO == 21)

# Limpiar reincidentes falsos positivos por sexo
#prueba <- reincidentes %>% group_by(GRUPO) %>% 
# mutate(consistente = n_distinct(SEXO) == 1) %>% 
# filter(consistente==FALSE)
# No funciona porque están mal registrados los datos de sexo

# Limpiar reincidentes falsos positivos por rango de edad
reincidentes <- reincidentes %>%
  arrange(GRUPO, `FECHA INGRESO`) %>%
  group_by(GRUPO) %>% mutate(PROM_EDAD = median(EDAD)) %>% 
  mutate(DIF_EDAD = EDAD - PROM_EDAD,
         VALIDACION = if_else(abs(DIF_EDAD) <= 4, TRUE, FALSE))

# Revisando errores
errores <- reincidentes %>% filter(VALIDACION == FALSE)

# Quitando los errores de la base original
reincidentes <- reincidentes %>% filter(VALIDACION==TRUE)

# Confirmar que no queden grupos de 1 sola observación
# Contar el número de observaciones por grupo
depurados <- reincidentes %>% summarise(Obs = n()) %>% arrange(Obs)
# En caso de contar con grupos de 1 depurarlos
depurados1 <- depurados %>% filter(Obs == 1)

# Filtrar grupos con una sola observación
reincidentes <- reincidentes %>% filter(!GRUPO %in% depurados1$GRUPO)

# Calcular fechas para conservar solo reinicidentes de 180 días o menos

# Convertir la columna de fecha de ingreso a tipo fecha si no lo es
class(reincidentes$`FECHA INGRESO`) # comprobación de que es formato fecha
# reincidentes$`FECHA INGRESO` <- as.Date(reincidentes$`FECHA INGRESO`)

# Calcular la diferencia en días entre observaciones dentro de cada grupo
reincidentes <- reincidentes %>% 
  arrange(GRUPO, `FECHA INGRESO`) %>% group_by(GRUPO) %>%
  mutate(DIF_DIAS = as.numeric(difftime(`FECHA INGRESO`, lag(`FECHA INGRESO`), 
                                        units = "days")))

# Pasando NA a 0 para conservar primera vez de los reincidentes
reincidentes$DIF_DIAS <- ifelse(is.na(reincidentes$DIF_DIAS),0,
                                reincidentes$DIF_DIAS)

# Filtrando los reincidentes de menos de 180 días
reincidentes180 <- reincidentes %>% filter(DIF_DIAS <=180)

# Conteo de número de reincidencias por persona
reincidentes180 <- reincidentes180 %>% 
  group_by(GRUPO) %>% mutate(CONTEO_REINCIDE = n())

# Desagrupando
ungroup(reincidentes180)

# Quitando reincidentes que tienen 0 días (no hay fecha de comparación)
reincidentes180 <- reincidentes180 %>% filter(!CONTEO_REINCIDE==1)

# Número de personas reincidentes
length(unique(reincidentes180$GRUPO))

####-------------------- Indicadores Adultos ------------------------- ####

# Personas sancionadas en la base
length(unique(Adultos_Sol_sancionados$ID))-length(unique(reincidentes$ID))+
  length(unique(reincidentes$GRUPO)) # 6,636

12439/length(unique(reincidentes180$GRUPO))

# Ordenar conteo por reincidencia y graficar
conteo <- reincidentes180 %>% arrange(-CONTEO_REINCIDE) %>% 
  group_by(CONTEO_REINCIDE) %>%  summarise(Reincidencia = n()) %>% 
  mutate(Reincidencias=Reincidencia/CONTEO_REINCIDE)

ggplot(conteo, aes(x = as.factor(CONTEO_REINCIDE), y = Reincidencias)) +
  geom_bar(stat = "identity", fill = "blue", width = 0.5) +
  geom_text(aes(label = Reincidencias),vjust=-0.5,color ="black",size = 3)+
  labs(title = "Reincidentes de Justicia Cívica en Solidaridad", 
       x = "Conteo de reincidencias", 
       y = "Personas reincidentes") +
  scale_x_discrete(labels = as.character(conteo$CONTEO_REINCIDE))

# Revisando grupo de 2 reincidencias
PRUEBA <- reincidentes180 %>% filter(CONTEO_REINCIDE==2)
summary(as.factor(PRUEBA$NACIONALIDAD)) # absolutos 
prop.table(table(as.factor(PRUEBA$NACIONALIDAD))) * 100 # porcentaje 

# Depurando matriz final
reincidentes180 <- reincidentes180 %>% 
  select(-NOMBRE...9,-coincidencias,-PROM_EDAD,-DIF_EDAD,-VALIDACION)

length(unique(reincidentes180$GRUPO)) # 1,132 personas reincidentes

# Unir en la base original

# Quitando los ID de personas reincidentes de la base original
Adultos_Sol_depurados <- Adultos_Sol %>% anti_join(reincidentes180, by="ID") %>% 
  select(-NOMBRE...9)  # Quitar variable de nombres incorrectos
# Comprobación
length(reincidentes180$ID) + length(Adultos_Sol_depurados$ID)

#Unir bases de datos 
JC_Solidaridad_Reinc <- full_join(reincidentes180, Adultos_Sol_depurados) %>% 
  arrange(ID)

# Confirmar unión
dim(JC_Solidaridad_Reinc) # Tamaño de la base
length(unique(JC_Solidaridad_Reinc$ID)) # Número de ID´s únicos

length(unique(na.omit(JC_Solidaridad_Reinc$GRUPO)))
sum(na.omit(conteo$Reincidencias))

# Exportar a xlsx

# Crear un nuevo libro de Excel
wb <- createWorkbook()

# Agregar la primera hoja con el primer dataframe
addWorksheet(wb, "Reincidentes_Adultos")
writeData(wb, sheet = 1, x = JC_Solidaridad_Reinc)

# Agregar la segunda hoja con el segundo dataframe
addWorksheet(wb, "Errores_por_rev")
writeData(wb, sheet = 2, x = errores)

# Guardar el libro de Excel
dir.create("resultados", showWarnings = FALSE)
saveWorkbook(wb, file = "resultados/JC_Sol_Adultos_Reinc.xlsx")

# Motor de búsqueda

# Nombre a buscar con errores
nombre_buscar <- "NOMBRE APELLIDO" # reemplazar; no subir nombres reales

# Calcular distancias entre el nombre a buscar y todos los nombres en el vector
matriz_dist <- stringdist(nombre_buscar, PRUEBA$NOMBRE_CORREGIDO, method = "lv")

# Encontrar los nombres que están dentro del margen de aproximación
which(matriz_dist <= 3)

# Menores ####

# Cargar bases de datos 
Menores_Sol1 <- read_excel("datos/AT JC_Datos Solidaridad menores 1er semestre 23_20240301.xlsx")
Menores_Sol2 <- read_excel("datos/AT JC_Datos Solidaridad menores 2do semestre 23_20240401.xlsx")

# Uniendo bases de ambos semestres de menores
Menores_Sol <- rbind(Menores_Sol1, Menores_Sol2)

# Crear id único - consecutivo
n <- length(Menores_Sol$FECHA...2)
ID <- seq(1, n, 1)

# Imputar variable ID a base de datos
Menores_Sol$ID <- ID

# Creando variable de nombre completo 
# Crear variable de nombre completo
Menores_Sol$NOMBRE_CORREGIDO <- paste(Menores_Sol$`NOMBRE (S)`,Menores_Sol$PATERNO,
                                      Menores_Sol$MATERNO)

# Reordenando base de datos
Menores_Sol <- Menores_Sol[,c(26,1:3,27,5:13,4,14:25)]

# Quitar "no responsables"
summary(as.factor(Menores_Sol$RESPONSABILIDAD)) # absolutos 
prop.table(table(as.factor(Menores_Sol$RESPONSABILIDAD))) * 100 # porcentaje 
# Todos los de la base aparecen como responsables

# Reemplazar los NA por "SinDato" en la columna de responsabilidad
#Menores_Sol$RESPONSABILIDAD[is.na(Menores_Sol$RESPONSABILIDAD)] <- "SD"

# Quitando los NO de la responsabilidad
Menores_Sol_sancionados <- Menores_Sol %>% filter(!RESPONSABILIDAD =="NO")

# Crear ID de reincidentes sancionados - consecutivo
n <- length(Menores_Sol_sancionados$FECHA...2)
ID_RE <- seq(1, n, 1)

# Imputar variable ID de reincidentes a base de datos
Menores_Sol_sancionados$ID_RE <- ID_RE

# ¿Cuántos nombres tiene la base repetidos?
length(Menores_Sol_sancionados$NOMBRE_CORREGIDO)-
  length(unique(Menores_Sol_sancionados$NOMBRE_CORREGIDO))

# Verificar que los nombres estén en mayúsculas
Menores_Sol_sancionados$NOMBRE_CORREGIDO <- toupper(Menores_Sol_sancionados$NOMBRE_CORREGIDO)
# Quitar acentos
Menores_Sol_sancionados$NOMBRE_CORREGIDO <- iconv(Menores_Sol_sancionados$NOMBRE_CORREGIDO, 
                                                  "UTF-8", "ASCII//TRANSLIT")
# Verificar que no haya espacios dobles
Menores_Sol_sancionados$NOMBRE_CORREGIDO <- gsub("\\s+", " ",
                                                 Menores_Sol_sancionados$NOMBRE_CORREGIDO)

# Calcular matriz de distancias de Levinstein
# 15 mins y 30 seg correr el modelo completo con 15,295 nombres
distancias <- adist(Menores_Sol_sancionados$NOMBRE_CORREGIDO) # 233millones de cálculos

# Encontrar las posiciones coincidentes con menos de 3 caracteres diferentes
typos <- 3
posiciones <- which(distancias < typos, arr.ind = TRUE)
posiciones <- as.data.frame(posiciones)
posiciones <- posiciones %>% mutate(coincidencias = row != col) %>% 
  filter(coincidencias==TRUE)

# Comprobación
head(posiciones)
posiciones %>% filter(col==1)
posiciones %>% filter(row==1)
Menores_Sol_sancionados %>% filter(ID_RE %in% c(1,9,136,246,268,307)) %>% 
  select(ID, EXP, FECHA...2, RESPONSABILIDAD, NOMBRE_CORREGIDO, EDAD)

# Primero, creamos un grafo basado en las relaciones entre row y col
g <- graph_from_data_frame(posiciones[, c("row", "col")])
# Encontrar componentes conectados
components <- components(g)
# Asignar el ID del componente conectado como grupo
posiciones$GRUPO <- components$membership[match(posiciones$row, names(components$membership))]
# Si necesitas que los grupos comiencen en 1 y sean secuenciales
posiciones$GRUPO <- as.numeric(factor(posiciones$GRUPO))
# Revisar el resultado
head(posiciones)

# Prueba
posiciones %>% filter(col == 4)

# Comprobar cuantos usuarios reincidentes hay
length(unique(posiciones$GRUPO)) # 41 grupos de usuarios únicos
max(posiciones$GRUPO)

# Conservar solo 1 variable de posiciones
base1 <- posiciones %>% select(-col) # quitando columna 2
base2 <- posiciones %>% select(-row) # quitando columna 1
names(base1)[1] = "ID_RE" # Cambiando nombre de columna 1
names(base2)[1] = "ID_RE" # Cambiando nombre de columna 1
baseunificada <- rbind(base1, base2) %>% arrange(ID_RE) # Unir una bases y ordenar
length(unique(baseunificada$ID_RE)) # confirmación de ID´s únicos
baseunificada <- unique(baseunificada)
length(unique(baseunificada$GRUPO)) # 787 grupos de usuarios únicos
head(baseunificada)
# Conservar matriz con información de reincidentes
reincidentes <- right_join(Menores_Sol_sancionados, baseunificada, by="ID_RE") %>% 
  arrange(GRUPO)

# Revisión de casos únicos
reincidentes %>% filter(GRUPO == 11)

# Limpiar reincidentes falsos positivos por rango de edad
reincidentes <- reincidentes %>%
  arrange(GRUPO, FECHA...2) %>%
  group_by(GRUPO) %>% mutate(PROM_EDAD = median(EDAD)) %>% 
  mutate(DIF_EDAD = EDAD - PROM_EDAD,
         VALIDACION = if_else(abs(DIF_EDAD) <= 2, TRUE, FALSE))

# Revisando errores
errores <- reincidentes %>% filter(VALIDACION == FALSE)
# No hay errores

# Quitando los errores de la base original
reincidentes <- reincidentes %>% filter(VALIDACION==TRUE)

# Confirmar que no queden grupos de 1 sola observación
# Contar el número de observaciones por grupo
depurados <- reincidentes %>% summarise(Obs = n()) %>% arrange(Obs)
# En caso de contar con grupos de 1 depurarlos
depurados1 <- depurados %>% filter(Obs == 1) # No hay 

# Filtrar grupos con una sola observación
reincidentes <- reincidentes %>% filter(!GRUPO %in% depurados1$GRUPO)

# Calcular fechas para conservar solo reinicidentes de 180 días o menos

# Convertir la columna de fecha de ingreso a tipo fecha si no lo es
class(reincidentes$FECHA...2) # comprobación de que es formato fecha
# reincidentes$FECHA...2 <- as.Date(reincidentes$FECHA...2)

# Calcular la diferencia en días entre observaciones dentro de cada grupo
reincidentes <- reincidentes %>% 
  arrange(GRUPO, FECHA...2) %>% group_by(GRUPO) %>%
  mutate(DIF_DIAS = as.numeric(difftime(FECHA...2, lag(FECHA...2), 
                                        units = "days")))

# Pasando NA a 0 para conservar primera vez de los reincidentes
reincidentes$DIF_DIAS <- ifelse(is.na(reincidentes$DIF_DIAS),0,
                                reincidentes$DIF_DIAS)

# Filtrando los reincidentes de menos de 180 días
reincidentes180 <- reincidentes %>% filter(DIF_DIAS <=180)

# Conteo de número de reincidencias por persona
reincidentes180 <- reincidentes180 %>% 
  group_by(GRUPO) %>% mutate(CONTEO_REINCIDE = n())

# Desagrupando
ungroup(reincidentes180)

# Quitando reincidentes que tienen 0 días (no hay fecha de comparación)
reincidentes180 <- reincidentes180 %>% filter(!CONTEO_REINCIDE==1)

# Número de personas reincidentes
length(unique(reincidentes180$GRUPO))

####-------------------- Indicadores Menores ------------------------- ####
# Ordenar conteo por reincidencia y graficar
conteo <- reincidentes180 %>% arrange(-CONTEO_REINCIDE) %>% 
  group_by(CONTEO_REINCIDE) %>%  summarise(Reincidencia = n()) %>% 
  mutate(Reincidencias=Reincidencia/CONTEO_REINCIDE)

ggplot(conteo, aes(x = as.factor(CONTEO_REINCIDE), y = Reincidencias)) +
  geom_bar(stat = "identity", fill = "blue", width = 0.5) +
  geom_text(aes(label = Reincidencias),vjust=-0.5,color ="black",size = 3)+
  labs(title = "Reincidentes menores de Justicia Cívica en Solidaridad", 
       x = "Conteo de reincidencias", 
       y = "Personas reincidentes") +
  scale_x_discrete(labels = as.character(conteo$CONTEO_REINCIDE))

# Depurando matriz final
reincidentes180 <- reincidentes180 %>% 
  select(-`NOMBRE COMPLETO`,-coincidencias,-PROM_EDAD,-DIF_EDAD,-VALIDACION)

# Unir en la base original
JC_Sol_Menores_Reinc <- full_join(reincidentes180, Menores_Sol) %>% 
  select(-`NOMBRE COMPLETO`) %>%  # Quitar los que se duplican en el proceso
  arrange(ID)

# Confirmar unión
dim(JC_Sol_Menores_Reinc) # Tamaño de la base
length(unique(JC_Sol_Menores_Reinc$ID)) # Número de ID´s únicos

# ¿Cuántos menores hay reincidentes?
length(unique(na.omit(as.numeric(JC_Sol_Menores_Reinc$GRUPO))))

# Exportar en excel
write.xlsx(JC_Sol_Menores_Reinc, "resultados/JC_Sol_Menores_Reinc.xlsx")

# Fin ####
