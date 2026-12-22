# ======================================================================
# Simula el conteo manual de reincidencia (solo nombres idénticos) para compararlo con el método de nombres parecidos.
#
# Entradas: datos/LIBRO CIM 2024_v2.xlsx
# Salidas: ninguna
# Paquetes: igraph, lubridate, openxlsx, readxl, stringdist, tidyverse
# Nota: La versión original no definía N.personasUnicas; aquí se calcula igual que en reincidencia_slp.R.
# Ejecutar desde la carpeta principal del repositorio.
# ======================================================================

### Ejercicio de asociación sin distancias de levinstein

library(stringdist)
library(tidyverse)
library(readxl)
library(lubridate)
library(openxlsx)
library(igraph)
library(stringr)

# Arranque
tiempo_inicio <- Sys.time()

# Tratamiento de las bases de datos ####
# Cargar base de datos 
InfraccionesJC.SLP.2023 <- read_excel("datos/LIBRO CIM 2024_v2.xlsx", sheet = "2023", 
                                      col_types = c("numeric", "text", "date",
                                                    "text", "date", "text", "text",
                                                    "text", "text", "date", "numeric",
                                                    "text", "text", "text", "text", 
                                                    "text", "text", "text", "text", 
                                                    "text", "text", "text", "text", 
                                                    "text", "text", "text", "text", 
                                                    "text", "date", "date", "text", 
                                                    "text", "text", "text"))

InfraccionesJC.SLP.2024 <- read_excel("datos/LIBRO CIM 2024_v2.xlsx", sheet = "2024", 
                                      col_types = c("numeric", "text", "date",
                                                    "text", "date", "text", "text",
                                                    "text", "text", "date", "numeric",
                                                    "text", "text", "text", "text", 
                                                    "text", "text", "text", "text", 
                                                    "text", "text", "text", "text", 
                                                    "text", "text", "text", "text", 
                                                    "text", "date", "date", "text", 
                                                    "text", "text"))

# Dejando solo el primer semestre de 2024
unique(InfraccionesJC.SLP.2024$MES)
InfraccionesJC.SLP.2024 <- InfraccionesJC.SLP.2024 %>% filter(!MES %in% c("JULIO", "AGOSTO"))

# Eliminar última columna que no coincide con formato de base 2024
InfraccionesJC.SLP.2023 <- InfraccionesJC.SLP.2023 %>% select(-INSTITUCION)

# Comprobando formato de variables
str(InfraccionesJC.SLP.2023)
str(InfraccionesJC.SLP.2024)

# Cambiando nombre de columna que no coincide
names(InfraccionesJC.SLP.2024)[4] = "DÍA"

# Unir una bases 2023 y 2024
InfraccionesJC.SLP <- rbind(InfraccionesJC.SLP.2023, InfraccionesJC.SLP.2024) 

tail(InfraccionesJC.SLP, 10)
length(unique(InfraccionesJC.SLP$CONSECUTIVO)) # hay consecutivos con NA

# Quitar las observaciones con NA
InfraccionesJC.SLP <- InfraccionesJC.SLP %>% filter(!is.na(CONSECUTIVO))

# Limpiar variable de Unidades Remitidas
unique(InfraccionesJC.SLP$`REMITIDO POR UNIDAD`)
# Transformar letras O a números cero
InfraccionesJC.SLP$UNIDAD <- gsub("[Oo]", "0", InfraccionesJC.SLP$`REMITIDO POR UNIDAD`)
# Eliminar letras que aparezcan juntas y conservar solo los números
InfraccionesJC.SLP$UNIDAD <- gsub("[A-Za-z]{2,}", "", InfraccionesJC.SLP$UNIDAD)
# Eliminar guiones y otros signos de puntuación
InfraccionesJC.SLP$UNIDAD <- gsub("[[:punct:]]", "", InfraccionesJC.SLP$UNIDAD)
# Eliminar espacios en blanco adicionales (opcional)
InfraccionesJC.SLP$UNIDAD <- gsub("\\s+", "", InfraccionesJC.SLP$UNIDAD)
# Homologando NA´s
InfraccionesJC.SLP$UNIDAD <- ifelse(InfraccionesJC.SLP$UNIDAD == "NA" | 
                                      InfraccionesJC.SLP$UNIDAD == "", NA, 
                                    InfraccionesJC.SLP$UNIDAD)
# Corroborar limpieza
unique(InfraccionesJC.SLP$UNIDAD)
length(unique(InfraccionesJC.SLP$`REMITIDO POR UNIDAD`))
length(unique(InfraccionesJC.SLP$UNIDAD)) # se homologaron 51 tipos de Unidad

# Homologar Sector de la Detención
unique(InfraccionesJC.SLP$`SECTOR DE LA DETENCION`)
InfraccionesJC.SLP$`SECTOR DE LA DETENCION` <- ifelse(
  grepl("CEN", InfraccionesJC.SLP$`SECTOR DE LA DETENCION`), "CENTRO", 
  InfraccionesJC.SLP$`SECTOR DE LA DETENCION`)

InfraccionesJC.SLP$`SECTOR DE LA DETENCION` <- ifelse(
  InfraccionesJC.SLP$`SECTOR DE LA DETENCION` == "TEQUIS" | 
    InfraccionesJC.SLP$`SECTOR DE LA DETENCION` == "5320", NA, 
  InfraccionesJC.SLP$`SECTOR DE LA DETENCION`)

# Corroborar ajuste
unique(InfraccionesJC.SLP$`SECTOR DE LA DETENCION`)

# Limpiar variable de Juez para quitar acentos
InfraccionesJC.SLP$`JUEZ CALIFICADOR` <- iconv(InfraccionesJC.SLP$`JUEZ CALIFICADOR`, 
                                               "UTF-8", "ASCII//TRANSLIT")

# Limpiar variable de hora
# Convertir a character la variable de hora para quitar el día de anclaje
InfraccionesJC.SLP$`HORA DE INGRESO`<- as.character(InfraccionesJC.SLP$`HORA DE INGRESO`)
# Eliminar los caracteres que son al principio de la variable y conservar solo los de hora
InfraccionesJC.SLP$`HORA DE INGRESO` <- substr(InfraccionesJC.SLP$`HORA DE INGRESO`, 12, 19)

# Dar formato de fecha y hora a las respectivas variables
#InfraccionesJC.SLP$FECHA.HORA <- paste(InfraccionesJC.SLP$`FECHA DE INGRESO`, InfraccionesJC.SLP$`HORA DE INGRESO`)
# Unir fecha con hora. En los registros sin hora, queda a las 00:00:00
InfraccionesJC.SLP$FECHA.HORA <- paste(InfraccionesJC.SLP$`FECHA DE INGRESO`,
                                       ifelse(is.na(InfraccionesJC.SLP$`HORA DE INGRESO`), 
                                              "00:00:00", 
                                              InfraccionesJC.SLP$`HORA DE INGRESO`))

InfraccionesJC.SLP$FECHA.HORA <- as.POSIXct(InfraccionesJC.SLP$FECHA.HORA, 
                                            format="%Y-%m-%d %H:%M:%S", 
                                            tz = "UTC", na.rm = TRUE)

# Corroborando que queden 0 registros sin fecha u hora de ingreso
InfraccionesJC.SLP[is.na(InfraccionesJC.SLP$FECHA.HORA), ]

# Limpiando variable que indica la droga consumida (Clasificación)
InfraccionesJC.SLP <- InfraccionesJC.SLP %>%
  mutate(TIPO_DROGA = case_when(
    is.na(CLASIFICACION) ~ NA_character_,                    # Conservar los NA 
    str_starts(CLASIFICACION, "\\d.*\\d") ~ NA_character_,   # Empieza con 2 números
    str_detect(CLASIFICACION, "N/A") ~ NA_character_,        # Ajustar NA's
    str_starts(CLASIFICACION, "RES|WAR|PAN|THI|TIN|CEM|ACT|AER") ~ "Inhalante",   
    str_starts(CLASIFICACION, "CER|JER|MEZ|TEQ|VIN|VOD|TON|WIS|BRA|CAR") ~ "Alcohol", 
    str_detect(CLASIFICACION, "ALC|VEZ|PUL") ~ "Alcohol",        # Variaciones de Alcohol
    str_starts(CLASIFICACION, "MAR|MEI") ~ "Marihuana",      # Variaciones de Marihuana
    str_detect(CLASIFICACION, "CRST|CRIS") ~ "Cristal",      # Variaciones de Cristal
    str_detect(CLASIFICACION, "COCA") ~ "Cocaína",           # Variaciones de Cocaína
    str_detect(CLASIFICACION, "N/R") ~ NA_character_,        # Ajustar N/R
    TRUE ~ NA_character_                                     # Todo lo demás como NA
  ))

# Limpiando variable que indica la sanción otorgada (OBSERVACIONES)
InfraccionesJC.SLP <- InfraccionesJC.SLP %>%
  mutate(SANCION = case_when(
    is.na(OBSERVACIONES) ~ NA_character_,                           # Conservar los NA 
    str_detect(OBSERVACIONES, "\\d.*\\d") ~ "Multa",                # Al menos 2 números
    str_starts(OBSERVACIONES, "CUM") ~ "Arresto",                   # Empieza con "CUM"
    str_detect(OBSERVACIONES, "AMON") ~ "No punitiva",              # Incluye "AMON"
    str_detect(OBSERVACIONES, "APERCI") ~ "No punitiva",            # Incluye "APERCI"
    str_detect(OBSERVACIONES, "SOCIAL") ~ "No punitiva",            # Incluye "SOCIAL"
    str_detect(OBSERVACIONES,"ENTREG")~"Menor entregado a tutores", # Incluye "ENTREG"
    str_detect(OBSERVACIONES,"TERA")~"Con componentes terapeuticos",# Incluye "TERA"
    str_detect(OBSERVACIONES, "NO RESP") ~ "No responsable",        # Incluye "NO RESP"
    str_detect(OBSERVACIONES, "COMUNIDAD") ~ "No punitiva",         # Incluye "COMUNIDAD"
    str_detect(OBSERVACIONES, "ANEXO") ~ "No punitiva",             # Incluye "ANEXO"
    str_detect(OBSERVACIONES, "ATENC") ~ "No responsable",          # Incluye "ATENC"
    str_detect(OBSERVACIONES, "RECOMEND") ~ "No responsable",       # Incluye "RECOMEND"
    TRUE ~ "Otra"                                                   # Todo lo demás como Otra
  ))

# Analizando porcentaje por tipo de sanción otorgada. No se muestra 1 observación NA
round(prop.table(table(as.factor(InfraccionesJC.SLP$SANCION))) * 100,2) # porcentaje 

# Verificando que menores no son reincidentes
InfraccionesJC.SLP %>% filter(str_detect(OBSERVACIONES, "MENOR|ENTREG")) %>% 
  select(CONSECUTIVO, FECHA.HORA, NOMBRES, `1er. APELLIDO`, OBSERVACIONES)

InfraccionesJC.SLP %>% filter(EDAD<18) %>% 
  select(CONSECUTIVO, FECHA.HORA, NOMBRES, `1er. APELLIDO`, EDAD)

InfraccionesJC.SLP %>% filter(is.na(OBSERVACIONES)) #Da los NA de esa columna

# Quitando no-responsables en Justicia Cívica
InfraccionesJC.SLP.Res <- InfraccionesJC.SLP %>% 
  filter(!SANCION %in% c("No responsable", NA))

# Porcentaje de responsables - 93.4%
length(InfraccionesJC.SLP.Res$CONSECUTIVO)/length(InfraccionesJC.SLP$CONSECUTIVO)*100

# Crear ID de responsables/sancionados - consecutivo
n <- length(InfraccionesJC.SLP.Res$CONSECUTIVO)
ID_RE <- seq(1, n, 1)

# Imputar variable ID de reincidentes a base de datos
InfraccionesJC.SLP.Res$ID_RE <- ID_RE

# Calcular edad conforme a fecha de nacimiento y fecha de detención para validar edad
InfraccionesJC.SLP.Res$EDAD.CALCULADA <- floor(interval(InfraccionesJC.SLP.Res$`FECHA DE NACIMIENTO`, 
                                                        InfraccionesJC.SLP.Res$FECHA.HORA)/years(1))

# Estimar la diferencia para calcular efectividad de Edad capturada vs Edad calculada
InfraccionesJC.SLP.Res <- InfraccionesJC.SLP.Res %>% mutate(Dif.EDAD = EDAD-EDAD.CALCULADA)
CalculoEdad <- InfraccionesJC.SLP.Res %>% select(Dif.EDAD) %>% filter(Dif.EDAD != 0)

# Edad calculada
length(CalculoEdad$Dif.EDAD)/length(InfraccionesJC.SLP.Res$CONSECUTIVO)*100
# 22.4% de las edades están mal capturadas conforme a su fecha de nacimiento
# Estos registros pueden haber sido falseados o typos


# Calcular matriz de distancias con nombre completo ####

# Crear variable de NOMBRE COMPLETO
InfraccionesJC.SLP.Res$NOMBRE.COMPLETO <- paste(InfraccionesJC.SLP.Res$NOMBRES,
                                                InfraccionesJC.SLP.Res$`1er. APELLIDO`,
                                                InfraccionesJC.SLP.Res$`2o. APELLIDO`)

InfraccionesJC.SLP.Res %>% group_by(NOMBRE.COMPLETO)

InfraccionesJC.SLP.Res <- InfraccionesJC.SLP.Res %>% group_by(NOMBRE.COMPLETO) %>%
  mutate(grupo_id = cur_group_id()) %>% # Asigna un ID único y consecutivo a cada grupo
  ungroup() %>% arrange(grupo_id)


RecuentoManual <- InfraccionesJC.SLP.Res %>% group_by(grupo_id) %>% 
  filter(n() > 1) %>% # Filtra para conservar solo grupos con más de 1 observación
  ungroup()

length(unique(RecuentoManual$grupo_id))

reincidentes <- RecuentoManual

# Confirmar que no queden grupos de 1 sola observación ####
# Contar el número de observaciones por grupo
reincidentes %>% group_by(grupo_id) %>% summarise(Obs = n()) %>% arrange(Obs)

# Calcular la diferencia en días entre observaciones dentro de cada grupo
reincidentes <- reincidentes %>% 
  arrange(grupo_id, FECHA.HORA) %>% group_by(grupo_id) %>%
  mutate(DIF_DIAS = as.numeric(difftime(FECHA.HORA, lag(FECHA.HORA), 
                                        units = "days")))

# Pasando NA a 0 para conservar primera vez de los reincidentes
reincidentes$DIF_DIAS <- ifelse(is.na(reincidentes$DIF_DIAS),0,
                                reincidentes$DIF_DIAS)

# Filtrando los reincidentes de menos de 180 días
reincidentes180 <- reincidentes %>% filter(DIF_DIAS <=180)

# Conteo de número de reincidencias por persona
reincidentes180 <- reincidentes180 %>% 
  group_by(grupo_id) %>% mutate(CONTEO_REINCIDE = n())

# Desagrupando
ungroup(reincidentes180)

# Quitando reincidentes que tienen 0 días (no hay fecha de comparación)
reincidentes180 <- reincidentes180 %>% filter(!CONTEO_REINCIDE==1)

# Número de personas reincidentes
length(unique(reincidentes180$grupo_id))


# Ordenar conteo por reincidencia y graficar
conteo <- reincidentes180 %>% arrange(-CONTEO_REINCIDE) %>% 
  group_by(CONTEO_REINCIDE) %>%  summarise(Reincidencia = n()) %>% 
  mutate(Reincidencias=Reincidencia/CONTEO_REINCIDE)

ggplot(conteo, aes(x = as.factor(CONTEO_REINCIDE), y = Reincidencias)) +
  geom_bar(stat = "identity", fill = "blue", width = 0.5) +
  geom_text(aes(label = Reincidencias),vjust=-0.5,color ="black",size = 3)+
  labs(title = "Reincidentes de Justicia Cívica en San Luis Potosí", 
       x = "Simulación del Conteo manual de reincidencias", 
       y = "Personas reincidentes") +
  scale_x_discrete(labels = as.character(conteo$CONTEO_REINCIDE))


# Reordenar tabla de reincidentes
reincidentes180 <- reincidentes180 %>% group_by(grupo_id) %>% arrange(-CONTEO_REINCIDE)

# Calcular tasa de reincidencia
N.reincidentes180 <- length(unique(reincidentes180$grupo_id)) # 855 personas reincidentes
# Personas únicas: responsables, contando una sola vez a cada persona repetida
N.personasUnicas <- length(InfraccionesJC.SLP.Res$CONSECUTIVO) - length(reincidentes$CONSECUTIVO) +
  length(unique(reincidentes$grupo_id))
TasaReincidentes <- (N.reincidentes180/N.personasUnicas)*100
TasaReincidentes # 9%


# Calcular tasa de reincidentes 2do semestre de 2023 
# Conservar solo reincidentes del segundo semestre de 2023
Grupos.Sem2.2023 <- reincidentes180[format(
  reincidentes180$FECHA.HORA, "%Y") == "2023" & format(
    reincidentes180$FECHA.HORA, "%m") %in% c("07", "08", "09", "10", "11", "12"), ]

# Obtener total de registros solo del segundo semestre de 2023
Registros.Sem2.2023 <- InfraccionesJC.SLP[format(
  InfraccionesJC.SLP$FECHA.HORA, "%Y") == "2023" & format(
    InfraccionesJC.SLP$FECHA.HORA, "%m") %in% c("07", "08", "09", "10", "11", "12"), ]
# Calcular tasa (aunque aparezca solo 1 vez la persona es reincidente por meses atrás)
Tasa.Sem2.2023 <- length(unique(Grupos.Sem2.2023$grupo_id))/
  length(unique(Registros.Sem2.2023$CONSECUTIVO))*100

# Calcular tasa de reincidentes 1er semestre de 2024
# Conservar solo reincidentes del primer semestre de 2024
Grupos.Sem1.2024 <- reincidentes180[format(
  reincidentes180$FECHA.HORA, "%Y") == "2024" & format(
    reincidentes180$FECHA.HORA, "%m") %in% c("01", "02", "03", "04", "05", "06"), ]

# Obtener total de registros solo del primer semestre de 2024
Registros.Sem1.2024 <- InfraccionesJC.SLP[format(
  InfraccionesJC.SLP$FECHA.HORA, "%Y") == "2024" & format(
    InfraccionesJC.SLP$FECHA.HORA, "%m") %in% c("01", "02", "03", "04", "05", "06"), ]
# Calcular tasa (aunque aparezca solo 1 vez la persona es reincidente por meses atrás)
Tasa.Sem1.2024 <- length(unique(Grupos.Sem1.2024$grupo_id))/
  length(unique(Registros.Sem1.2024$CONSECUTIVO))*100

TasaReincidentes
Tasa.Sem2.2023
Tasa.Sem1.2024

TeoremaPareto <- (551/2825)*100 # 19.5% - revisar cálculo

tiempo_final <- Sys.time()

# Tiempo en procesamiento total - entre 10 y 20 mins
round(as.numeric(difftime(tiempo_final, tiempo_inicio, units = "mins")),1)
