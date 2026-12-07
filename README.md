# Analitica en tiempo real con webcam

## Requisitos

- Windows 11 de 64 bits.
- Python 3.11 o 3.12 de 64 bits.
- Webcam USB o integrada.
- Recomendado: Intel Core i5 de 11.ª generacion y 8 GB RAM. En CPU el analisis puede ser lento; cerrar aplicaciones pesadas ayuda.
- Conexion a internet durante la instalacion y el primer inicio para descargar dependencias y pesos de modelos de DeepFace.

## Instalacion

1. Instalar Python 3.11 o 3.12 desde python.org y marcar **Add Python to PATH**.
2. Conectar la webcam.
3. Ejecutar `instalar_windows.bat` y esperar la instalacion.
4. Ejecutar `iniciar_analitica.bat`.

El instalador reutiliza `.venv` si usa Python 3.11 o 3.12 de 64 bits. Si usa otra version, guarda ese entorno como `.venv_anterior` y crea uno nuevo con 3.12; si el gestor `pymanager` esta disponible, puede instalar 3.12 automaticamente. Instala solo las dependencias directas declaradas, comprueba sus relaciones con `pip check` y verifica que los tres modelos abren; no necesita actualizar `pip` en cada instalacion. `lap` se usa en el seguimiento ByteTrack. `yolo11n.pt`, el detector facial YuNet y `age_googlenet.onnx` vienen incluidos; DeepFace descarga sus modelos de atributos en el primer uso. El modelo adicional de edad ocupa unos 23 MB y procede de ONNX Model Zoo (licencia Apache 2.0, incluida en `AGE_MODEL_LICENSE.txt`).

Si el instalador dice que no encuentra Python o aparece el Microsoft Store, instala Python 3.11/3.12 de 64 bits, marca **Add Python to PATH**, cierra la ventana del instalador y vuelve a abrirla. Windows puede tener el alias de `python.exe` de Microsoft Store activado sin que Python esté instalado; el instalador comprueba ahora el lanzador `py` y usa el Python del entorno virtual para instalar.

Si `py install 3.12` indica que ya esta instalado pero el instalador no lo encuentra, prueba `pymanager list --one --format=exe 3.12` en una consola nueva. Esta consulta solo muestra la ruta del ejecutable y no inicia una instalacion. El instalador busca primero esa ruta porque un `py.exe` antiguo puede ocultar el gestor nuevo. Si tampoco funciona `pymanager`, revisa los alias de ejecucion de aplicaciones de Windows o instala Python 3.12.10 con el instalador clasico de 64 bits de python.org.

## Uso e interfaz de calibracion

- Ejecuta `iniciar_analitica.bat` para abrir la interfaz de Windows.
- La interfaz inicia automáticamente el análisis con la última cámara seleccionada y vista previa activa. Tras 15 minutos continuos, oculta la vista previa para reducir carga, pero continúa el análisis y el guardado; puedes volver a activarla manualmente.
- Al abrirse, la interfaz busca camaras disponibles. Usa la lista **Camara** para elegir una especifica y **Buscar** para volver a detectar dispositivos antes de iniciar.
- Selecciona el indice de camara y la resolucion, y presiona **Iniciar analisis** para ver el video con cajas y estimaciones en vivo.
- Ajusta la camara fisicamente. Para una buena lectura, colócala aproximadamente a la altura del rostro y asegúrate de que haya luz frontal.
- Los controles de **Analisis en vivo - webcam** y **Cargar y analizar video** estan en secciones separadas; comparten la vista previa y la zona de cruce.
- **Elegir video** abre un archivo MP4, AVI, MOV, MKV o WMV, muestra el primer cuadro inmediatamente e inicia la simulacion sin pulsar **Reproducir**. Ese boton queda deshabilitado mientras el video se reproduce y permite reiniciarlo al pausar, detener o llegar al final. **Pausar** congela temporalmente y **Detener video** termina la simulacion. Luego **Exportar Excel** guarda las muestras y un resumen por persona.
- **Ultimas detecciones** conserva una fila por ID con la lectura mas reciente arriba. Las lecturas sin edad util o sin genero concluyente no aparecen, salvo un **posible niño transportado** con edad infantil confirmada. El Excel usa el mismo filtro. La emocion **enojada** se muestra solo despues de dos lecturas fuertes consecutivas; antes se muestra **neutral**.
- Para contar, arrastra el mouse para dibujar la linea de cruce. Pulsa **Dibujar area variable** y haz clic en cada vertice del poligono; cierralo con doble clic o **Terminar area** (minimo 3 vertices). Una persona con caja de cuerpo se confirma solo si su punto de apoyo cruza el segmento de la linea dentro del poligono y permanece dentro del poligono. Para niños sentados sin caja de cuerpo propia, se registra **Posible transportado** si su rostro se observa repetidamente, se mueve y su asiento estimado cae dentro del poligono. Esa marca no verifica el cruce exacto de la linea. Si falta la linea o el poligono, no se cuentan personas. **Quitar filtro** borra ambos y suspende el conteo hasta volver a dibujarlos.
- Los grupos de edad estimada son: niño/a (menor de 13), adolescente (13–17), adulto/a (18–59) y adulto mayor (60+). Son categorías aproximadas basadas en la edad estimada por el modelo, no una verificacion de edad.
- Dos lecturas fuertes del modelo adicional de edad pueden confirmar el rango **0-12** aunque el estimador numérico de DeepFace indique edad adulta. La clasificación sigue siendo aproximada.
- Si el genero o la edad no se pueden estimar con suficiente certeza, esa lectura se omite del Excel. La excepcion es el niño con rango **0-12** confirmado: se conserva y sus campos desconocidos quedan vacios. La expresion se marca **neutral** cuando no hay certeza suficiente.
- En video y webcam se usa el mismo analisis facial, regla de cruce, deteccion de niños transportados y filtro de Excel. La deteccion de personas procesa como maximo aproximadamente 5 cuadros por segundo y conserva la resolucion original de cada cuadro. Edad, genero, emocion y mirada se vuelven a estimar cada 2 segundos cuando se ve un rostro; si no se encuentra rostro, se reintenta a los 0.6 segundos mientras la persona siga dentro del poligono.
- El video se analiza localmente y no se copia ni se guarda. La simulacion puede ir mas lenta que el video si el equipo tarda mas que el intervalo de muestreo, pero saltar cuadros reduce trabajo sin reducir el tamano de los rostros analizados.
- Presiona **Detener** para finalizar. La webcam guarda las detecciones concluyentes en `detecciones.xlsx`, con fecha, hora (HH:MM:SS), ID, edad estimada, género aparente, estado emocional, si miró a cámara y duración acumulada de mirada. La hoja **Resumen** conserva una fila por ID. Al abrir el programa, se retiran de ese archivo las filas anteriores que no cumplen el filtro actual.
- Si la webcam no abre, prueba otro indice en la lista (por ejemplo, 1). Una resolucion mayor da mas detalle, pero reduce velocidad en PCs sin GPU.

## Interpretacion y limites

- La cantidad acumulada corresponde a IDs de seguimiento y puede contar dos veces a alguien si sale y vuelve a entrar o si el seguimiento se pierde. Para contar un cruce concreto, dibuja y guarda una linea y un poligono; comprueba que la interfaz indique que la zona esta activa.
- La mirada se estima por la posicion y orientacion aparente del rostro; no equivale a seguimiento ocular y puede tener falsos positivos.
- Edad, genero aparente y emocion son estimaciones del modelo, no atributos confirmados. La luz, distancia, movimiento y oclusion afectan los resultados. `Video1.mp4` sirvio para probar y ajustar el flujo, pero no garantiza exactitud en otras camaras o escenas.
- El sistema no guarda fotografias ni video, solo resultados estimados.
