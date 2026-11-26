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

El instalador crea el entorno `.venv` e instala las dependencias declaradas, incluido `lap` para el seguimiento. `yolo11n.pt` y el detector facial YuNet vienen incluidos; DeepFace descarga sus modelos de atributos en el primer uso.

Si el instalador dice que no encuentra Python o aparece el Microsoft Store, instala Python 3.11/3.12 de 64 bits, marca **Add Python to PATH**, cierra la ventana del instalador y vuelve a abrirla. Windows puede tener el alias de `python.exe` de Microsoft Store activado sin que Python esté instalado; el instalador comprueba ahora el lanzador `py` y usa el Python del entorno virtual para instalar.

## Uso e interfaz de calibracion

- Ejecuta `iniciar_analitica.bat` para abrir la interfaz de Windows.
- La interfaz inicia automáticamente el análisis con la última cámara seleccionada y vista previa activa. Tras 15 minutos continuos, oculta la vista previa para reducir carga, pero continúa el análisis y el guardado; puedes volver a activarla manualmente.
- Al abrirse, la interfaz busca camaras disponibles. Usa la lista **Camara** para elegir una especifica y **Buscar** para volver a detectar dispositivos antes de iniciar.
- Selecciona el indice de camara y la resolucion, y presiona **Iniciar analisis** para ver el video con cajas y estimaciones en vivo.
- Ajusta la camara fisicamente. Para una buena lectura, colócala aproximadamente a la altura del rostro y asegúrate de que haya luz frontal.
- **Elegir video** permite abrir un archivo MP4, AVI, MOV, MKV o WMV. **Reproducir** muestra la simulacion con cajas, IDs, edad, grupo de edad, genero aparente, emocion y estimacion de mirada. **Pausar** congela temporalmente y **Detener video** termina la simulacion. Luego **Exportar Excel** guarda las muestras y un resumen por persona.
- Para contar, arrastra el mouse para dibujar la linea de cruce. Pulsa **Dibujar area variable** y haz clic en cada vertice del poligono; cierralo con doble clic o **Terminar area** (minimo 3 vertices). Solo se aceptan personas cuyo punto de apoyo cruce el segmento de la linea dentro del poligono y permanezca dentro del poligono. Si falta la linea o el poligono, no se cuentan personas. **Quitar filtro** borra ambos y suspende el conteo hasta volver a dibujarlos.
- Los grupos de edad estimada son: niño/a (menor de 13), adolescente (13–17), adulto/a (18–59) y adulto mayor (60+). Son categorías aproximadas basadas en la edad estimada por el modelo, no una verificacion de edad.
- El genero se marca **No concluyente** si no hay un rostro util o la prediccion es debil. Si las predicciones de un mismo ID se contradicen, el resumen tambien indica **No concluyente**. La expresion se marca **neutral** cuando no hay certeza suficiente.
- Para aligerar el modo video, la deteccion de personas procesa aproximadamente 5 cuadros por segundo y conserva la resolucion original de cada cuadro. Edad, genero, emocion y mirada se vuelven a estimar cada 2 segundos cuando se ve un rostro; si no se encuentra rostro, se reintenta a los 0.6 segundos mientras la persona siga dentro del poligono.
- El video se analiza localmente y no se copia ni se guarda. La simulacion puede ir mas lenta que el video si el equipo tarda mas que el intervalo de muestreo, pero saltar cuadros reduce trabajo sin reducir el tamano de los rostros analizados.
- Presiona **Detener** para finalizar. Cada análisis se guarda en `detecciones.xlsx`, con fecha, hora (HH:MM:SS), ID, edad estimada, género aparente, estado emocional, si miró a cámara y duración acumulada de mirada. La hoja **Resumen** resume los datos por ID.
- Si la webcam no abre, prueba otro indice en la lista (por ejemplo, 1). Una resolucion mayor da mas detalle, pero reduce velocidad en PCs sin GPU.

## Interpretacion y limites

- La cantidad acumulada corresponde a IDs de seguimiento y puede contar dos veces a alguien si sale y vuelve a entrar o si el seguimiento se pierde. Para contar un cruce concreto, dibuja y guarda una linea y un poligono; comprueba que la interfaz indique que la zona esta activa.
- La mirada se estima por la posicion y orientacion aparente del rostro; no equivale a seguimiento ocular y puede tener falsos positivos.
- Edad, genero aparente y emocion son estimaciones del modelo, no atributos confirmados. La luz, distancia, movimiento y oclusion afectan los resultados. `Video1.mp4` sirvio para probar y ajustar el flujo, pero no garantiza exactitud en otras camaras o escenas.
- El sistema no guarda fotografias ni video, solo resultados estimados.
