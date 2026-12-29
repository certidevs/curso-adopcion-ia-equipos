# Comparar las pruebas del asistente

- **Para qué sirve:** comparar las respuestas de las diez preguntas de prueba entre enero y abril, para ver qué ha cambiado.
- **Nivel de datos:** interno. El archivo lleva la respuesta esperada, así que no se sube al asistente que se prueba.
- **Qué hay que pegar:** el archivo pruebas-asistente.csv, subido a un chat de incógnito de Claude. No va al asistente que se revisa.
- **Petición:**

```text
Usa solo el archivo pruebas-asistente.csv que acabo de subir. Compara resultado_enero y resultado_abril de las diez preguntas. Entrega una sola tabla con las columnas Pregunta, En enero, En abril y Qué cambió. Después, en dos frases, resume cuántas fallan ahora y cuáles son. No uses internet ni ningún otro documento.
```

- **Cómo se comprueba:** una persona abre el documento que el asistente ha leído en cada fallo y busca la frase que lo causa.
- **Quién la mantiene:** persona de referencia de IA.
- **Revisión:** cada tres meses, en la revisión trimestral.
