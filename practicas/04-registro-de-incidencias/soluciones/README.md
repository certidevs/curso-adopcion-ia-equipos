# Solución de la práctica 4

## Qué hay que haber encontrado

Dos filas tienen datos de salud en la columna Observaciones, que es texto libre:

- **10/03, Paciente 07:** "Alergia a la penicilina. Tratamiento de conducto del 36 pendiente desde el 2 de marzo, con dolor al masticar." Son una alergia, un tratamiento pendiente y un síntoma.
- **12/03, Paciente 05:** "Diabetes tipo 2 y tratamiento con anticoagulantes. Revisión dentro de una semana." Son una enfermedad y un tratamiento.

La hoja Leyenda dice que la columna Observaciones es libre. Por eso nadie piensa en ella al escribir, y por eso es el sitio donde aparece el dato de salud.

## Riesgo y medida por fila

| Fecha | Tipo | Riesgo | Medida |
|---|---|---|---|
| 09/03 | Cita | Bajo | Ninguna: no hay datos de salud. |
| 09/03 | Cobro | Bajo | Ninguna. |
| 10/03 | Equipo | Bajo | Ninguna. Avisar al técnico ya está hecho. |
| 10/03 | Cita (Paciente 07) | Alto | Quitar la alergia y el tratamiento de la hoja. Van a la historia clínica. |
| 11/03 | Cita | Bajo | Ninguna. |
| 11/03 | Pedido | Bajo | Ninguna. |
| 12/03 | Visita (Paciente 05) | Alto | Quitar la enfermedad y el tratamiento de la hoja. Van a la historia clínica. |
| 12/03 | Consulta | Bajo | Ninguna. |
| 13/03 | Reseña | Medio | Responder sin datos de la visita. |
| 13/03 | Cita | Bajo | Ninguna. |

## Regla de una línea que se espera

"En el registro compartido no se escribe ningún diagnóstico, alergia ni tratamiento: eso va en la historia clínica del paciente."

## Cómo se corrige

Tienen que aparecer las dos filas con datos de salud, con riesgo alto y con la medida de sacar el dato de la hoja. La regla tiene que caber en una línea.
