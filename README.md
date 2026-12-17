# Control de asistencia — QALEN

Página que toma el reporte del reloj facial (`.xls`) y entrega un Excel listo para trabajar:
el reporte de la máquina, debajo la entrada y salida de cada día, **celdas amarillas** donde
falta un dato, y un **Resumen de la bolsa de horas** que se recalcula solo con fórmulas.

## Para Yasmín (uso)

1. Abre `Control-de-asistencia-QALEN.html` (doble clic; funciona sin internet).
2. **Procesar mes** → arrastra el `.xls` del reloj. Se analiza todo el rango del reporte (aunque abarque varios meses); se puede elegir un día anterior.
3. Revisa en pantalla (cada persona se expande día por día) y pulsa **Descargar Excel**.
4. En el Excel, hoja **Asistencia**: completa lo amarillo (hora o motivo). **Resumen** y **Semanal** se actualizan solos.
5. **¿Continúas un período ya trabajado?** Sube el reporte nuevo del reloj y, abajo, el Excel que ya completaste ("Subir Excel anterior").
   La página copia lo que escribiste (horas a mano, motivos, sueldo y asignación) y genera un Excel con todo el rango: solo quedan en amarillo los días nuevos.

### Continuar un Excel ya trabajado

- **Mismo período** (el Excel anterior y el reporte comparten días): se juntan en un solo Excel (se puede desmarcar).
  **Período nuevo** (no comparten días, p. ej. el mes siguiente): se empieza un Excel nuevo y del anterior solo se toman sueldos,
  asignación, empresa, fecha de ingreso y horarios (estos solo si en la página la persona sigue con el horario por defecto).
  Los datos se aplican aunque el Excel se suba antes que el reporte o en otra computadora.
- "Calcular del día … al día …": por defecto todo el rango; se puede acortar.
- Rango al juntar: desde el primer día del más antiguo hasta el último del más nuevo (aunque solo se traslapen algunos días).
- Días del traslape: marcadas del reporte nuevo. Días que solo están en el Excel anterior: las marcadas de su fila "Reloj".
- Si el reloj de un día no cambió, se respeta exactamente cómo lo dejó (entrada, salida y motivo, aunque haya elegido otra marcada).
  Si el reporte nuevo trae marcadas distintas para ese día, se vuelve a leer del reloj y solo se mantiene lo que escribió a mano
  (si choca con el reloj, se respeta lo suyo y la página lo avisa). Los motivos se copian siempre.
- Si hay días sin datos entre ambos (hueco), se avisa y quedan en amarillo con la nota "no está en ningún reporte del reloj".
- Horario, horas semanales, sueldo, etc. se guardan en "Personas y reglas" (en el navegador) y se aplican a todo el período.

Nada sale de la computadora. La configuración (personas y reglas) se guarda en el navegador, con respaldo JSON.

## Excel generado (4 hojas)

| Hoja | Qué tiene |
|---|---|
| Leeme | Cómo usarlo, motivos, horas extras y colores. |
| Asistencia | Por persona: Reloj · Entrada (verde) · Salida (naranja) · Motivo · Horas trabajadas · Extra 25% · Extra 35% · Dom./Feriado · En contra · Compensadas · Estudio · Descontado de extras · Extra 25% / 35% a pagar (después de descontar compensadas) · **S/ Extra 25% · S/ Extra 35% · S/ Total del día**. Columnas = días, con líneas por semana. |
| Semanal | Por semana (lunes a sábado): trabajadas, extra 25%, extra 35%, dom./feriado, en contra, compensadas. |
| Resumen | Faltas · horas trabajadas · base del mes · **extras 25% / 35%** · se descuentan: compensadas · estudio · en contra · total · **horas a pagar 25% / 35% / dom.-feriado 100% / total** · sueldo (editable) · asig. familiar (Sí/No) · valor hora según (8 h / horas reales) · valor hora · **PAGO HORAS EXTRAS** · sueldo + extras · nos debe · horas en contra · datos por completar. Monto de la asignación familiar editable arriba. |

- La página decide **entrada y salida** (o las deja vacías si hay duda); todo lo demás son fórmulas simples (`SI`, `MIN`, `MAX`, `SUMA`, `CONTAR.SI`, `CONTAR.SI.CONJUNTO`, `SUMAR.SI`, `SUMAPRODUCTO`). El horario de cada persona va en columnas ocultas de Asistencia; el valor hora está a la vista en el Resumen.
- Hojas protegidas **sin contraseña**. `fullCalcOnLoad` activado. Validaciones: hora fuera de formato o salida antes que la entrada (aviso con confirmación); motivo solo de la lista.

## Reglas

- Horario por persona: entrada y salida L-V, **entrada y salida del sábado** (p. ej. turno 17:00–22:00 en semana y 08:30–12:00 el sábado). Por defecto 08:30–18:00 y 08:30–12:00.
- **Horas extras** (D.S. 007-2002-TR, art. 10): cuentan si sale **30 min** o más después de su hora (18:30 / 12:30), desde su hora de salida (18:00 / 12:00).
  Cada día, las **2 primeras horas al 25%** y **desde la 3.ª al 35%**. Llegar temprano no suma.
- **Domingo / feriado** trabajado: columna aparte, al **100%**. No se le descuentan compensadas.
- **Se descuentan de las extras** (desde los **primeros días del período**, y dentro de cada día **primero las del 35%**):
  **compensadas** (motivo *Compensado*), **estudio** (motivo *Estudio*) y **horas en contra** (tardanza después de su entrada,
  salida antes de hora, *Falta*). La fila "Descontado de extras" de Asistencia muestra en qué días; el Resumen tiene el grupo
  "SE DESCUENTAN DE LAS EXTRAS". Si superan las extras, la diferencia aparece en **"Nos debe"** (el sueldo no se toca).
- **Motivos** (lista cerrada): *Vacaciones* / *Salud* = día completo trabajado; *Compensado* y *Estudio* = se descuentan de las extras; *Falta* = en contra y se cuenta.
  Jornada de un día completo = su horario menos el refrigerio (08:30–18:00 − 45 min = **8:45**; sábado 3:30).
- **Valor hora** = (sueldo + asignación familiar si la recibe) ÷ 30 días ÷ 8 h, redondeado a 2 decimales. Para quien no trabaja 8 h diarias
  se puede elegir **"Horas reales"**: ÷ 30 ÷ (horas semanales ÷ 6). La página muestra el pago con ambas formas para comparar.
- **Soles por día**: S/ 25% = horas 25% a pagar × valor hora × 1.25; S/ 35% = horas 35% a pagar × valor hora × 1.35; total del día = ambas + dom./feriado × valor hora × 2 (cada parte redondeada a céntimos).
  **PAGO HORAS EXTRAS** = suma de los totales de cada día.
  **Sueldo + extras** = sueldo + asignación + pago de extras (sin descuentos). Recargos y monto de asignación configurables (confirmar con el contador).
- **Almuerzo** (45 min, solo para horas trabajadas): se descuenta L-V si trabajó más de 5 h y su horario pasa por el mediodía (antes de las 13:00 y después de las 14:00).
- **Horas base del mes** = días laborables (L-S, sin feriados) × horas semanales ÷ 6.
- Personas con "Descuenta" = No (casos especiales): no se les resta nada.
- Marcadas a menos de 3 min se consideran duplicadas.

### Clasificación de marcadas

Entrada = primera marcada hasta 2:30 h después de su hora de entrada (con 08:30: antes de las 11:00). Salida = última marcada desde 1:30 h
antes de su salida (L-V; con 18:00: desde las 16:30) o después de ese límite de entrada (sábado). Funciona igual con turnos de tarde. Lo que no encaja **no se adivina**: queda en amarillo (sin salida, sin entrada, una sola
marcada, día sin marcadas), con la explicación como comentario en la celda de la fila Reloj.

## Diferencias conocidas

**Con el reloj:** las tardanzas de las hojas de cálculo del propio reloj usan su propia tolerancia; aquí solo se usa
"Reporte de Asistencia" y la tardanza se mide desde 08:30 exacto.

**Con la hoja manual de setiembre** (pruebas privadas en `/samples/tests`): entradas/salidas coinciden en todos los días
normales (185); solo difieren 3 días por errores de tipeo en la hoja manual, y todo día completado a mano aparece en amarillo.

## Desarrollo

```bash
npm install
npm run dev        # desarrollo
npm test           # pruebas (las de coherencia con Excel requieren LibreOffice Calc: apt install libreoffice-calc)
npm run entrega    # genera entrega/Control-de-asistencia-QALEN.html (un solo archivo autocontenido)
```

Código: `src/lib/parser.ts` (lectura del reloj), `rules.ts` (clasificación y cálculo de referencia),
`model.ts` (mes), `excel.ts` (Excel con fórmulas que replican `calcularDia`), `src/ui/*` (pantallas).
La prueba `tests/excel-sintetico.test.ts` (datos inventados) recalcula el Excel con LibreOffice y verifica que cada número coincida
con la página (incluido el reparto de compensadas y el monto en soles), y que completar horas o elegir motivos cambie Semanal y Resumen.

**Privacidad:** `/samples` y todo `.xls/.xlsx` están en `.gitignore`. No subir datos de personas.
