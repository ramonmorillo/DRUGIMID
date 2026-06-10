# DrugIMID

DrugIMID es una aplicación web estática para registrar episodios terapéuticos y cambios de tratamiento en enfermedades inmunomediadas, calcular persistencia terapéutica y generar informes exportables. Está pensada para ejecutarse sin backend en GitHub Pages.

## Características

- Arquitectura estática HTML/CSS/JavaScript.
- Almacenamiento local con IndexedDB y clave de seudonimización en localStorage.
- Seudonimización HMAC-SHA256 local del código de paciente con la clave `DrugIMID_pseudonymization_key`.
- El código local del paciente no se guarda en los registros ni se incluye en exportaciones.
- Registro de enfermedad inmunomediada, tratamientos, eventos, motivos y observaciones con aviso de privacidad.
- Variables derivadas: año, mes, trimestre, transición terapéutica, motivo normalizado, duración, censura, discontinuación y persistencia a 3, 6, 12 y 24 meses.
- Dashboard con KPIs, tabla de persistencia acumulada y curva Kaplan-Meier dibujada en canvas.
- Búsqueda por `patient_id` seudonimizado e informe individual exportable.
- Importación/exportación JSON, CSV y Excel mediante SheetJS en navegador.
- Informes mensuales, trimestrales, anuales y personalizados.

## Uso local

Abra `index.html` en un navegador moderno o publique el repositorio en GitHub Pages. No requiere servidor, base de datos externa ni credenciales.

## Plantilla de importación

La aplicación genera una plantilla Excel con estas columnas obligatorias:

1. Fecha registro
2. Código local paciente
3. Enfermedad inmunomediada
4. Tratamiento previo
5. Fecha inicio tratamiento previo
6. Tratamiento nuevo
7. Fecha cambio/suspensión/fin
8. Tipo evento
9. Motivo
10. Observaciones

Durante la importación se validan columnas, fechas, duplicados y registros sin fecha de inicio. Los registros sin fecha de inicio no entran en análisis de persistencia.

## Validaciones de seguridad

- No introduzca identificadores personales en observaciones.
- No se almacena el código local del paciente en claro.
- Las exportaciones se limitan a campos seudonimizados y no incluyen la clave local.
- No incluya datos clínicos reales en el repositorio.
