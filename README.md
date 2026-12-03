# Perfilador de agendas ambulatorias HGGB (v0.1)

Convierte el libro de agendas (una hoja por profesional, plantilla
"AGENDA PROFESIONAL ATENCION AMBULATORIA-SINETSUR") en tablas normalizadas y
aplica 28 chequeos de calidad trazados al catálogo de criterios (A01, A03,
A05, A11, A14, A17...).

    pip3 install openpyxl
    python perfilar_agendas.py Agendas_Hospital_Grant.xlsx salida

Salidas: bloques.csv, cupos.csv, profesionales.csv, hallazgos.csv, resumen.json.
Probado con las 29 agendas anonimizadas de Cirugía Infantil (abril a junio 2026) del repositorio Hospital_asignacion_box_HGGB.
