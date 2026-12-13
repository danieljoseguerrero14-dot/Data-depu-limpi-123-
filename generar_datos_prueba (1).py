import pandas as pd
import sys
sys.stdout.reconfigure(encoding='utf-8')

datos = {
    'ID': range(1, 17),
    'Nombre': [
        'Juan García López', 'Juan García López', 'Juan Garcia Lopez',
        'María   Rodríguez', 'CARLOS MARTINEZ', 'Ana López$,%Pérez&',
        'pedro   GOMEZ', 'LUCIA   fernandez', 'Roberto#Silva@',
        'Diana Morales*', 'MIGUEL Torres', 'sofia   VARGAS',
        '', 'Jorge Castillo', 'Carmen Reyes', 'Andrés   JIMÉNEZ'
    ],
    'Fecha_Nacimiento': [
        '15/03/1985', '15/03/1985', '15/03/1985',
        '1990.08.22', '19850615', 'March 15 1992',
        '08-25-1988', '22 enero 1995', '14/02/1983',
        '19920530', 'April 10 1987', '15-07-1993',
        '15/06/1990', '', '32/13/1988', '19891120'
    ],
    'Ciudad': [
        'BOGOTÁ', 'BOGOTÁ', 'Bogota', 'medellín', 'CALI', 'Barranquilla',
        'CARTAGENA', 'Bucaramanga', 'Manizales', 'PEREIRA', 'Ibagué',
        'SANTA MARTA', 'Cúcuta', 'Villavicencio', 'Neiva', 'ARMENIA'
    ],
    'Salario': [
        '$5.500.000', '$5.500.000', '5500000', '$3,800,000', '$2.800.000',
        '4500000', '3200000', '$6.200.000', '$4,100,000', '$3.500.000',
        '$4.800.000', '3900000', '$2.900.000', '', '$3.300.000', '$5.100.000'
    ],
    'Edad': [
        '34 años', '34 años', '34', '28A', '38', '30',
        '33', '27', '39', '30', '35', '29', '', '$2.100.000', '34', '33A'
    ],
    'Email': [
        'juan.garcia@email.com', 'juan.garcia@email.com', 'juan.garcia@email.com',
        'maria.rodriguez@email.com', 'carlos.martinez@email.com', 'ana.lopez@email.com',
        'pedro.gomez@email.com', 'lucia.fernandez@email.com', 'roberto.silva@email.com',
        'diana.morales@email.com', 'miguel.torres@email.com', 'sofia.vargas@email.com',
        'campo.vacio@email.com', 'jorge.castillo@email.com', 'carmen.reyes@email.com',
        'andres.jimenez@email.com'
    ],
    'Estado': [
        'activo', 'activo', 'ACTIVO', 'Activo', 'activo', 'activo',
        'ACTIVO', 'activo', 'Activo', 'activo', 'ACTIVO', 'activo',
        'activo', '', 'activo', 'Activo'
    ]
}

df = pd.DataFrame(datos)
df.to_csv('datos_sucios.csv', index=False, encoding='utf-8')
print("✅ datos_sucios.csv generado con 16 registros de prueba")
print(f"   Registros totales: {len(df)}")
print(f"   Columnas: {list(df.columns)}")
