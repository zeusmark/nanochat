#!/usr/bin/env python3
# -*- coding: utf-8 -*-
"""
Script para completar y mejorar el Flujo de Fondos
Proyecto: Ensamblaje de Transformadores Cu-Al
Ubicación: San Juan, Argentina
Tipo de Empresa: S.A.S.
"""

import pandas as pd
import numpy as np
from openpyxl import Workbook
from openpyxl.styles import Font, PatternFill, Alignment, Border, Side
from openpyxl.utils.dataframe import dataframe_to_rows
import warnings
warnings.filterwarnings('ignore')

# ============================================================================
# PARÁMETROS DEL PROYECTO
# ============================================================================

# Datos generales
PRODUCCION_ANUAL_INICIAL = 700  # transformadores
EMPLEADOS_INICIAL = 2
SALARIO_MENSUAL_ARS = 800000  # pesos argentinos
SALARIO_MENSUAL_USD = 534  # dólares
INVERSION_INICIAL_USD = 36000
INTEGRANTES = 4
TIPO_EMPRESA = "S.A.S."
UBICACION = "San Juan, Argentina"

# Tipo de cambio estimado (noviembre 2024)
TIPO_CAMBIO = 1000  # ARS/USD (aproximado)

# Tasas y porcentajes
TASA_IMPUESTO_GANANCIAS = 0.35  # 35% para S.A.S.
TASA_DESCUENTO = 0.12  # 12% anual (WACC estimado)
INFLACION_ANUAL = 0.05  # 5% anual estimada

# Créditos disponibles en Argentina (2024)
# Vamos a usar 2 créditos para llegar a USD 36,000
CREDITOS = [
    {
        'nombre': 'Crédito Banco Nación - Línea Productiva',
        'monto_usd': 20000,
        'tasa_anual': 0.45,  # 45% TNA en pesos
        'plazo_meses': 36,
        'periodo_gracia': 6  # meses
    },
    {
        'nombre': 'Crédito Banco San Juan - PyMEs',
        'monto_usd': 16000,
        'tasa_anual': 0.50,  # 50% TNA en pesos
        'plazo_meses': 24,
        'periodo_gracia': 3  # meses
    }
]

# ============================================================================
# FUNCIONES AUXILIARES
# ============================================================================

def calcular_cuota_credito(monto, tasa_anual, plazo_meses, periodo_gracia):
    """Calcula las cuotas mensuales de un crédito con sistema francés"""
    tasa_mensual = tasa_anual / 12
    
    # Durante el periodo de gracia solo se pagan intereses
    cuotas = []
    saldo = monto
    
    for mes in range(1, plazo_meses + 1):
        if mes <= periodo_gracia:
            # Solo intereses
            interes = saldo * tasa_mensual
            amortizacion = 0
            cuota = interes
        else:
            # Sistema francés
            n_cuotas_restantes = plazo_meses - periodo_gracia
            cuota = saldo * (tasa_mensual * (1 + tasa_mensual)**n_cuotas_restantes) / \
                    ((1 + tasa_mensual)**n_cuotas_restantes - 1)
            interes = saldo * tasa_mensual
            amortizacion = cuota - interes
            saldo -= amortizacion
        
        cuotas.append({
            'mes': mes,
            'cuota': cuota,
            'interes': interes,
            'amortizacion': amortizacion,
            'saldo': max(0, saldo)
        })
    
    return cuotas

def calcular_servicio_deuda_anual(creditos):
    """Calcula el servicio de deuda anual para todos los créditos"""
    servicio_anual = {}
    
    for credito in creditos:
        cuotas = calcular_cuota_credito(
            credito['monto_usd'],
            credito['tasa_anual'],
            credito['plazo_meses'],
            credito['periodo_gracia']
        )
        
        # Agrupar por año
        for cuota in cuotas:
            anio = (cuota['mes'] - 1) // 12 + 1
            if anio not in servicio_anual:
                servicio_anual[anio] = {'capital': 0, 'intereses': 0, 'total': 0}
            
            servicio_anual[anio]['capital'] += cuota['amortizacion']
            servicio_anual[anio]['intereses'] += cuota['interes']
            servicio_anual[anio]['total'] += cuota['cuota']
    
    return servicio_anual

# ============================================================================
# DATOS DEL PROYECTO
# ============================================================================

# Años de proyección
ANIOS = 10
anios = list(range(0, ANIOS + 1))

# Crecimiento de ventas por año
tasas_crecimiento = [0, 0.05, 0.10, 0.15, 0.20, 0.05, 0.05, 0.05, 0.05, 0.05, 0.05]

# ============================================================================
# INGRESOS
# ============================================================================

# Precio promedio por transformador (USD)
precio_transformador = 9.45  # USD (6,615 ARS / 700 unidades / 1000)

# Ventas de transformadores
ventas_transformadores = []
unidades_vendidas = []
for i, anio in enumerate(anios):
    if i == 0:
        ventas_transformadores.append(0)
        unidades_vendidas.append(0)
    else:
        unidades = PRODUCCION_ANUAL_INICIAL * np.prod([1 + tasas_crecimiento[j] for j in range(1, i+1)])
        unidades_vendidas.append(int(unidades))
        ventas_transformadores.append(unidades * precio_transformador)

# Servicios de reparación (estimado como 65% de ventas de transformadores)
servicios_reparacion = [v * 0.65 for v in ventas_transformadores]

# Otros ingresos (estimado como 7% del total)
otros_ingresos = [(v + s) * 0.07 for v, s in zip(ventas_transformadores, servicios_reparacion)]

# Ingresos totales
ingresos_totales = [v + s + o for v, s, o in zip(ventas_transformadores, servicios_reparacion, otros_ingresos)]

# ============================================================================
# COSTOS DE PRODUCCIÓN
# ============================================================================

# Materia prima (costo por transformador en USD)
costo_mp_unitario = 32.5  # USD
costos_materia_prima = [u * costo_mp_unitario for u in unidades_vendidas]

# Energía eléctrica (10% de materia prima)
costos_energia = [mp * 0.10 for mp in costos_materia_prima]

# Mantenimiento y herramientas (4% de materia prima)
costos_mantenimiento = [mp * 0.04 for mp in costos_materia_prima]

# Otros costos de producción (2% de materia prima)
otros_costos_produccion = [mp * 0.02 for mp in costos_materia_prima]

# Total costos de producción (sin mano de obra)
costos_produccion_sin_mo = [mp + e + m + o for mp, e, m, o in 
                             zip(costos_materia_prima, costos_energia, 
                                 costos_mantenimiento, otros_costos_produccion)]

# ============================================================================
# MANO DE OBRA
# ============================================================================

# Cantidad de empleados por año
empleados_por_anio = [0, 2, 3, 3, 4, 6, 6, 7, 7, 8, 8]

# Costo anual de mano de obra (incluye cargas sociales ~50%)
costo_mo_anual = []
for empleados in empleados_por_anio:
    if empleados == 0:
        costo_mo_anual.append(0)
    else:
        # Salario bruto anual + aguinaldo + cargas sociales
        costo_anual = empleados * SALARIO_MENSUAL_USD * 13 * 1.5  # 13 sueldos + 50% cargas
        costo_mo_anual.append(costo_anual)

# Reservas por fallo de personal (S.A.S.) - estimado
reservas_personal = [mo * 0.05 if mo > 0 else 0 for mo in costo_mo_anual]

# Total costos de producción
costos_produccion_total = [cp + mo for cp, mo in zip(costos_produccion_sin_mo, costo_mo_anual)]

# ============================================================================
# INVERSIONES INICIALES
# ============================================================================

inversiones = {
    'Terreno': 0,  # Alquilado
    'Galpón y oficinas': 8000,  # Acondicionamiento
    'Mobiliario de oficina': 2000,
    'Máquina bobinadora': 12000,
    'Herramientas y equipos': 5000,
    'Vehículo utilitario': 6000,
    'Capital de trabajo': 3000,
}

inversion_inicial = sum(inversiones.values())

# Ajustar para llegar a USD 36,000
if inversion_inicial < INVERSION_INICIAL_USD:
    inversiones['Capital de trabajo'] += (INVERSION_INICIAL_USD - inversion_inicial)
    inversion_inicial = INVERSION_INICIAL_USD

# ============================================================================
# DEPRECIACIONES
# ============================================================================

# Vida útil en años
vidas_utiles = {
    'Galpón y oficinas': 20,
    'Mobiliario de oficina': 10,
    'Máquina bobinadora': 10,
    'Herramientas y equipos': 5,
    'Vehículo utilitario': 5,
}

# Calcular depreciación anual
depreciaciones_anuales = {}
for activo, vida_util in vidas_utiles.items():
    if activo in inversiones:
        depreciaciones_anuales[activo] = inversiones[activo] / vida_util

# Total depreciación por año
depreciacion_total = []
for anio in anios:
    if anio == 0:
        depreciacion_total.append(0)
    else:
        dep_anio = 0
        for activo, dep_anual in depreciaciones_anuales.items():
            vida_util = vidas_utiles[activo]
            if anio <= vida_util:
                dep_anio += dep_anual
        depreciacion_total.append(dep_anio)

# ============================================================================
# GASTOS DE COMERCIALIZACIÓN
# ============================================================================

# Comisiones de venta (4% de ingresos)
comisiones_venta = [ing * 0.04 for ing in ingresos_totales]

# Publicidad y marketing (2% de ingresos)
gastos_marketing = [ing * 0.02 for ing in ingresos_totales]

# Embalaje y logística (estimado por unidad)
costos_embalaje = [u * 1.5 for u in unidades_vendidas]

# Total gastos de comercialización
gastos_comercializacion = [c + m + e for c, m, e in 
                           zip(comisiones_venta, gastos_marketing, costos_embalaje)]

# ============================================================================
# GASTOS DE ADMINISTRACIÓN
# ============================================================================

# Honorarios profesionales (contador, abogado)
honorarios = [0, 2400, 2520, 2646, 2778, 2917, 3063, 3216, 3377, 3546, 3723]

# Alquiler de local (mensual USD 300)
alquiler = [0, 3600, 3780, 3969, 4167, 4376, 4594, 4824, 5065, 5318, 5584]

# Servicios (internet, teléfono, etc.)
servicios = [0, 1200, 1260, 1323, 1389, 1459, 1532, 1608, 1689, 1773, 1862]

# Materiales de oficina
materiales_oficina = [0, 600, 630, 662, 695, 729, 766, 804, 844, 886, 931]

# Seguros
seguros = [0, 1800, 1890, 1985, 2084, 2188, 2298, 2413, 2533, 2660, 2793]

# Total gastos de administración
gastos_administracion = [h + a + s + m + seg for h, a, s, m, seg in 
                         zip(honorarios, alquiler, servicios, materiales_oficina, seguros)]

# ============================================================================
# SERVICIO DE DEUDA
# ============================================================================

servicio_deuda = calcular_servicio_deuda_anual(CREDITOS)

# Crear arrays para cada componente
intereses_deuda = [0] * (ANIOS + 1)
amortizacion_deuda = [0] * (ANIOS + 1)
servicio_deuda_total = [0] * (ANIOS + 1)

for anio, valores in servicio_deuda.items():
    if anio <= ANIOS:
        intereses_deuda[anio] = valores['intereses']
        amortizacion_deuda[anio] = valores['capital']
        servicio_deuda_total[anio] = valores['total']

# ============================================================================
# ESTADO DE RESULTADOS
# ============================================================================

# EBITDA
ebitda = [ing - cp - gc - ga for ing, cp, gc, ga in 
          zip(ingresos_totales, costos_produccion_total, 
              gastos_comercializacion, gastos_administracion)]

# EBIT (Resultado Operativo)
ebit = [eb - dep for eb, dep in zip(ebitda, depreciacion_total)]

# Resultado antes de impuestos
resultado_antes_impuestos = [eb - int_deuda for eb, int_deuda in 
                             zip(ebit, intereses_deuda)]

# Impuesto a las ganancias
impuesto_ganancias = [max(0, rai * TASA_IMPUESTO_GANANCIAS) for rai in resultado_antes_impuestos]

# Resultado neto
resultado_neto = [rai - imp for rai, imp in 
                  zip(resultado_antes_impuestos, impuesto_ganancias)]

# ============================================================================
# FLUJO DE CAJA
# ============================================================================

# Flujo de caja operativo
flujo_caja_operativo = [rn + dep for rn, dep in zip(resultado_neto, depreciacion_total)]

# Flujo de caja de inversión
flujo_caja_inversion = [-inversion_inicial] + [0] * ANIOS

# Recupero de capital de trabajo al final
flujo_caja_inversion[-1] += inversiones['Capital de trabajo']

# Flujo de caja de financiamiento
flujo_caja_financiamiento = [0] * (ANIOS + 1)
flujo_caja_financiamiento[0] = sum([c['monto_usd'] for c in CREDITOS])
for i in range(1, ANIOS + 1):
    flujo_caja_financiamiento[i] = -amortizacion_deuda[i]

# Flujo de caja libre
flujo_caja_libre = [fco + fci + fcf for fco, fci, fcf in 
                    zip(flujo_caja_operativo, flujo_caja_inversion, flujo_caja_financiamiento)]

# Flujo de caja acumulado
flujo_caja_acumulado = []
acum = 0
for fc in flujo_caja_libre:
    acum += fc
    flujo_caja_acumulado.append(acum)

# ============================================================================
# INDICADORES FINANCIEROS
# ============================================================================

# VAN (Valor Actual Neto)
van = sum([fc / (1 + TASA_DESCUENTO)**i for i, fc in enumerate(flujo_caja_libre)])

# TIR (Tasa Interna de Retorno)
def calcular_tir(flujos, tasa_inicial=0.1):
    """Calcula la TIR usando el método de Newton-Raphson"""
    tasa = tasa_inicial
    for _ in range(100):
        van_actual = sum([f / (1 + tasa)**i for i, f in enumerate(flujos)])
        derivada = sum([-i * f / (1 + tasa)**(i+1) for i, f in enumerate(flujos)])
        if abs(derivada) < 1e-10:
            break
        tasa_nueva = tasa - van_actual / derivada
        if abs(tasa_nueva - tasa) < 1e-6:
            break
        tasa = tasa_nueva
    return tasa

tir = calcular_tir(flujo_caja_libre)

# Período de recupero (Payback)
periodo_recupero = None
for i, acum in enumerate(flujo_caja_acumulado):
    if acum >= 0:
        if i > 0:
            # Interpolación para obtener el período exacto
            fc_anterior = flujo_caja_acumulado[i-1]
            fc_actual = flujo_caja_libre[i]
            fraccion = -fc_anterior / fc_actual
            periodo_recupero = i - 1 + fraccion
        else:
            periodo_recupero = 0
        break

if periodo_recupero is None:
    periodo_recupero = ANIOS  # No se recupera en el período analizado

# Período de recupero descontado
flujo_caja_descontado = [fc / (1 + TASA_DESCUENTO)**i for i, fc in enumerate(flujo_caja_libre)]
flujo_caja_descontado_acum = []
acum = 0
for fc in flujo_caja_descontado:
    acum += fc
    flujo_caja_descontado_acum.append(acum)

periodo_recupero_descontado = None
for i, acum in enumerate(flujo_caja_descontado_acum):
    if acum >= 0:
        if i > 0:
            fc_anterior = flujo_caja_descontado_acum[i-1]
            fc_actual = flujo_caja_descontado[i]
            fraccion = -fc_anterior / fc_actual
            periodo_recupero_descontado = i - 1 + fraccion
        else:
            periodo_recupero_descontado = 0
        break

if periodo_recupero_descontado is None:
    periodo_recupero_descontado = ANIOS

# ============================================================================
# CREAR EXCEL
# ============================================================================

print("Creando archivo Excel...")

wb = Workbook()
ws = wb.active
ws.title = "Flujo de Fondos"

# Estilos
header_fill = PatternFill(start_color="366092", end_color="366092", fill_type="solid")
header_font = Font(bold=True, color="FFFFFF", size=11)
subheader_fill = PatternFill(start_color="4472C4", end_color="4472C4", fill_type="solid")
subheader_font = Font(bold=True, color="FFFFFF", size=10)
total_fill = PatternFill(start_color="D9E1F2", end_color="D9E1F2", fill_type="solid")
total_font = Font(bold=True, size=10)
negative_font = Font(color="FF0000")
positive_font = Font(color="008000")

# Bordes
thin_border = Border(
    left=Side(style='thin'),
    right=Side(style='thin'),
    top=Side(style='thin'),
    bottom=Side(style='thin')
)

# ============================================================================
# ENCABEZADO
# ============================================================================

row = 1
ws.merge_cells(f'A{row}:M{row}')
ws[f'A{row}'] = "FLUJO DE FONDOS PROYECTADO"
ws[f'A{row}'].font = Font(bold=True, size=14)
ws[f'A{row}'].alignment = Alignment(horizontal='center')

row += 1
ws.merge_cells(f'A{row}:M{row}')
ws[f'A{row}'] = "Proyecto: Ensamblaje de Transformadores de Baja Potencia (Cu-Al)"
ws[f'A{row}'].font = Font(size=11)
ws[f'A{row}'].alignment = Alignment(horizontal='center')

row += 1
ws.merge_cells(f'A{row}:M{row}')
ws[f'A{row}'] = f"Ubicación: {UBICACION} | Tipo de Empresa: {TIPO_EMPRESA} | Integrantes: {INTEGRANTES}"
ws[f'A{row}'].font = Font(size=10)
ws[f'A{row}'].alignment = Alignment(horizontal='center')

row += 2

# ============================================================================
# TABLA PRINCIPAL
# ============================================================================

# Encabezados de años
ws[f'A{row}'] = "CONCEPTO"
ws[f'A{row}'].font = header_font
ws[f'A{row}'].fill = header_fill

for i, anio in enumerate(anios):
    col = chr(66 + i)  # B, C, D, ...
    ws[f'{col}{row}'] = f"Año {anio}"
    ws[f'{col}{row}'].font = header_font
    ws[f'{col}{row}'].fill = header_fill
    ws[f'{col}{row}'].alignment = Alignment(horizontal='center')

row += 1

# Función auxiliar para agregar fila
def agregar_fila(concepto, valores, es_total=False, es_subtotal=False, es_negativo=False):
    global row
    ws[f'A{row}'] = concepto
    
    if es_total:
        ws[f'A{row}'].font = total_font
        ws[f'A{row}'].fill = total_fill
    elif es_subtotal:
        ws[f'A{row}'].font = Font(bold=True, size=10)
        ws[f'A{row}'].fill = PatternFill(start_color="E7E6E6", end_color="E7E6E6", fill_type="solid")
    
    for i, valor in enumerate(valores):
        col = chr(66 + i)
        if valor != 0:
            ws[f'{col}{row}'] = valor
            ws[f'{col}{row}'].number_format = '#,##0.00'
            ws[f'{col}{row}'].alignment = Alignment(horizontal='right')
            
            if es_total or es_subtotal:
                ws[f'{col}{row}'].font = total_font
                ws[f'{col}{row}'].fill = total_fill if es_total else PatternFill(start_color="E7E6E6", end_color="E7E6E6", fill_type="solid")
            
            if es_negativo and valor < 0:
                ws[f'{col}{row}'].font = negative_font
            elif not es_negativo and valor > 0:
                ws[f'{col}{row}'].font = positive_font
        else:
            ws[f'{col}{row}'] = "-"
            ws[f'{col}{row}'].alignment = Alignment(horizontal='center')
    
    row += 1

# INGRESOS
agregar_fila("INGRESOS", ingresos_totales, es_total=True)
agregar_fila("  Ventas de transformadores (unidades)", unidades_vendidas)
agregar_fila("  Ventas de transformadores (USD)", ventas_transformadores)
agregar_fila("  Servicios de reparación", servicios_reparacion)
agregar_fila("  Otros ingresos", otros_ingresos)
row += 1

# COSTOS DE PRODUCCIÓN
agregar_fila("COSTOS DE PRODUCCIÓN", costos_produccion_total, es_total=True, es_negativo=True)
agregar_fila("  Materia prima", costos_materia_prima, es_negativo=True)
agregar_fila("  Energía eléctrica", costos_energia, es_negativo=True)
agregar_fila("  Mantenimiento y herramientas", costos_mantenimiento, es_negativo=True)
agregar_fila("  Otros costos de producción", otros_costos_produccion, es_negativo=True)
agregar_fila("  Mano de obra (empleados)", empleados_por_anio)
agregar_fila("  Mano de obra (costo anual)", costo_mo_anual, es_negativo=True)
agregar_fila("  Reservas por fallo de personal", reservas_personal, es_negativo=True)
row += 1

# GASTOS DE COMERCIALIZACIÓN
agregar_fila("GASTOS DE COMERCIALIZACIÓN", gastos_comercializacion, es_total=True, es_negativo=True)
agregar_fila("  Comisiones de venta (4%)", comisiones_venta, es_negativo=True)
agregar_fila("  Publicidad y marketing (2%)", gastos_marketing, es_negativo=True)
agregar_fila("  Embalaje y logística", costos_embalaje, es_negativo=True)
row += 1

# GASTOS DE ADMINISTRACIÓN
agregar_fila("GASTOS DE ADMINISTRACIÓN", gastos_administracion, es_total=True, es_negativo=True)
agregar_fila("  Honorarios profesionales", honorarios, es_negativo=True)
agregar_fila("  Alquiler de local", alquiler, es_negativo=True)
agregar_fila("  Servicios (internet, teléfono)", servicios, es_negativo=True)
agregar_fila("  Materiales de oficina", materiales_oficina, es_negativo=True)
agregar_fila("  Seguros", seguros, es_negativo=True)
row += 1

# EBITDA
agregar_fila("EBITDA", ebitda, es_subtotal=True)
row += 1

# DEPRECIACIONES
agregar_fila("DEPRECIACIONES", depreciacion_total, es_total=True, es_negativo=True)
for activo, dep_anual in depreciaciones_anuales.items():
    vida_util = vidas_utiles[activo]
    valores_dep = [0] + [dep_anual if i <= vida_util else 0 for i in range(1, ANIOS + 1)]
    agregar_fila(f"  {activo}", valores_dep, es_negativo=True)
row += 1

# EBIT
agregar_fila("EBIT (Resultado Operativo)", ebit, es_subtotal=True)
row += 1

# GASTOS FINANCIEROS
agregar_fila("GASTOS FINANCIEROS (Intereses)", intereses_deuda, es_total=True, es_negativo=True)
row += 1

# RESULTADO ANTES DE IMPUESTOS
agregar_fila("RESULTADO ANTES DE IMPUESTOS", resultado_antes_impuestos, es_subtotal=True)
row += 1

# IMPUESTO A LAS GANANCIAS
agregar_fila(f"IMPUESTO A LAS GANANCIAS ({int(TASA_IMPUESTO_GANANCIAS*100)}%)", 
             impuesto_ganancias, es_total=True, es_negativo=True)
row += 1

# RESULTADO NETO
agregar_fila("RESULTADO NETO", resultado_neto, es_total=True)
row += 2

# ============================================================================
# FLUJO DE CAJA
# ============================================================================

agregar_fila("FLUJO DE CAJA OPERATIVO", flujo_caja_operativo, es_subtotal=True)
agregar_fila("  Resultado neto", resultado_neto)
agregar_fila("  + Depreciaciones", depreciacion_total)
row += 1

agregar_fila("FLUJO DE CAJA DE INVERSIÓN", flujo_caja_inversion, es_subtotal=True, es_negativo=True)
agregar_fila("  Inversión inicial", [-inversion_inicial] + [0] * ANIOS, es_negativo=True)
agregar_fila("  Recupero capital de trabajo", [0] * ANIOS + [inversiones['Capital de trabajo']])
row += 1

agregar_fila("FLUJO DE CAJA DE FINANCIAMIENTO", flujo_caja_financiamiento, es_subtotal=True)
agregar_fila("  Ingreso por créditos", [flujo_caja_financiamiento[0]] + [0] * ANIOS)
agregar_fila("  Amortización de deuda", [0] + [-a for a in amortizacion_deuda[1:]], es_negativo=True)
row += 1

agregar_fila("FLUJO DE CAJA LIBRE", flujo_caja_libre, es_total=True)
agregar_fila("FLUJO DE CAJA ACUMULADO", flujo_caja_acumulado, es_total=True)
row += 2

# ============================================================================
# INVERSIONES DETALLE
# ============================================================================

ws.merge_cells(f'A{row}:M{row}')
ws[f'A{row}'] = "DETALLE DE INVERSIONES INICIALES"
ws[f'A{row}'].font = Font(bold=True, size=12)
ws[f'A{row}'].fill = subheader_fill
row += 1

for concepto, monto in inversiones.items():
    ws[f'A{row}'] = f"  {concepto}"
    ws[f'B{row}'] = monto
    ws[f'B{row}'].number_format = '#,##0.00'
    row += 1

ws[f'A{row}'] = "TOTAL INVERSIÓN INICIAL"
ws[f'A{row}'].font = total_font
ws[f'B{row}'] = inversion_inicial
ws[f'B{row}'].number_format = '#,##0.00'
ws[f'B{row}'].font = total_font
row += 2

# ============================================================================
# FINANCIAMIENTO DETALLE
# ============================================================================

ws.merge_cells(f'A{row}:M{row}')
ws[f'A{row}'] = "DETALLE DE FINANCIAMIENTO"
ws[f'A{row}'].font = Font(bold=True, size=12)
ws[f'A{row}'].fill = subheader_fill
row += 1

for i, credito in enumerate(CREDITOS, 1):
    ws[f'A{row}'] = f"Crédito {i}: {credito['nombre']}"
    ws[f'A{row}'].font = Font(bold=True)
    row += 1
    
    ws[f'A{row}'] = "  Monto"
    ws[f'B{row}'] = credito['monto_usd']
    ws[f'B{row}'].number_format = '#,##0.00'
    ws[f'C{row}'] = "USD"
    row += 1
    
    ws[f'A{row}'] = "  Tasa anual"
    ws[f'B{row}'] = credito['tasa_anual']
    ws[f'B{row}'].number_format = '0.00%'
    row += 1
    
    ws[f'A{row}'] = "  Plazo"
    ws[f'B{row}'] = credito['plazo_meses']
    ws[f'C{row}'] = "meses"
    row += 1
    
    ws[f'A{row}'] = "  Período de gracia"
    ws[f'B{row}'] = credito['periodo_gracia']
    ws[f'C{row}'] = "meses"
    row += 2

ws[f'A{row}'] = "TOTAL FINANCIAMIENTO"
ws[f'A{row}'].font = total_font
ws[f'B{row}'] = sum([c['monto_usd'] for c in CREDITOS])
ws[f'B{row}'].number_format = '#,##0.00'
ws[f'B{row}'].font = total_font
ws[f'C{row}'] = "USD"
row += 2

# ============================================================================
# INDICADORES FINANCIEROS
# ============================================================================

ws.merge_cells(f'A{row}:M{row}')
ws[f'A{row}'] = "INDICADORES FINANCIEROS"
ws[f'A{row}'].font = Font(bold=True, size=12)
ws[f'A{row}'].fill = subheader_fill
row += 1

ws[f'A{row}'] = "VAN (Valor Actual Neto)"
ws[f'B{row}'] = van
ws[f'B{row}'].number_format = '#,##0.00'
ws[f'C{row}'] = "USD"
if van > 0:
    ws[f'B{row}'].font = positive_font
    ws[f'D{row}'] = "✓ Proyecto viable"
    ws[f'D{row}'].font = positive_font
else:
    ws[f'B{row}'].font = negative_font
    ws[f'D{row}'] = "✗ Proyecto no viable"
    ws[f'D{row}'].font = negative_font
row += 1

ws[f'A{row}'] = "TIR (Tasa Interna de Retorno)"
ws[f'B{row}'] = tir
ws[f'B{row}'].number_format = '0.00%'
if tir > TASA_DESCUENTO:
    ws[f'B{row}'].font = positive_font
    ws[f'D{row}'] = f"✓ TIR > Tasa de descuento ({TASA_DESCUENTO:.1%})"
    ws[f'D{row}'].font = positive_font
else:
    ws[f'B{row}'].font = negative_font
    ws[f'D{row}'] = f"✗ TIR < Tasa de descuento ({TASA_DESCUENTO:.1%})"
    ws[f'D{row}'].font = negative_font
row += 1

ws[f'A{row}'] = "Período de Recupero (Payback)"
ws[f'B{row}'] = periodo_recupero
ws[f'B{row}'].number_format = '0.00'
ws[f'C{row}'] = "años"
if periodo_recupero <= 5:
    ws[f'B{row}'].font = positive_font
    ws[f'D{row}'] = "✓ Recupero en tiempo razonable"
    ws[f'D{row}'].font = positive_font
else:
    ws[f'B{row}'].font = Font(color="FF8C00")
    ws[f'D{row}'] = "⚠ Recupero prolongado"
    ws[f'D{row}'].font = Font(color="FF8C00")
row += 1

ws[f'A{row}'] = "Período de Recupero Descontado"
ws[f'B{row}'] = periodo_recupero_descontado
ws[f'B{row}'].number_format = '0.00'
ws[f'C{row}'] = "años"
row += 1

ws[f'A{row}'] = "Tasa de Descuento (WACC)"
ws[f'B{row}'] = TASA_DESCUENTO
ws[f'B{row}'].number_format = '0.00%'
row += 2

# ============================================================================
# NOTAS Y SUPUESTOS
# ============================================================================

ws.merge_cells(f'A{row}:M{row}')
ws[f'A{row}'] = "SUPUESTOS Y CONSIDERACIONES"
ws[f'A{row}'].font = Font(bold=True, size=12)
ws[f'A{row}'].fill = subheader_fill
row += 1

notas = [
    f"• Producción inicial: {PRODUCCION_ANUAL_INICIAL} transformadores/año",
    f"• Empleados iniciales: {EMPLEADOS_INICIAL} operarios bajo convenio UOM",
    f"• Salario mensual: ARS {SALARIO_MENSUAL_ARS:,.0f} (~USD {SALARIO_MENSUAL_USD})",
    f"• Tipo de cambio estimado: ARS {TIPO_CAMBIO}/USD",
    f"• Impuesto a las ganancias: {int(TASA_IMPUESTO_GANANCIAS*100)}% (S.A.S.)",
    f"• Inflación anual estimada: {int(INFLACION_ANUAL*100)}%",
    "• Cable de aleación Cu-Al fabricado por terceros",
    "• Materiales (núcleos, chapas, aislantes) comprados a proveedores",
    "• Local en alquiler (no se compra terreno ni edificio)",
    "• Depreciaciones calculadas según vida útil de cada activo",
    f"• Financiamiento total: USD {sum([c['monto_usd'] for c in CREDITOS]):,.0f} en {len(CREDITOS)} créditos",
    "• Sistema de amortización: Francés con período de gracia",
    "• Proyección a 10 años con tasas de crecimiento variables",
]

for nota in notas:
    ws[f'A{row}'] = nota
    ws[f'A{row}'].font = Font(size=9)
    row += 1

# Ajustar anchos de columna
ws.column_dimensions['A'].width = 40
for i in range(ANIOS + 1):
    col = chr(66 + i)
    ws.column_dimensions[col].width = 12

# Guardar archivo
output_file = '/vercel/sandbox/Flujo_Fondos_Transformadores_COMPLETO.xlsx'
wb.save(output_file)

print(f"\n{'='*80}")
print(f"ARCHIVO CREADO EXITOSAMENTE: {output_file}")
print(f"{'='*80}\n")

# ============================================================================
# RESUMEN EN CONSOLA
# ============================================================================

print("RESUMEN DEL PROYECTO")
print("=" * 80)
print(f"Inversión Inicial Total: USD {inversion_inicial:,.2f}")
print(f"Financiamiento por Créditos: USD {sum([c['monto_usd'] for c in CREDITOS]):,.2f}")
print(f"Aporte Propio Necesario: USD {inversion_inicial - sum([c['monto_usd'] for c in CREDITOS]):,.2f}")
print()
print("INDICADORES FINANCIEROS")
print("-" * 80)
print(f"VAN (Valor Actual Neto): USD {van:,.2f}")
print(f"TIR (Tasa Interna de Retorno): {tir:.2%}")
print(f"Período de Recupero: {periodo_recupero:.2f} años")
print(f"Período de Recupero Descontado: {periodo_recupero_descontado:.2f} años")
print()
print("VIABILIDAD DEL PROYECTO")
print("-" * 80)
if van > 0 and tir > TASA_DESCUENTO:
    print("✓ El proyecto ES VIABLE financieramente")
    print(f"  - El VAN es positivo (USD {van:,.2f})")
    print(f"  - La TIR ({tir:.2%}) supera la tasa de descuento ({TASA_DESCUENTO:.1%})")
    print(f"  - Se recupera la inversión en {periodo_recupero:.1f} años")
else:
    print("✗ El proyecto presenta desafíos de viabilidad")
    if van <= 0:
        print(f"  - El VAN es negativo o cero (USD {van:,.2f})")
    if tir <= TASA_DESCUENTO:
        print(f"  - La TIR ({tir:.2%}) no supera la tasa de descuento ({TASA_DESCUENTO:.1%})")

print()
print("FINANCIAMIENTO")
print("-" * 80)
for i, credito in enumerate(CREDITOS, 1):
    print(f"Crédito {i}: {credito['nombre']}")
    print(f"  Monto: USD {credito['monto_usd']:,.2f}")
    print(f"  Tasa: {credito['tasa_anual']:.1%} anual")
    print(f"  Plazo: {credito['plazo_meses']} meses ({credito['plazo_meses']//12} años)")
    print(f"  Gracia: {credito['periodo_gracia']} meses")
    print()

print("=" * 80)
print("Archivo Excel generado con éxito!")
print("=" * 80)
