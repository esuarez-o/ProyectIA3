"""
RPA SIMPLIFICADO DE VENTAS
Automatización de análisis de datos de ventas desde Excel
"""

import pandas as pd
import matplotlib.pyplot as plt
import pywhatkit as kit
import os
from datetime import datetime
import warnings

# Ignorar advertencias
warnings.filterwarnings('ignore')

# Configuración
RUTA_EXCEL = "Data/Ventas - Fundamentos.xlsx"
HOJA_VENTAS = "VENTAS"
CARPETA_REPORTES = "reportes"
IGV = 0.16  # 16%

def cargar_datos():
    """
    Cargar datos desde archivo Excel
    """
    try:
        print("Cargando datos desde Excel...")
        df = pd.read_excel(RUTA_EXCEL, sheet_name=HOJA_VENTAS, engine='openpyxl')
        
        # Convertir fecha a datetime
        df['Fecha'] = pd.to_datetime(df['Fecha'], errors='coerce')
        
        # Limpiar datos nulos en columnas clave
        df = df.dropna(subset=['Precio Venta sin IGV', 'Precio Venta Real'])
        
        print(f"Datos cargados: {len(df)} registros")
        return df
        
    except FileNotFoundError:
        print(f"Error: No se encuentra el archivo {RUTA_EXCEL}")
        return None
    except Exception as e:
        print(f"Error al cargar datos: {e}")
        return None

def total_ventas(df):
    """
    Calcular total de ventas
    """
    return df['Precio Venta Real'].sum()

def ventas_por_sede(df):
    """
    Calcular ventas totales por sede
    """
    return df.groupby('Sede')['Precio Venta Real'].sum().sort_values(ascending=False)

def top_3_vendedores(df):
    """
    Obtener top 3 vendedores por monto total de ventas
    """
    return df.groupby('Vendedor')['Precio Venta Real'].sum().sort_values(ascending=False).head(3)

def conteo_transacciones(df):
    """
    Contar número total de transacciones
    """
    return len(df)

def graficar_ventas_sede(df):
    """
    Crear gráfico de barras verticales de ventas por sede
    """
    ventas_sede = ventas_por_sede(df)
    
    plt.figure(figsize=(10, 6))
    bars = plt.bar(ventas_sede.index, ventas_sede.values, color='steelblue')
    
    plt.title('Ventas por Sede', fontsize=16, fontweight='bold')
    plt.xlabel('Sede', fontsize=12)
    plt.ylabel('Monto Total (S/)', fontsize=12)
    plt.xticks(rotation=45)
    
    # Agregar valores en las barras
    for bar in bars:
        height = bar.get_height()
        plt.text(bar.get_x() + bar.get_width()/2., height,
                f'S/. {height:,.0f}',
                ha='center', va='bottom')
    
    plt.tight_layout()
    plt.savefig(f'{CARPETA_REPORTES}/ventas_sede.png', dpi=300, bbox_inches='tight')
    plt.close()

def graficar_top_vendedores(df):
    """
    Crear gráfico de barras horizontales de top 3 vendedores
    """
    top_vendedores = top_3_vendedores(df)
    
    plt.figure(figsize=(10, 6))
    bars = plt.barh(top_vendedores.index, top_vendedores.values, color='forestgreen')
    
    plt.title('Top 3 Vendedores por Ventas', fontsize=16, fontweight='bold')
    plt.xlabel('Monto Total de Ventas (S/)', fontsize=12)
    plt.ylabel('Vendedor', fontsize=12)
    
    # Agregar valores en las barras
    for i, bar in enumerate(bars):
        width = bar.get_width()
        plt.text(width, bar.get_y() + bar.get_height()/2.,
                f'S/. {width:,.0f}',
                ha='left', va='center')
    
    plt.tight_layout()
    plt.savefig(f'{CARPETA_REPORTES}/top_vendedores.png', dpi=300, bbox_inches='tight')
    plt.close()

def graficar_resumen_ventas(df):
    """
    Crear dashboard 2x1 con gráfico circular de sedes y métricas clave
    """
    fig, (ax1, ax2) = plt.subplots(2, 1, figsize=(12, 10))
    
    # Gráfico circular de ventas por sede
    ventas_sede = ventas_por_sede(df)
    colors = ['#FF9999', '#66B2FF', '#99FF99', '#FFCC99', '#FF99CC']
    
    ax1.pie(ventas_sede.values, labels=ventas_sede.index, autopct='%1.1f%%', 
            colors=colors[:len(ventas_sede)], startangle=90)
    ax1.set_title('Distribución de Ventas por Sede', fontsize=14, fontweight='bold')
    
    # Métricas clave
    total = total_ventas(df)
    promedio = df['Precio Venta Real'].mean()
    transacciones = conteo_transacciones(df)
    
    ax2.axis('off')
    metricas_text = f"""
MÉTRICAS CLAVE DE VENTAS

Total Ventas: S/. {total:,.2f}
Venta Promedio: S/. {promedio:,.2f}
Total Transacciones: {transacciones:,}
Fecha Actual: {datetime.now().strftime('%d/%m/%Y %H:%M')}

Top Vendedores:
{chr(10).join([f"{i+1}. {vendedor}: S/. {monto:,.2f}" 
               for i, (vendedor, monto) in enumerate(top_3_vendedores(df).items())])}
    """
    
    ax2.text(0.1, 0.9, metricas_text, transform=ax2.transAxes, fontsize=12,
             verticalalignment='top', fontfamily='monospace',
             bbox=dict(boxstyle='round', facecolor='lightgray', alpha=0.8))
    
    plt.tight_layout()
    plt.savefig(f'{CARPETA_REPORTES}/resumen_ventas.png', dpi=300, bbox_inches='tight')
    plt.close()

def generar_reporte(df):
    """
    Generar reporte de texto simple con todos los cálculos
    """
    total = total_ventas(df)
    ventas_sede = ventas_por_sede(df)
    vendedores = top_3_vendedores(df)
    transacciones = conteo_transacciones(df)
    
    reporte = f"""
=====================================
REPORTE SIMPLIFICADO DE VENTAS
=====================================
Fecha y Hora: {datetime.now().strftime('%d/%m/%Y %H:%M:%S')}

RESUMEN GENERAL
---------------
Total de Ventas: S/. {total:,.2f}
Total de Transacciones: {transacciones:,}
Venta Promedio: S/. {total/transacciones:,.2f}

VENTAS POR SEDE
---------------
{chr(10).join([f"{sede}: S/. {monto:,.2f}" for sede, monto in ventas_sede.items()])}

TOP 3 VENDEDORES
----------------
{chr(10).join([f"{i+1}. {vendedor}: S/. {monto:,.2f}" 
               for i, (vendedor, monto) in enumerate(vendedores.items())])}

RESUMEN FINANCIERO
------------------
- Ingresos Totales: S/. {total:,.2f}
- Transacciones Procesadas: {transacciones:,}
- Rendimiento por Transacción: S/. {total/transacciones:,.2f}
- IGV Aplicado: {IGV*100}%

=====================================
Reporte generado automáticamente
=====================================
    """
    
    return reporte

def enviar_reporte(reporte_texto, numero_whatsapp=None):
    """
    Enviar reporte por WhatsApp (opcional)
    """
    if not numero_whatsapp:
        print("Omitiendo envío por WhatsApp...")
        return False
    
    try:
        print("Enviando reporte por WhatsApp...")
        # Guardar reporte en archivo por si falla el envío
        ruta_reporte = f"{CARPETA_REPORTES}/reporte_{datetime.now().strftime('%Y%m%d_%H%M%S')}.txt"
        with open(ruta_reporte, 'w', encoding='utf-8') as f:
            f.write(reporte_texto)
        
        # Enviar por WhatsApp
        kit.sendwhatmsg_instantly(numero_whatsapp, reporte_texto)
        print("Reporte enviado exitosamente!")
        return True
        
    except Exception as e:
        print(f"Error al enviar reporte: {e}")
        print(f"Reporte guardado en: {ruta_reporte}")
        return False

def main():
    """
    Función principal que ejecuta todo el proceso RPA
    """
    print("=" * 50)
    print("RPA SIMPLIFICADO DE ANÁLISIS DE VENTAS")
    print("=" * 50)
    
    # Crear carpeta de reportes si no existe
    os.makedirs(CARPETA_REPORTES, exist_ok=True)
    
    # 1. Cargar datos
    print("1. Cargando datos... ")
    df = cargar_datos()
    if df is None:
        print("No se pudo continuar con el proceso.")
        return
    
    # 2. Realizar cálculos
    print("2. Realizando cálculos... ")
    total = total_ventas(df)
    print(f"   Total ventas: S/. {total:,.2f}")
    
    # 3. Generar gráficos
    print("3. Generando gráficos... ")
    try:
        graficar_ventas_sede(df)
        graficar_top_vendedores(df)
        graficar_resumen_ventas(df)
        print("   Gráficos generados exitosamente")
    except Exception as e:
        print(f"   Error en gráficos: {e}")
    
    # 4. Generar reporte
    print("4. Generando reporte... ")
    reporte = generar_reporte(df)
    
    # 5. Enviar reporte
    print("5. Enviando reporte... ")
    numero_whatsapp = input("Ingrese número de WhatsApp (con código + país) o Enter para omitir: ").strip()
    
    if numero_whatsapp:
        enviar_reporte(reporte, numero_whatsapp)
    else:
        # Guardar reporte en archivo
        ruta_reporte = f"{CARPETA_REPORTES}/reporte_{datetime.now().strftime('%Y%m%d_%H%M%S')}.txt"
        with open(ruta_reporte, 'w', encoding='utf-8') as f:
            f.write(reporte)
        print(f"Reporte guardado en: {ruta_reporte}")
    
    print("\n" + "=" * 50)
    print("PROCESO COMPLETADO EXITOSAMENTE")
    print(f"Reportes generados en carpeta: {CARPETA_REPORTES}")
    print("=" * 50)

if __name__ == "__main__":
    main()
