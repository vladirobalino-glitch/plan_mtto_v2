# -*- coding: utf-8 -*-
"""
Uso (linea de comandos, opcional -- para uso normal ver Iniciar_Dashboard.bat):
    python generar_dashboard.py IW37N_WK36.xlsx [IW37N_WK37.xlsx ...] -o dashboard.html
"""
import argparse
import os
import sys

sys.path.insert(0, os.path.dirname(os.path.abspath(__file__)))
from core import run_pipeline, aggregate_detallado, load_capacidad, validar_capacidad
from report import build_html
from excel_report import build_workbook
from enviar_correo import load_config_correo, enviar_reporte_por_correo


def main():
    ap = argparse.ArgumentParser(description="Genera el dashboard de mantenimiento desde exports IW37N.")
    ap.add_argument("archivos", nargs="+", help="Uno o mas archivos IW37N (.xlsx o .csv)")
    ap.add_argument("-o", "--salida", default="dashboard.html", help="Archivo HTML de salida")
    ap.add_argument("--excel", default=None, help="Archivo XLSX de salida (por defecto: mismo nombre que -o, con .xlsx)")
    ap.add_argument("--titulo", default="Dashboard Mantenimiento", help="Titulo del reporte")
    ap.add_argument(
        "--semana", action="append", dest="semanas",
        help="Codigo(s) de semana a trabajar, ej. --semana 2026WK37 (repetible). "
             "Si no se indica, se usan TODAS las semanas encontradas en los archivos.",
    )
    ap.add_argument(
        "--capacidad", dest="capacidad",
        help="Archivo JSON con las HH disponibles por especialidad y semana.",
    )
    ap.add_argument(
        "--correo", dest="correo",
        help="Archivo JSON con la configuracion SMTP (ver config_correo_ejemplo.json). "
             "Si se indica, envia el HTML y el Excel por correo automaticamente al terminar.",
    )
    args = ap.parse_args()

    for f in args.archivos:
        if not os.path.isfile(f):
            print(f"ERROR: no se encontro el archivo '{f}'", file=sys.stderr)
            sys.exit(1)

    print(f"Procesando {len(args.archivos)} archivo(s)...")
    try:
        wwk, agg = run_pipeline(args.archivos, semanas_filtro=args.semanas)
        agg = aggregate_detallado(wwk)
    except ValueError as e:
        print(f"ERROR: {e}", file=sys.stderr)
        sys.exit(1)

    print(f"  Filas validas: {agg['n_filas']}")
    print(f"  Semanas trabajadas: {', '.join(agg['semanas'])}")
    print(f"  Total HH: {agg['suma_total']:,.1f}")

    capacidad = load_capacidad(args.capacidad) if args.capacidad else None
    validacion = validar_capacidad(agg, capacidad)

    html_out = build_html(agg, wwk, titulo=args.titulo, validacion=validacion)
    with open(args.salida, "w", encoding="utf-8") as f:
        f.write(html_out)
    print(f"Dashboard HTML generado: {args.salida}")

    excel_out = args.excel or (os.path.splitext(args.salida)[0] + ".xlsx")
    build_workbook(agg, validacion, capacidad, excel_out)
    print(f"Reporte Excel generado: {excel_out}")

    if args.correo:
        print("Enviando por correo...")
        config = load_config_correo(args.correo)
        asunto = f"{args.titulo} -- {', '.join(agg['semanas'])}"
        cuerpo = (
            f"Reporte generado automaticamente.\n\n"
            f"Semanas: {', '.join(agg['semanas'])}\n"
            f"Total HH: {agg['suma_total']:,.1f}\n"
            f"Filas procesadas: {agg['n_filas']}\n\n"
            f"Se adjunta el dashboard (HTML) y el reporte Excel."
        )
        try:
            enviar_reporte_por_correo(config, asunto, cuerpo, [args.salida, excel_out])
            print(f"Correo enviado a: {', '.join(config['destinatarios'])}")
        except Exception as e:
            print(f"ERROR al enviar el correo: {e}", file=sys.stderr)
            sys.exit(1)


if __name__ == "__main__":
    main()
