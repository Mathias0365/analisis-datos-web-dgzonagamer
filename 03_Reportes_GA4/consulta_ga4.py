import argparse
import sys
from pathlib import Path

import pandas as pd
from google.analytics.data_v1beta import BetaAnalyticsDataClient
from google.analytics.data_v1beta.types import (
    DateRange,
    Dimension,
    Metric,
    RunReportRequest,
)

PROPERTY_ID = "536370367"

ALL_METRICS = [
    "totalUsers",
    "newUsers",
    "sessions",
    "engagedSessions",
    "screenPageViews",
    "engagementRate",
    "bounceRate",
    "averageSessionDuration",
    "conversions",
    "totalRevenue",
]

DIMENSIONS = [
    "date",
    "sourceMedium",
    "deviceCategory",
    "country",
    "pagePath",
    "sessionDefaultChannelGroup",
]

SOURCE_MEDIUM_METRICS = [
    "totalUsers",
    "sessions",
    "engagedSessions",
    "engagementRate",
    "bounceRate",
    "conversions",
    "totalRevenue",
]

START_DATE = "2026-05-05"
END_DATE = "2026-07-17"


def run_report(credentials_file: str, start: str, end: str, dimension: str):
    client = BetaAnalyticsDataClient.from_service_account_file(credentials_file)
    request = RunReportRequest(
        property=f"properties/{PROPERTY_ID}",
        date_ranges=[DateRange(start_date=start, end_date=end)],
        dimensions=[Dimension(name=dimension)],
        metrics=[Metric(name=m) for m in ALL_METRICS],
    )
    response = client.run_report(request)
    rows = []
    for row in response.rows:
        row_data = {
            d.name: v.value
            for d, v in zip(response.dimension_headers, row.dimension_values)
        }
        for m, value in zip(response.metric_headers, row.metric_values):
            row_data[m.name] = value.value
        rows.append(row_data)
    return pd.DataFrame(rows)


def main():
    parser = argparse.ArgumentParser(
        description="Consulta la Google Analytics Data API (GA4)"
    )
    parser.add_argument(
        "credenciales",
        type=str,
        help="Ruta al archivo JSON de la cuenta de servicio",
    )
    parser.add_argument(
        "--dimension",
        default="all",
        help="Dimensión de la consulta (date, sourceMedium, deviceCategory, "
        "country, pagePath, sessionDefaultChannelGroup o all)",
    )
    parser.add_argument(
        "--inicio",
        default=START_DATE,
        help=f"Fecha inicio (YYYY-MM-DD), default {START_DATE}",
    )
    parser.add_argument(
        "--fin",
        default=END_DATE,
        help=f"Fecha fin (YYYY-MM-DD), default {END_DATE}",
    )
    parser.add_argument(
        "--salida",
        help="Archivo Excel de salida (.xlsx). Si se omite, imprime en consola",
    )
    args = parser.parse_args()

    if not Path(args.credenciales).exists():
        sys.exit(
            f"No existe el archivo: {args.credenciales}. "
            "Pon el JSON de la cuenta de servicio en esta carpeta."
        )

    if args.dimension != "all":
        if args.dimension not in DIMENSIONS:
            sys.exit(
                f"Dimensión inválida: {args.dimension}. Válidas: "
                f"{', '.join(DIMENSIONS)} o all"
            )
        df = run_report(args.credenciales, args.inicio, args.fin, args.dimension)
        if args.salida:
            df.to_excel(args.salida, index=False)
            print(f"Datos guardados en: {args.salida} ({len(df)} filas)")
        else:
            pd.set_option("display.max_rows", None)
            pd.set_option("display.max_columns", None)
            pd.set_option("display.width", 200)
            print(df.to_string(index=False))
        return

    client = BetaAnalyticsDataClient.from_service_account_file(args.credenciales)
    workbook_path = args.salida or "reporte_ga4.xlsx"
    with pd.ExcelWriter(workbook_path) as writer:
        for dim in DIMENSIONS:
            metrics = (
                SOURCE_MEDIUM_METRICS if dim == "sourceMedium" else ALL_METRICS
            )
            request = RunReportRequest(
                property=f"properties/{PROPERTY_ID}",
                date_ranges=[
                    DateRange(start_date=args.inicio, end_date=args.fin)
                ],
                dimensions=[Dimension(name=dim)],
                metrics=[Metric(name=m) for m in metrics],
            )
            response = client.run_report(request)
            rows = []
            for row in response.rows:
                row_data = {
                    d.name: v.value
                    for d, v in zip(
                        response.dimension_headers, row.dimension_values
                    )
                }
                for m, value in zip(response.metric_headers, row.metric_values):
                    row_data[m.name] = value.value
                rows.append(row_data)
            df = pd.DataFrame(rows)
            df.to_excel(writer, sheet_name=dim[:31], index=False)
            print(f"Pestaña '{dim}': {len(df)} filas")
    print(f"Reporte completo guardado en: {workbook_path}")


if __name__ == "__main__":
    main()
