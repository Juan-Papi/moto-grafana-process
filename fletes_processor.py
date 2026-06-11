"""
Llena las columnas FLETE y FLETE FEE del excel de Cobro-Comercio usando los
logs exportados de Grafana (CSV).

Uso:
    python fletes_processor.py <excel.xlsx> <grafana1.csv> [grafana2.csv ...] [--output salida.xlsx] [--dsp CARTWHEEL]

Logica por DSP (ver problema.txt):

  CARTWHEEL:
    - Buscar en los logs registros con project == "CARTWHEEL", message == "order:get"
      y type == "external" cuyo data.pickup.external_pickup_id tenga el formato
      "CW-{ID_TCC}-..." con ID_TCC == ID TCC.
    - data.driver.dsp.name -> FLETE
    - data.dsp.delivery_fee -> FLETE FEE

  FIRST_DELIVERY:
    - Buscar en los logs registros del project == "FIRST_DELIVERY" con
      message == "order:create" o message == "order:get" cuyo order_id
      coincida con ID TCC.
    - dsps_name -> FLETE
    - dsps_delivery_fee -> FLETE FEE
"""

import argparse
import json
import re
from collections import defaultdict

import openpyxl
import pandas as pd

CW_EXTERNAL_PICKUP_ID = re.compile(r"^CW-(\d+)-")

REQUIRED_COLUMNS = ["ID TCC", "DATE", "DSP", "FLETE", "FLETE FEE"]


def find_columns(ws):
    """Ubica el indice de columna (1-indexado) de cada columna requerida segun la fila 1."""
    columns = {}
    for col in range(1, ws.max_column + 1):
        header = ws.cell(row=1, column=col).value
        if header in REQUIRED_COLUMNS:
            columns[header] = col

    missing = [name for name in REQUIRED_COLUMNS if name not in columns]
    if missing:
        raise ValueError(f"No se encontraron las columnas: {', '.join(missing)}")
    return columns

DSP_RULES = {
    "CARTWHEEL": {
        "filters": [
            {"project": "CARTWHEEL", "message": "order:get", "type": "external"},
        ],
        "flete_path": ["data", "driver", "dsp", "name"],
        "flete_fee_path": ["data", "dsp", "delivery_fee"],
    },
    "FIRST_DELIVERY": {
        "filters": [
            {"project": "FIRST_DELIVERY", "message": "order:create"},
            {"project": "FIRST_DELIVERY", "message": "order:get"},
        ],
        "flete_field": "dsps_name",
        "flete_fee_field": "dsps_delivery_fee",
    },
}


def find_all(obj, key):
    """Busca recursivamente todas las apariciones de `key` en un objeto JSON."""
    results = []
    if isinstance(obj, dict):
        for k, v in obj.items():
            if k == key:
                results.append(v)
            results.extend(find_all(v, key))
    elif isinstance(obj, list):
        for item in obj:
            results.extend(find_all(item, key))
    return results


def find_first(obj, key):
    for value in find_all(obj, key):
        if value is not None:
            return value
    return None


def get_path(obj, path):
    """Sigue una ruta exacta de claves anidadas, ej. ["data", "dsp", "delivery_fee"]."""
    cur = obj
    for key in path:
        if isinstance(cur, dict) and key in cur:
            cur = cur[key]
        else:
            return None
    return cur


def get_order_id_candidates(obj):
    """IDs de pedido (ID TCC) que pueden encontrarse en un registro de log."""
    candidates = set()
    if not isinstance(obj, dict):
        return candidates

    request = obj.get("request")
    if isinstance(request, dict) and "id" in request:
        rid = request["id"]
        if not isinstance(rid, (dict, list)):
            candidates.add(str(rid))

    for key in ("order_id", "orderId", "external_order_id"):
        for value in find_all(obj, key):
            if value is not None and not isinstance(value, (dict, list)):
                candidates.add(str(value))

    for value in find_all(obj, "external_pickup_id"):
        if isinstance(value, str):
            m = CW_EXTERNAL_PICKUP_ID.match(value)
            if m:
                candidates.add(m.group(1))

    return candidates


def load_logs(csv_paths):
    records = []
    seen_ids = set()
    for path in csv_paths:
        df = pd.read_csv(path, low_memory=False)
        for _, row in df.iterrows():
            row_id = row.get("id")
            if row_id is not None and row_id in seen_ids:
                continue
            seen_ids.add(row_id)

            line = row.get("Line")
            if not isinstance(line, str):
                continue
            try:
                obj = json.loads(line)
            except json.JSONDecodeError:
                continue

            time_str = str(row.get("Time", ""))
            records.append({
                "obj": obj,
                "time": time_str,
                "date": time_str.split(" ")[0] if time_str else "",
                "message": obj.get("message"),
                "type": obj.get("type"),
                "project": obj.get("project"),
                "order_ids": get_order_id_candidates(obj),
            })
    return records


def build_index(records):
    index = defaultdict(list)
    for rec in records:
        for order_id in rec["order_ids"]:
            index[order_id].append(rec)
    return index


def record_matches_filter(rec, filt):
    return all(rec.get(field) == expected for field, expected in filt.items())


def record_matches_rule(rec, rule):
    return any(record_matches_filter(rec, filt) for filt in rule["filters"])


def describe_filters(rule):
    return " | ".join(
        ", ".join(f"{k}={v}" for k, v in filt.items()) for filt in rule["filters"]
    )


def extract_flete(index, order_id, dsp):
    rule = DSP_RULES.get(dsp)
    if rule is None:
        return None, None, f"DSP '{dsp}' sin regla configurada"

    matches = [rec for rec in index.get(str(order_id), []) if record_matches_rule(rec, rule)]
    if not matches:
        return None, None, f"Sin logs ({describe_filters(rule)}) para order_id={order_id}"

    flete = None
    flete_fee = None
    for rec in matches:
        if flete is None:
            if "flete_path" in rule:
                flete = get_path(rec["obj"], rule["flete_path"])
            else:
                flete = find_first(rec["obj"], rule["flete_field"])
        if flete_fee is None:
            if "flete_fee_path" in rule:
                flete_fee = get_path(rec["obj"], rule["flete_fee_path"])
            else:
                flete_fee = find_first(rec["obj"], rule["flete_fee_field"])

    if flete is None and flete_fee is None:
        return None, None, "Logs encontrados pero sin datos de flete"

    return flete, flete_fee, "OK"


def main():
    parser = argparse.ArgumentParser(description="Llena FLETE y FLETE FEE en el excel de Cobro-Comercio")
    parser.add_argument("excel", help="Ruta al excel Cobro-Comercio")
    parser.add_argument("csv", nargs="+", help="Uno o mas CSV exportados de Grafana")
    parser.add_argument("--output", help="Ruta del excel de salida (por defecto: <excel>_output.xlsx)")
    parser.add_argument(
        "--dsp",
        default="ALL",
        help="DSP a procesar: CARTWHEEL, FIRST_DELIVERY o ALL (por defecto ALL = todos los configurados)",
    )
    args = parser.parse_args()

    records = load_logs(args.csv)
    index = build_index(records)
    print(f"Logs cargados: {len(records)} (order_ids unicos indexados: {len(index)})")

    wb = openpyxl.load_workbook(args.excel)
    ws = wb.active
    cols = find_columns(ws)

    stats = {dsp: {"total": 0, "filled": 0, "not_found": []} for dsp in DSP_RULES}

    for row in range(2, ws.max_row + 1):
        order_id = ws.cell(row=row, column=cols["ID TCC"]).value
        dsp = ws.cell(row=row, column=cols["DSP"]).value
        if order_id is None or dsp not in DSP_RULES:
            continue
        if args.dsp != "ALL" and dsp != args.dsp:
            continue

        stats[dsp]["total"] += 1
        flete, flete_fee, status = extract_flete(index, order_id, dsp)

        if status == "OK":
            if flete is not None:
                ws.cell(row=row, column=cols["FLETE"]).value = flete
            if flete_fee is not None:
                ws.cell(row=row, column=cols["FLETE FEE"]).value = flete_fee
            stats[dsp]["filled"] += 1
        else:
            stats[dsp]["not_found"].append((row, order_id, ws.cell(row=row, column=cols["DATE"]).value, status))

    output = args.output or args.excel.replace(".xlsx", "_output.xlsx")
    wb.save(output)

    for dsp, data in stats.items():
        if data["total"] == 0:
            continue
        not_found = data["not_found"]
        print(f"\nDSP: {dsp}")
        print(f"  Filas: {data['total']}")
        print(f"  Completadas: {data['filled']}")
        print(f"  Sin coincidencia: {len(not_found)}")
        for row, order_id, date, status in not_found[:20]:
            print(f"    fila {row} | ID TCC {order_id} | DATE {date} -> {status}")
        if len(not_found) > 20:
            print(f"    ... y {len(not_found) - 20} mas")

    print(f"\nGuardado en: {output}")


if __name__ == "__main__":
    main()
