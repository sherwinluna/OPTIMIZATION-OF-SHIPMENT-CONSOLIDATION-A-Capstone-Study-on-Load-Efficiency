import pandas as pd
import numpy as np
import random
import math
import pyodbc
from datetime import datetime, date
import time
from functools import partial
import multiprocessing

import pulp as lp
from ortools.sat.python import cp_model
from deap import base, creator, tools
# -----------------------
# Configuration (update path if needed)
# -----------------------
access_db_path = r"C:\Users\Sherwin\Downloads\JupiterNotebook_Workspace\UA&P\Capstone2\DispatchLoader.accdb"

conn_str = f"DRIVER={{Microsoft Access Driver (*.mdb, *.accdb)}};DBQ={access_db_path};"
conn = pyodbc.connect(conn_str)

# -----------------------
# Load Shipment Data
# -----------------------
query = (
    "SELECT EntryID, [REMARKS (TANDEM/COLOAD)], BANNERTYPE, [S-PROVIDER], [Ship-To-Code], [SHIP TO LOCATION], Shipment, "
    "[Orig LOAD DATE], RDD, CASE, CBM, TONS, Density as Density_Tons_per_CBM, "
    "TTYPE, [Total Truck Req], [TOTAL UNITS], WH_Total_Weight, WH_Total_Volume, WH_Total_Cases, "
    "[TRUCK TYPE], [NO of UNITS], H_Total_Weight, H_Total_Volume, H_Total_Cases "
    "FROM qryDataSelected "
    #"where [Orig LOAD DATE] = #1 / 2 / 2024 #"
)
df_selected = pd.read_sql(query, conn)
df_selected.columns = [c.strip() for c in df_selected.columns]

#print(query)

# Normalize / types
for dt_col in ['Orig LOAD DATE', 'RDD']:
    df_selected[dt_col] = pd.to_datetime(df_selected.get(dt_col, pd.Series(dtype='datetime64[ns]')), errors='coerce')

numeric_cols = ['CBM', 'TONS', 'CASE']
for col in numeric_cols:
    if col in df_selected.columns:
        df_selected[col] = pd.to_numeric(df_selected[col], errors='coerce').fillna(0)
        if col != 'CBM':
            try:
                df_selected[col] = df_selected[col].astype(int)
            except Exception:
                df_selected[col] = df_selected[col].round().astype(int)
    else:
        df_selected[col] = 0 if col != 'CBM' else 0.0

# Ensure grouping columns exist
for key in ['REMARKS (TANDEM/COLOAD)', 'BANNERTYPE', 'S-PROVIDER', 'SHIP TO LOCATION', 'Orig LOAD DATE', 'RDD']:
    if key not in df_selected.columns:
        df_selected[key] = None

# -----------------------
# Normalize group columns
# -----------------------
def normalize_group_cols(df):
    df = df.copy()
    for c in ['REMARKS (TANDEM/COLOAD)', 'BANNERTYPE', 'S-PROVIDER', 'SHIP TO LOCATION', 'Orig LOAD DATE', 'RDD']:
        if c in df.columns:
            df[c] = df[c].astype(str).fillna('').str.strip()
        else:
            df[c] = ''
    return df

df_selected = normalize_group_cols(df_selected)

def assign_group_allow_multiunits(df):
    df = df.copy()

    # --- Normalize grouping columns (yours) ---
    df = normalize_group_cols(df)

    # --- Force numeric for aggregates ---
    for col in ['CBM', 'TONS', 'CASE']:
        df[col] = pd.to_numeric(df[col], errors='coerce').fillna(0)

    # --- Normalize date keys (VERY important) ---
    df['Orig LOAD DATE'] = pd.to_datetime(df['Orig LOAD DATE'], errors='coerce').dt.date
    df['RDD'] = pd.to_datetime(df['RDD'], errors='coerce').dt.date

    keys = [
        'REMARKS (TANDEM/COLOAD)',
        'BANNERTYPE',
        'S-PROVIDER',
        'SHIP TO LOCATION',
        'Orig LOAD DATE',
        'RDD'
    ]

    # --- Group and aggregate ---
    grouped = (
        df.groupby(keys, dropna=False)
          .agg(
              Group_TotalCBM=('CBM', 'sum'),
              Group_TotalTONS=('TONS', 'sum'),
              Group_TotalCASE=('CASE', 'sum'),
              Group_ShipmentCount=('Shipment', 'count')
          )
          .reset_index()
    )

    # --- Create stable GroupKey ---
    grouped['GroupKey'] = list(
        zip(
            grouped['REMARKS (TANDEM/COLOAD)'],
            grouped['BANNERTYPE'],
            grouped['S-PROVIDER'],
            grouped['SHIP TO LOCATION'],
            grouped['Orig LOAD DATE'],
            grouped['RDD']
        )
    )

    grouped['GroupID'] = range(1, len(grouped) + 1)

    # --- Merge back ---
    df = df.merge(
        grouped[
            [
                'GroupKey', 'GroupID',
                'REMARKS (TANDEM/COLOAD)',
                'BANNERTYPE',
                'S-PROVIDER',
                'SHIP TO LOCATION',
                'Orig LOAD DATE',
                'RDD',
                'Group_TotalCBM',
                'Group_TotalTONS',
                'Group_TotalCASE',
                'Group_ShipmentCount'
            ]
        ],
        on=keys,
        how='left'
    )

    return df

df_groups = assign_group_allow_multiunits(df_selected)

df = df_groups

#-----------------------------------------------------------------------------------------
def delete_df_to_access(table_name, conn):
    sql=""
    cursor = conn.cursor()
    try:
        cursor.execute(f"DELETE FROM [{table_name}]")
        conn.commit()
    except Exception:
        pass

def save_df_to_access(df, table_name, conn):
    sql=""
    cursor = conn.cursor()
    #try:
    #    cursor.execute(f"DELETE FROM [{table_name}]")
    #    conn.commit()
    #except Exception:
    #    pass
    if df is None or df.empty:
        return
    for _, row in df.iterrows():
        cols = ", ".join([f"[{c}]" for c in row.index])
        values = ", ".join([format_for_access(v) for v in row.values])
        try:
            sql = f"INSERT INTO [{table_name}] ({cols}) VALUES ({values})"
            cursor.execute(sql)
        except Exception as e:
            print(sql)
            print(f"Insert error for table {table_name}: {e}")
    conn.commit()

def format_for_access(val):
    if pd.isna(val) or val is None:
        return "NULL"
    elif isinstance(val, (pd.Timestamp, datetime, date)):
        if pd.isna(val):
            return "NULL"
        return f"#{val.strftime('%Y-%m-%d %H:%M:%S')}#"
    elif isinstance(val, str):
        return f"'{val.replace('\'','\'\'')}'"
    else:
        return str(val)

#-----------------------------------------------------------------------------------------
def get_truck_data():
    """
    Returns truck cost (preference) and truck capacity dictionaries.
    """
    truck_cost = {
        "AUV": 1, "H100": 2, "4WH": 3, "6WH": 4,
        "FWD": 5, "10WH": 6, "20FT": 7, "40FT": 8
    }

    truck_types = {
        "AUV":  {"TONS": 900,   "CBM": 2.0,  "CASE": 150},
        "H100": {"TONS": 1500,  "CBM": 3.0,  "CASE": 200},
        "4WH":  {"TONS": 2000,  "CBM": 7.0,  "CASE": 300},
        "6WH":  {"TONS": 3000,  "CBM": 10.0, "CASE": 450},
        "FWD":  {"TONS": 6500,  "CBM": 14.0, "CASE": 800},
        "10WH": {"TONS": 16500, "CBM": 32.0, "CASE": 1500},
        "20FT": {"TONS": 22000, "CBM": 33.0, "CASE": 1650},
        "40FT": {"TONS": 27500, "CBM": 67.0, "CASE": 3350}
    }

    return truck_cost, truck_types

#MILP-----------------------------------------------------------------------------------------
def run_truck_assignment_model(
    df,
    output_file="truck_assignment_milp_utilization.xlsx",
    tolerance=1.05,
    late_penalty=5000,
    utilization_weight=0.5,
    truck_count_penalty= 10 # optional penalty per truck
):
    """
    MILP truck assignment with weighted cost, utilization, optional truck count penalty, and RDD lateness penalty.
    utilization_weight: 0 = only cost, 1 = only utilization
    truck_count_penalty: additional penalty per truck used
    """
    import math
    import pandas as pd
    import pulp as lp

    truck_cost, truck_types = get_truck_data()
    truck_list = list(truck_types.keys())

    # =========================
    # Data prep
    # =========================
    for col in ["Group_TotalCASE", "Group_TotalCBM", "Group_TotalTONS"]:
        df[col] = pd.to_numeric(df[col], errors="coerce").fillna(0)

    df["Orig LOAD DATE"] = pd.to_datetime(df["Orig LOAD DATE"])
    df["RDD"] = pd.to_datetime(df["RDD"])

    groups = df["GroupID"].unique().tolist()

    # =========================
    # Model
    # =========================
    model = lp.LpProblem("Truck_Assignment_With_Utilization", lp.LpMinimize)

    x = lp.LpVariable.dicts("Assign", (groups, truck_list), cat="Binary")
    n = lp.LpVariable.dicts("NumTrucks", (groups, truck_list), lowBound=0, cat="Integer")
    late = lp.LpVariable.dicts("LateDays", groups, lowBound=0, cat="Continuous")

    # =========================
    # Constraints
    # =========================
    for g in groups:
        gdf = df[df["GroupID"] == g]

        tot_case = gdf["Group_TotalCASE"].iloc[0]
        tot_cbm  = gdf["Group_TotalCBM"].iloc[0]
        tot_tons = gdf["Group_TotalTONS"].iloc[0]

        load_date = gdf["Orig LOAD DATE"].iloc[0]
        rdd = gdf["RDD"].iloc[0]

        # Each group assigned exactly one truck type
        model += lp.lpSum(x[g][k] for k in truck_list) == 1

        # Late days
        days_late = max((load_date - rdd).days, 0)
        model += late[g] >= days_late

        for k in truck_list:
            cap = truck_types[k]

            max_needed = math.ceil(max(
                tot_case / (cap["CASE"] * tolerance) if cap["CASE"] > 0 else 0,
                tot_cbm  / (cap["CBM"]  * tolerance) if cap["CBM"]  > 0 else 0,
                tot_tons / (cap["TONS"] * tolerance) if cap["TONS"] > 0 else 0
            ))

            # Truck number feasible only if assigned
            model += n[g][k] <= max_needed * x[g][k]

            # Must cover the load
            model += n[g][k] * cap["CASE"] * tolerance >= tot_case * x[g][k]
            model += n[g][k] * cap["CBM"]  * tolerance >= tot_cbm  * x[g][k]
            model += n[g][k] * cap["TONS"] * tolerance >= tot_tons * x[g][k]

    # =========================
    # Objective: linearized utilization + optional truck count penalty
    # =========================
    objective_terms = []
    for g in groups:
        gdf = df[df["GroupID"] == g]
        tot_case = gdf["Group_TotalCASE"].iloc[0]
        tot_cbm  = gdf["Group_TotalCBM"].iloc[0]
        tot_tons = gdf["Group_TotalTONS"].iloc[0]

        for k in truck_list:
            cap = truck_types[k]
            # Linear approximation: penalize unused capacity
            unused_capacity = (
                ((n[g][k] * cap["CASE"] - tot_case) / max(1, tot_case)) +
                ((n[g][k] * cap["CBM"]  - tot_cbm) / max(1, tot_cbm)) +
                ((n[g][k] * cap["TONS"] - tot_tons) / max(1, tot_tons))
            )

            # Weighted objective: cost + utilization + optional truck count penalty
            objective_terms.append(
                (1 - utilization_weight) * n[g][k] * truck_cost[k] +
                utilization_weight * unused_capacity +
                truck_count_penalty * n[g][k]
            )

        # Add lateness penalty
        objective_terms.append(late_penalty * late[g])

    model += lp.lpSum(objective_terms)

    # =========================
    # Solve
    # =========================
    model.solve(lp.PULP_CBC_CMD(msg=True))
    print("Status:", lp.LpStatus[model.status])

    # =========================
    # Build group output
    # =========================
    rows = []
    for g in groups:
        gdf = df[df["GroupID"] == g]
        tot_case = gdf["Group_TotalCASE"].iloc[0]
        tot_cbm  = gdf["Group_TotalCBM"].iloc[0]
        tot_tons = gdf["Group_TotalTONS"].iloc[0]

        for k in truck_list:
            if lp.value(x[g][k]) == 1:
                num = int(math.ceil(lp.value(n[g][k])))
                cap = truck_types[k]

                rows.append({
                    "GroupID": g,
                    "Assigned_Truck": k,
                    "Assigned_No_Truck": num,
                    "CASE": tot_case,
                    "CBM": tot_cbm,
                    "TONS": tot_tons,
                    "CASE_Capacity": num * cap["CASE"],
                    "CBM_Capacity":  num * cap["CBM"],
                    "TONS_Capacity": num * cap["TONS"],
                    "CASE_Utilization": tot_case / (num * cap["CASE"]) if cap["CASE"] > 0 else 0,
                    "CBM_Utilization":  tot_cbm  / (num * cap["CBM"]) if cap["CBM"] > 0 else 0,
                    "TONS_Utilization": tot_tons / (num * cap["TONS"]) if cap["TONS"] > 0 else 0,
                    "Density_Tons_per_CBM": tot_tons / tot_cbm if tot_cbm > 0 else 0,
                    "LateDays": lp.value(late[g]),
                    "LatePenaltyCost": lp.value(late[g]) * late_penalty
                })

    group_df = pd.DataFrame(rows)

    # =========================
    # Merge back
    # =========================
    shipment_assignment = df.merge(
        group_df[["GroupID", "Assigned_Truck", "Assigned_No_Truck", "LateDays"]],
        on="GroupID",
        how="left"
    )

    # =========================
    # Fleet summary
    # =========================
    fleet_summary = (
        group_df
        .groupby("Assigned_Truck")
        .agg(
            Total_Trucks=("Assigned_No_Truck", "sum"),
            Total_CASE=("CASE", "sum"),
            Total_CBM=("CBM", "sum"),
            Total_TONS=("TONS", "sum"),
            Total_CASE_Capacity=("CASE_Capacity", "sum"),
            Total_CBM_Capacity=("CBM_Capacity", "sum"),
            Total_TONS_Capacity=("TONS_Capacity", "sum"),
            Avg_CASE_Utilization=("CASE_Utilization", "mean"),
            Avg_CBM_Utilization=("CBM_Utilization", "mean"),
            Avg_TONS_Utilization=("TONS_Utilization", "mean"),
            Avg_Density_Tons_per_CBM=("Density_Tons_per_CBM", "mean"),
            Avg_LateDays=("LateDays", "mean")
        )
        .reset_index()
        .rename(columns={"Assigned_Truck": "Truck_Type"})
    )

    # =========================
    # Export
    # =========================
    with pd.ExcelWriter(output_file) as writer:
        shipment_assignment.to_excel(writer, sheet_name="Shipment_Assignment", index=False)
        group_df.to_excel(writer, sheet_name="Group_Assignment", index=False)
        fleet_summary.to_excel(writer, sheet_name="Fleet_Summary", index=False)

    print(f"MILP Excel output created: {output_file}")

    return shipment_assignment, group_df, fleet_summary

#Heuristic-----------------------------------------------------------------------------------------
def run_heuristic_truck_assignment(
    df,
    output_file="truck_assignment_heuristic_utilization.xlsx",
    tolerance=1.05,
    late_penalty=5000,
    utilization_weight=0.5,
    truck_count_penalty=10,
    max_trucks=10
):
    """
    Heuristic truck assignment with weighted cost, utilization, optional truck count penalty,
    and RDD lateness penalty.
    """
    import math
    import pandas as pd

    truck_cost, truck_types = get_truck_data()
    truck_list = list(truck_types.keys())

    # Sort trucks by cost
    truck_list = sorted(truck_list, key=lambda k: truck_cost[k])

    # Data prep
    for col in ["Group_TotalCASE", "Group_TotalCBM", "Group_TotalTONS"]:
        df[col] = pd.to_numeric(df[col], errors="coerce").fillna(0)

    df["Orig LOAD DATE"] = pd.to_datetime(df["Orig LOAD DATE"])
    df["RDD"] = pd.to_datetime(df["RDD"])
    groups = df["GroupID"].unique().tolist()

    rows = []

    for g in groups:
        gdf = df[df["GroupID"] == g]
        tot_case = gdf["Group_TotalCASE"].iloc[0]
        tot_cbm  = gdf["Group_TotalCBM"].iloc[0]
        tot_tons = gdf["Group_TotalTONS"].iloc[0]
        load_date = gdf["Orig LOAD DATE"].iloc[0]
        rdd = gdf["RDD"].iloc[0]
        days_late = max((load_date - rdd).days, 0)

        best_score = float("inf")
        chosen_truck = None
        chosen_num = None

        # Evaluate each truck type
        for k in truck_list:
            cap = truck_types[k]
            num_needed = math.ceil(max(
                tot_case / (cap["CASE"] * tolerance) if cap["CASE"] > 0 else 0,
                tot_cbm  / (cap["CBM"]  * tolerance) if cap["CBM"] > 0 else 0,
                tot_tons / (cap["TONS"] * tolerance) if cap["TONS"] > 0 else 0
            ))

            if num_needed < 1 or num_needed > max_trucks:
                continue

            # Weighted utilization: penalize unused capacity
            unused_capacity = (
                ((num_needed * cap["CASE"] - tot_case) / max(1, tot_case)) +
                ((num_needed * cap["CBM"]  - tot_cbm) / max(1, tot_cbm)) +
                ((num_needed * cap["TONS"] - tot_tons) / max(1, tot_tons))
            )

            score = ((1 - utilization_weight) * num_needed * truck_cost[k] +
                     utilization_weight * unused_capacity +
                     truck_count_penalty * num_needed +
                     late_penalty * days_late)

            if score < best_score:
                best_score = score
                chosen_truck = k
                chosen_num = num_needed

        # Fallback: pick the first truck if none feasible
        if chosen_truck is None:
            k = truck_list[0]
            cap = truck_types[k]
            chosen_truck = k
            chosen_num = math.ceil(max(
                tot_case / (cap["CASE"] * tolerance) if cap["CASE"] > 0 else 0,
                tot_cbm  / (cap["CBM"]  * tolerance) if cap["CBM"] > 0 else 0,
                tot_tons / (cap["TONS"] * tolerance) if cap["TONS"] > 0 else 0
            ))

        cap = truck_types[chosen_truck]

        rows.append({
            "GroupID": g,
            "Assigned_Truck": chosen_truck,
            "Assigned_No_Truck": chosen_num,
            "CASE": tot_case,
            "CBM": tot_cbm,
            "TONS": tot_tons,
            "CASE_Capacity": chosen_num * cap["CASE"],
            "CBM_Capacity": chosen_num * cap["CBM"],
            "TONS_Capacity": chosen_num * cap["TONS"],
            "CASE_Utilization": tot_case / (chosen_num * cap["CASE"]) if cap["CASE"] > 0 else 0,
            "CBM_Utilization": tot_cbm / (chosen_num * cap["CBM"]) if cap["CBM"] > 0 else 0,
            "TONS_Utilization": tot_tons / (chosen_num * cap["TONS"]) if cap["TONS"] > 0 else 0,
            "Density_Tons_per_CBM": tot_tons / tot_cbm if tot_cbm > 0 else 0,
            "LateDays": days_late,
            "LatePenaltyCost": days_late * late_penalty#,
            #"TruckCountPenaltyCost": chosen_num * truck_count_penalty
        })

    group_df = pd.DataFrame(rows)

    # Merge back to shipments
    shipment_assignment = df.merge(
        group_df[["GroupID", "Assigned_Truck", "Assigned_No_Truck", "LateDays"]],
        on="GroupID",
        how="left"
    )

    # Fleet summary
    fleet_summary = (
        group_df
        .groupby("Assigned_Truck")
        .agg(
            Total_Trucks=("Assigned_No_Truck", "sum"),
            Total_CASE=("CASE", "sum"),
            Total_CBM=("CBM", "sum"),
            Total_TONS=("TONS", "sum"),
            Avg_CASE_Utilization=("CASE_Utilization", "mean"),
            Avg_CBM_Utilization=("CBM_Utilization", "mean"),
            Avg_TONS_Utilization=("TONS_Utilization", "mean"),
            Avg_Density_Tons_per_CBM=("Density_Tons_per_CBM", "mean"),
            Avg_LateDays=("LateDays", "mean")#,
            #Avg_TruckCountPenalty=("TruckCountPenaltyCost", "mean")
        )
        .reset_index()
        .rename(columns={"Assigned_Truck": "Truck_Type"})
    )

    # Export
    with pd.ExcelWriter(output_file) as writer:
        shipment_assignment.to_excel(writer, sheet_name="Shipment_Assignment", index=False)
        group_df.to_excel(writer, sheet_name="Group_Assignment", index=False)
        fleet_summary.to_excel(writer, sheet_name="Fleet_Summary", index=False)

    print(f"Heuristic Excel output created: {output_file}")
    return shipment_assignment, group_df, fleet_summary

#Constraint Programming-----------------------------------------------------------------------------------------
def run_cp_truck_assignment(
    df,
    output_file="truck_assignment_cp_utilization.xlsx",
    tolerance=1.05,
    late_penalty=5000,
    utilization_weight=0.5,
    truck_count_penalty=10
):
    """
    CP-SAT truck assignment with weighted cost, utilization (linearized),
    optional truck count penalty, and RDD lateness penalty.
    Division is avoided by scaling and integer math.
    """
    import math
    import pandas as pd
    from ortools.sat.python import cp_model

    scale = 1000  # scaling factor to avoid decimals

    truck_cost, truck_types = get_truck_data()
    truck_list = list(truck_types.keys())

    # =========================
    # Data prep
    # =========================
    for col in ["Group_TotalCASE", "Group_TotalCBM", "Group_TotalTONS"]:
        df[col] = pd.to_numeric(df[col], errors="coerce").fillna(0)

    df["Orig LOAD DATE"] = pd.to_datetime(df["Orig LOAD DATE"])
    df["RDD"] = pd.to_datetime(df["RDD"])
    groups = df["GroupID"].unique().tolist()

    model = cp_model.CpModel()
    x, n, late = {}, {}, {}

    # =========================
    # Constraints
    # =========================
    for g in groups:
        x[g], n[g] = {}, {}

        gdf = df[df["GroupID"] == g]
        tot_case = int(gdf["Group_TotalCASE"].iloc[0] * scale)
        tot_cbm  = int(gdf["Group_TotalCBM"].iloc[0] * scale)
        tot_tons = int(gdf["Group_TotalTONS"].iloc[0] * scale)

        load_date = gdf["Orig LOAD DATE"].iloc[0]
        rdd = gdf["RDD"].iloc[0]
        days_late = max((load_date - rdd).days, 0)

        late[g] = model.NewIntVar(days_late, 1000, f"Late_{g}")
        model.Add(late[g] >= days_late)

        for k in truck_list:
            cap = truck_types[k]
            x[g][k] = model.NewBoolVar(f"x_{g}_{k}")

            max_needed = math.ceil(max(
                tot_case / (cap["CASE"] * tolerance * scale) if cap["CASE"] > 0 else 0,
                tot_cbm  / (cap["CBM"]  * tolerance * scale) if cap["CBM"] > 0 else 0,
                tot_tons / (cap["TONS"] * tolerance * scale) if cap["TONS"] > 0 else 0
            ))

            n[g][k] = model.NewIntVar(0, max_needed, f"n_{g}_{k}")

            model.Add(n[g][k] <= max_needed * x[g][k])

            model.Add(n[g][k] * int(cap["CASE"] * tolerance * scale) >= tot_case * x[g][k])
            model.Add(n[g][k] * int(cap["CBM"]  * tolerance * scale) >= tot_cbm  * x[g][k])
            model.Add(n[g][k] * int(cap["TONS"] * tolerance * scale) >= tot_tons * x[g][k])

        model.Add(sum(x[g][k] for k in truck_list) == 1)

    # =========================
    # Objective
    # =========================
    objective_terms = []

    for g in groups:
        gdf = df[df["GroupID"] == g]
        tot_case = int(gdf["Group_TotalCASE"].iloc[0] * scale)
        tot_cbm  = int(gdf["Group_TotalCBM"].iloc[0] * scale)
        tot_tons = int(gdf["Group_TotalTONS"].iloc[0] * scale)

        for k in truck_list:
            cap = truck_types[k]

            unused_CASE = n[g][k] * int(cap["CASE"] * tolerance * scale) - tot_case
            unused_CBM  = n[g][k] * int(cap["CBM"]  * tolerance * scale) - tot_cbm
            unused_TONS = n[g][k] * int(cap["TONS"] * tolerance * scale) - tot_tons

            unused_capacity = unused_CASE + unused_CBM + unused_TONS

            term = (
                (1 - utilization_weight) * n[g][k] * truck_cost[k] +
                utilization_weight * unused_capacity +
                truck_count_penalty * n[g][k]
            )

            objective_terms.append(term)

        objective_terms.append(late[g] * late_penalty)

    model.Minimize(sum(objective_terms))

    # =========================
    # Solve
    # =========================
    solver = cp_model.CpSolver()
    status = solver.Solve(model)
    print("Status:", solver.StatusName(status))

    # =========================
    # Output
    # =========================
    rows = []
    for g in groups:
        gdf = df[df["GroupID"] == g]
        tot_case = gdf["Group_TotalCASE"].iloc[0]
        tot_cbm  = gdf["Group_TotalCBM"].iloc[0]
        tot_tons = gdf["Group_TotalTONS"].iloc[0]

        for k in truck_list:
            if solver.Value(x[g][k]) == 1:
                num = solver.Value(n[g][k])
                cap = truck_types[k]

                rows.append({
                    "GroupID": g,
                    "Assigned_Truck": k,
                    "Assigned_No_Truck": num,
                    "CASE": tot_case,
                    "CBM": tot_cbm,
                    "TONS": tot_tons,
                    "CASE_Capacity": num * cap["CASE"],
                    "CBM_Capacity":  num * cap["CBM"],
                    "TONS_Capacity": num * cap["TONS"],
                    "CASE_Utilization": tot_case / (num * cap["CASE"]) if cap["CASE"] > 0 else 0,
                    "CBM_Utilization":  tot_cbm  / (num * cap["CBM"]) if cap["CBM"] > 0 else 0,
                    "TONS_Utilization": tot_tons / (num * cap["TONS"]) if cap["TONS"] > 0 else 0,
                    "Density_Tons_per_CBM": tot_tons / tot_cbm if tot_cbm > 0 else 0,
                    "LateDays": solver.Value(late[g]),
                    "LatePenaltyCost": solver.Value(late[g]) * late_penalty
                })

    group_df = pd.DataFrame(rows)

    shipment_assignment = df.merge(
        group_df[["GroupID", "Assigned_Truck", "Assigned_No_Truck", "LateDays"]],
        on="GroupID",
        how="left"
    )

    fleet_summary = (
        group_df.groupby("Assigned_Truck")
        .agg(
            Total_Trucks=("Assigned_No_Truck", "sum"),
            Total_CASE=("CASE", "sum"),
            Total_CBM=("CBM", "sum"),
            Total_TONS=("TONS", "sum"),
            Avg_CASE_Utilization=("CASE_Utilization", "mean"),
            Avg_CBM_Utilization=("CBM_Utilization", "mean"),
            Avg_TONS_Utilization=("TONS_Utilization", "mean"),
            Avg_Density_Tons_per_CBM=("Density_Tons_per_CBM", "mean"),
            Avg_LateDays=("LateDays", "mean")
        )
        .reset_index()
        .rename(columns={"Assigned_Truck": "Truck_Type"})
    )

    with pd.ExcelWriter(output_file) as writer:
        shipment_assignment.to_excel(writer, sheet_name="Shipment_Assignment", index=False)
        group_df.to_excel(writer, sheet_name="Group_Assignment", index=False)
        fleet_summary.to_excel(writer, sheet_name="Fleet_Summary", index=False)

    print(f"CP-SAT Excel output created: {output_file}")
    return shipment_assignment, group_df, fleet_summary

#Genetic Algorithm-----------------------------------------------------------------------------------------
def run_ga_truck_assignment(
    df,
    output_file="truck_assignment_ga.xlsx",
    tolerance=1.05,
    late_penalty=5000,
    utilization_weight=0.5,
    truck_count_penalty=10,
    ngen=200,
    pop_size=100
):
    import random
    import math
    import pandas as pd
    from deap import base, creator, tools, algorithms

    truck_cost, truck_types = get_truck_data()
    truck_list = list(truck_types.keys())

    # =========================
    # Data prep
    # =========================
    for col in ["Group_TotalCASE", "Group_TotalCBM", "Group_TotalTONS"]:
        df[col] = pd.to_numeric(df[col], errors="coerce").fillna(0)

    df["Orig LOAD DATE"] = pd.to_datetime(df["Orig LOAD DATE"])
    df["RDD"] = pd.to_datetime(df["RDD"])

    groups = df["GroupID"].unique().tolist()

    group_data = {}
    for g in groups:
        gdf = df[df["GroupID"] == g]
        group_data[g] = {
            "case": gdf["Group_TotalCASE"].iloc[0],
            "cbm": gdf["Group_TotalCBM"].iloc[0],
            "tons": gdf["Group_TotalTONS"].iloc[0],
            "late_days": max((gdf["Orig LOAD DATE"].iloc[0] - gdf["RDD"].iloc[0]).days, 0)
        }

    # =========================
    # Fitness function
    # =========================
    def eval_solution(individual):
        total_cost = 0

        for idx, truck_idx in enumerate(individual):
            g = groups[idx]
            k = truck_list[truck_idx]
            cap = truck_types[k]

            tot_case = group_data[g]["case"]
            tot_cbm = group_data[g]["cbm"]
            tot_tons = group_data[g]["tons"]
            late_days = group_data[g]["late_days"]

            needed = math.ceil(max(
                tot_case / (cap["CASE"] * tolerance) if cap["CASE"] > 0 else 0,
                tot_cbm / (cap["CBM"] * tolerance) if cap["CBM"] > 0 else 0,
                tot_tons / (cap["TONS"] * tolerance) if cap["TONS"] > 0 else 0
            ))

            unused_capacity = (
                ((needed * cap["CASE"] - tot_case) / max(1, tot_case)) +
                ((needed * cap["CBM"] - tot_cbm) / max(1, tot_cbm)) +
                ((needed * cap["TONS"] - tot_tons) / max(1, tot_tons))
            )

            cost_term = (1 - utilization_weight) * needed * truck_cost[k]
            util_term = utilization_weight * unused_capacity
            truck_penalty = truck_count_penalty * needed
            late_term = late_penalty * late_days

            total_cost += cost_term + util_term + truck_penalty + late_term

        return (total_cost,)

    # =========================
    # GA setup
    # =========================
    creator.create("FitnessMin", base.Fitness, weights=(-1.0,))
    creator.create("Individual", list, fitness=creator.FitnessMin)

    toolbox = base.Toolbox()
    toolbox.register("attr_truck", random.randint, 0, len(truck_list) - 1)
    toolbox.register("individual", tools.initRepeat, creator.Individual,
                     toolbox.attr_truck, n=len(groups))
    toolbox.register("population", tools.initRepeat, list, toolbox.individual)

    toolbox.register("evaluate", eval_solution)
    toolbox.register("mate", tools.cxTwoPoint)
    toolbox.register("mutate", tools.mutUniformInt, low=0, up=len(truck_list)-1, indpb=0.1)
    toolbox.register("select", tools.selTournament, tournsize=3)

    pop = toolbox.population(n=pop_size)
    algorithms.eaSimple(pop, toolbox, cxpb=0.7, mutpb=0.2, ngen=ngen, verbose=True)

    best = tools.selBest(pop, 1)[0]

    # =========================
    # Build output
    # =========================
    rows = []
    for idx, truck_idx in enumerate(best):
        g = groups[idx]
        k = truck_list[truck_idx]
        cap = truck_types[k]

        tot_case = group_data[g]["case"]
        tot_cbm = group_data[g]["cbm"]
        tot_tons = group_data[g]["tons"]

        needed = math.ceil(max(
            tot_case / (cap["CASE"] * tolerance) if cap["CASE"] > 0 else 0,
            tot_cbm / (cap["CBM"] * tolerance) if cap["CBM"] > 0 else 0,
            tot_tons / (cap["TONS"] * tolerance) if cap["TONS"] > 0 else 0
        ))

        rows.append({
            "GroupID": g,
            "Assigned_Truck": k,
            "Assigned_No_Truck": needed,
            "CASE": tot_case,
            "CBM": tot_cbm,
            "TONS": tot_tons,
            "CASE_Capacity": needed * cap["CASE"],
            "CBM_Capacity": needed * cap["CBM"],
            "TONS_Capacity": needed * cap["TONS"],
            "CASE_Utilization": tot_case / (needed * cap["CASE"]) if cap["CASE"] else 0,
            "CBM_Utilization": tot_cbm / (needed * cap["CBM"]) if cap["CBM"] else 0,
            "TONS_Utilization": tot_tons / (needed * cap["TONS"]) if cap["TONS"] else 0,
            "Density_Tons_per_CBM": tot_tons / tot_cbm if tot_cbm > 0 else 0,
            "LateDays": group_data[g]["late_days"]
        })

    group_df = pd.DataFrame(rows)

    shipment_assignment = df.merge(
        group_df[["GroupID", "Assigned_Truck", "Assigned_No_Truck", "LateDays"]],
        on="GroupID",
        how="left"
    )

    fleet_summary = (
        group_df.groupby("Assigned_Truck")
        .agg(Total_Trucks=("Assigned_No_Truck", "sum"),
             Total_CASE=("CASE", "sum"),
             Total_CBM=("CBM", "sum"),
             Total_TONS=("TONS", "sum"),
             Avg_CASE_Utilization=("CASE_Utilization", "mean"),
             Avg_CBM_Utilization=("CBM_Utilization", "mean"),
             Avg_TONS_Utilization=("TONS_Utilization", "mean"),
             Avg_Density_Tons_per_CBM=("Density_Tons_per_CBM", "mean"),
             Avg_LateDays=("LateDays", "mean")
             )
        .reset_index()
        .rename(columns={"Assigned_Truck": "Truck_Type"})
    )

    with pd.ExcelWriter(output_file) as writer:
        shipment_assignment.to_excel(writer, sheet_name="Shipment_Assignment", index=False)
        group_df.to_excel(writer, sheet_name="Group_Assignment", index=False)
        fleet_summary.to_excel(writer, sheet_name="Fleet_Summary", index=False)

    print(f"GA Excel output created: {output_file}")
    return shipment_assignment, group_df, fleet_summary

#-----------------------------------------------------------------------------------------
def clean_group_columns(df_list, columns_to_remove=None):
    if columns_to_remove is None:
        columns_to_remove = ["GroupKey"]

    for df in df_list:
        if df is not None:
            cols_to_drop = [col for col in columns_to_remove if col in df.columns]
            if cols_to_drop:
                df.drop(columns=cols_to_drop, inplace=True)


# -----------------------------------------------------------------------------------------
delete_df_to_access("Shipments_MILP", conn)
delete_df_to_access("Trucks_MILP", conn)
delete_df_to_access("Summary_MILP", conn)

delete_df_to_access("Shipments_Heuristic", conn)
delete_df_to_access("Trucks_Heuristic", conn)
delete_df_to_access("Summary_Heuristic", conn)

delete_df_to_access("Shipments_CP", conn)
delete_df_to_access("Trucks_CP", conn)
delete_df_to_access("Summary_CP", conn)

delete_df_to_access("Shipments_GA", conn)
delete_df_to_access("Trucks_GA", conn)
delete_df_to_access("Summary_GA", conn)

delete_df_to_access("tblExecutionTime", conn)

print(f"Clear Tables.")
# -----------------------------------------------------------------------------------------
df["WeekStart"] = pd.to_datetime(df["Orig LOAD DATE"]).dt.to_period("W").apply(lambda r: r.start_time.date())
# -----------------------------------------------------------------------------------------
timings = {}

for week_start, week_df in df.groupby("WeekStart"):
    print(f"\n==============================")
    print(f"Processing week: {week_start}")
    print(f"Rows: {len(week_df)}")
    print(f"==============================")

    # ---------------- MILP ----------------
    start = time.perf_counter()
    shipment_assignment_milp, group_df_milp, fleet_summary_milp = run_truck_assignment_model(week_df)
    timings[f"MILP_{week_start}"] = time.perf_counter() - start

    shipment_assignment_milp["WeekStart"] = week_start
    group_df_milp["WeekStart"] = week_start
    fleet_summary_milp["WeekStart"] = week_start

    shipment_assignment_milp.drop(columns=["GroupKey"], inplace=True, errors="ignore")
    save_df_to_access(shipment_assignment_milp, "Shipments_MILP", conn)
    save_df_to_access(group_df_milp, "Trucks_MILP", conn)
    save_df_to_access(fleet_summary_milp, "Summary_MILP", conn)

    # ---------------- HEURISTIC ----------------
    start = time.perf_counter()
    shipment_assignment_heuristic, group_df_heuristic, fleet_summary_heuristic = run_heuristic_truck_assignment(week_df)
    timings[f"Heuristic_{week_start}"] = time.perf_counter() - start

    shipment_assignment_heuristic["WeekStart"] = week_start
    group_df_heuristic["WeekStart"] = week_start
    fleet_summary_heuristic["WeekStart"] = week_start

    shipment_assignment_heuristic.drop(columns=["GroupKey"], inplace=True, errors="ignore")
    save_df_to_access(shipment_assignment_heuristic, "Shipments_Heuristic", conn)
    save_df_to_access(group_df_heuristic, "Trucks_Heuristic", conn)
    save_df_to_access(fleet_summary_heuristic, "Summary_Heuristic", conn)

    # ---------------- CP ----------------
    start = time.perf_counter()
    shipment_assignment_cp, group_df_cp, fleet_summary_cp = run_cp_truck_assignment(week_df)
    timings[f"CP_{week_start}"] = time.perf_counter() - start

    shipment_assignment_cp["WeekStart"] = week_start
    group_df_cp["WeekStart"] = week_start
    fleet_summary_cp["WeekStart"] = week_start

    shipment_assignment_cp.drop(columns=["GroupKey"], inplace=True, errors="ignore")
    save_df_to_access(shipment_assignment_cp, "Shipments_CP", conn)
    save_df_to_access(group_df_cp, "Trucks_CP", conn)
    save_df_to_access(fleet_summary_cp, "Summary_CP", conn)

    # ---------------- GA ----------------
    start = time.perf_counter()
    shipment_assignment_ga, group_df_ga, fleet_summary_ga = run_ga_truck_assignment(week_df)
    timings[f"GA_{week_start}"] = time.perf_counter() - start

    shipment_assignment_ga["WeekStart"] = week_start
    group_df_ga["WeekStart"] = week_start
    fleet_summary_ga["WeekStart"] = week_start

    shipment_assignment_ga.drop(columns=["GroupKey"], inplace=True, errors="ignore")
    save_df_to_access(shipment_assignment_ga, "Shipments_GA", conn)
    save_df_to_access(group_df_ga, "Trucks_GA", conn)
    save_df_to_access(fleet_summary_ga, "Summary_GA", conn)

# ---------------- SAVE TIMINGS ----------------
timing_df = pd.DataFrame(
    [(k, v) for k, v in timings.items()],
    columns=["AlgorithmWeek", "ExecutionTimeSeconds"]
)
timing_df["RunDateTime"] = datetime.now()
save_df_to_access(timing_df, "tblExecutionTime", conn)

print("✅ Weekly processing complete.")