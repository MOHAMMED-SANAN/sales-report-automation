
import pandas as pd
import re

from openpyxl import Workbook
from openpyxl.styles import (
    Font,
    PatternFill,
    Border,
    Side,
    Alignment
)


# ==============================================================
# DRIVER NAME NORMALIZATION
# ==============================================================

def normalize_name(value):

    if pd.isna(value):
        return ""

    value = str(value).strip().lower()

    value = re.sub(r"\s+", " ", value)

    return value


# ==============================================================
# MAIN DELIVERY REPORT FUNCTION
# ==============================================================

def generate_delivery_report(
    input_file,
    collections_file,
    output_file,
    start_date,
    end_date
):

    # ==========================================================
    # 1. READ MAIN EXCEL FILE
    # ==========================================================

    df = pd.read_excel(input_file)

    required_columns = [
        "Showroom",
        "Driver",
        "Status",
        "Order Updated At",
        "Order Type"
    ]

    missing_columns = [
        col for col in required_columns
        if col not in df.columns
    ]

    if missing_columns:

        raise ValueError(
            "Missing columns in Main Report: "
            + ", ".join(missing_columns)
        )

    # ==========================================================
    # 2. READ COLLECTIONS EXCEL FILE
    # ==========================================================

    collections_df = pd.read_excel(collections_file)

    driver_column = "DRIVER NAME"
    collection_column = "COLLECTION"

    if driver_column not in collections_df.columns:

        raise ValueError(
            f"Collections file must contain '{driver_column}' column."
        )

    # ==========================================================
    # 3. CLEAN COLLECTIONS DATA
    # ==========================================================

    collections_df["DRIVER KEY"] = (
        collections_df[driver_column].apply(normalize_name)
    )

    collections_df = collections_df[
        collections_df["DRIVER KEY"] != ""
    ].copy()

    # Check whether COLLECTION column exists

    if collection_column in collections_df.columns:

        collections_df[collection_column] = pd.to_numeric(
            collections_df[collection_column],
            errors="coerce"
        ).fillna(0)

        # If showroom exists in both files,
        # match using showroom + driver name.

        if (
            "Showroom" in df.columns
            and "Showroom" in collections_df.columns
        ):

            collections_df["SHOWROOM KEY"] = (
                collections_df["Showroom"].apply(normalize_name)
            )

            collection_lookup = (
                collections_df.groupby(
                    ["SHOWROOM KEY", "DRIVER KEY"]
                )[collection_column]
                .sum()
                .to_dict()
            )

            use_showroom_match = True

        else:

            collection_lookup = (
                collections_df.groupby("DRIVER KEY")[
                    collection_column
                ]
                .sum()
                .to_dict()
            )

            use_showroom_match = False

    else:

        # If COLLECTION column is not available,
        # count each driver record as one collection.

        if (
            "Showroom" in df.columns
            and "Showroom" in collections_df.columns
        ):

            collections_df["SHOWROOM KEY"] = (
                collections_df["Showroom"].apply(normalize_name)
            )

            collection_lookup = (
                collections_df.groupby(
                    ["SHOWROOM KEY", "DRIVER KEY"]
                )
                .size()
                .to_dict()
            )

            use_showroom_match = True

        else:

            collection_lookup = (
                collections_df.groupby("DRIVER KEY")
                .size()
                .to_dict()
            )

            use_showroom_match = False

    # ==========================================================
    # 4. CLEAN MAIN DATA
    # ==========================================================

    df["Order Updated At"] = pd.to_datetime(
        df["Order Updated At"],
        errors="coerce",
        dayfirst=True
    )

    for col in [
        "Showroom",
        "Driver",
        "Status",
        "Order Type"
    ]:

        df[col] = (
            df[col]
            .fillna("")
            .astype(str)
            .str.strip()
        )

    df["Status"] = df["Status"].str.lower()

    df["DRIVER KEY"] = (
        df["Driver"].apply(normalize_name)
    )

    df["SHOWROOM KEY"] = (
        df["Showroom"].apply(normalize_name)
    )

    # ==========================================================
    # 5. ORDER TYPE CORRECTION
    # ==========================================================

    df["Order Type"] = (
        df["Order Type"]
        .str.lower()
        .str.replace("_", " ", regex=False)
        .str.strip()
    )

    order_type_mapping = {
        "purchase order": "PURCHASE ORDER",
        "sales order": "SALES ORDER"
    }

    df["REPORT ORDER TYPE"] = (
        df["Order Type"].map(order_type_mapping)
    )

    # ==========================================================
    # 6. DATE RANGE
    # ==========================================================

    start_date = pd.Timestamp(start_date)

    end_date = (
        pd.Timestamp(end_date)
        + pd.Timedelta(days=1)
        - pd.Timedelta(seconds=1)
    )

    # ==========================================================
    # 7. FILTER DELIVERED ORDERS ONLY
    # ==========================================================

    df = df[
        (df["Order Updated At"] >= start_date)
        &
        (df["Order Updated At"] <= end_date)
        &
        (df["Status"] == "delivered")
        &
        (df["REPORT ORDER TYPE"].notna())
    ].copy()

    # ==========================================================
    # 8. SHOWROOM + DRIVER + ORDER TYPE COUNT
    # ==========================================================

    if not df.empty:

        report_df = (
            df.groupby(
                [
                    "Showroom",
                    "SHOWROOM KEY",
                    "Driver",
                    "DRIVER KEY",
                    "REPORT ORDER TYPE"
                ]
            )
            .size()
            .unstack(fill_value=0)
            .reset_index()
        )

    else:

        report_df = pd.DataFrame(
            columns=[
                "Showroom",
                "SHOWROOM KEY",
                "Driver",
                "DRIVER KEY"
            ]
        )

    # Ensure both order columns exist

    for col in [
        "PURCHASE ORDER",
        "SALES ORDER"
    ]:

        if col not in report_df.columns:

            report_df[col] = 0

    # ==========================================================
    # 9. FETCH COLLECTIONS COUNT
    # ==========================================================

    def get_collection(row):

        driver_key = row["DRIVER KEY"]

        if use_showroom_match:

            showroom_key = row["SHOWROOM KEY"]

            return collection_lookup.get(
                (showroom_key, driver_key),
                0
            )

        return collection_lookup.get(
            driver_key,
            0
        )

    if not report_df.empty:

        report_df["COLLECTION"] = report_df.apply(
            get_collection,
            axis=1
        )

    else:

        report_df["COLLECTION"] = 0

    report_df["COLLECTION"] = (
        pd.to_numeric(
            report_df["COLLECTION"],
            errors="coerce"
        )
        .fillna(0)
        .astype(int)
    )

    # ==========================================================
    # 10. TOTAL COUNT
    # ==============================================================

    report_df["COUNT"] = (
        report_df["COLLECTION"]
        + report_df["PURCHASE ORDER"]
        + report_df["SALES ORDER"]
    )

    # ==========================================================
    # 11. SORT
    # ==============================================================

    if not report_df.empty:

        report_df = (
            report_df
            .sort_values(
                by=["Showroom", "COUNT"],
                ascending=[True, False]
            )
            .reset_index(drop=True)
        )

    # ==========================================================
    # 12. CREATE EXCEL WORKBOOK
    # ==============================================================

    wb = Workbook()

    wb.remove(wb.active)

    # ==========================================================
    # 13. STYLES
    # ==============================================================

    blue_fill = PatternFill(
        fill_type="solid",
        fgColor="1F4E78"
    )

    white_font = Font(
        color="FFFFFF",
        bold=True
    )

    black_side = Side(
        style="thin",
        color="000000"
    )

    border = Border(
        left=black_side,
        right=black_side,
        top=black_side,
        bottom=black_side
    )

    # UPDATED HEADERS

    headers = [
        "SL NO",
        "DRIVER NAME",
        "COLLECTION",
        "PURCHASE ORDER",
        "SALES ORDER",
        "COUNT"
    ]

    # ==========================================================
    # 14. CREATE SEPARATE SHEET FOR EACH SHOWROOM
    # ==============================================================

    if report_df.empty:

        showroom_groups = [
            ("Delivery Report", report_df)
        ]

    else:

        showroom_groups = list(
            report_df.groupby(
                "Showroom",
                sort=False
            )
        )

    for showroom, group in showroom_groups:

        # ======================================================
        # SHEET NAME CLEANING
        # ======================================================

        sheet_name = str(showroom)

        for character in [
            "\\", "/", "*", "?", ":", "[", "]"
        ]:

            sheet_name = sheet_name.replace(
                character,
                "-"
            )

        sheet_name = (
            sheet_name[:31] or "Delivery Report"
        )

        # Avoid duplicate sheet names

        original_name = sheet_name

        counter = 1

        while sheet_name in wb.sheetnames:

            suffix = f"_{counter}"

            sheet_name = (
                original_name[:31-len(suffix)]
                + suffix
            )

            counter += 1

        ws = wb.create_sheet(
            title=sheet_name
        )

        # ======================================================
        # 15. HEADERS
        # ======================================================

        for col_num, header in enumerate(
            headers,
            start=1
        ):

            cell = ws.cell(
                row=1,
                column=col_num,
                value=header
            )

            cell.fill = blue_fill

            cell.font = white_font

            cell.border = border

            cell.alignment = Alignment(
                horizontal="center",
                vertical="center"
            )

        # ======================================================
        # 16. DRIVER-WISE DATA
        # ======================================================

        excel_row = 2

        sl_no = 1

        collection_total = 0

        purchase_total = 0

        sales_total = 0

        for _, row in group.iterrows():

            collection_count = int(
                row["COLLECTION"]
            )

            purchase_count = int(
                row["PURCHASE ORDER"]
            )

            sales_count = int(
                row["SALES ORDER"]
            )

            # COLLECTION + PURCHASE ORDER + SALES ORDER

            total_count = (
                collection_count
                + purchase_count
                + sales_count
            )

            collection_total += collection_count

            purchase_total += purchase_count

            sales_total += sales_count

            # Blank instead of zero

            collection_display = (
                collection_count
                if collection_count != 0
                else ""
            )

            purchase_display = (
                purchase_count
                if purchase_count != 0
                else ""
            )

            sales_display = (
                sales_count
                if sales_count != 0
                else ""
            )

            values = [
                sl_no,
                row["Driver"],
                collection_display,
                purchase_display,
                sales_display,
                total_count
            ]

            for col_num, value in enumerate(
                values,
                start=1
            ):

                cell = ws.cell(
                    row=excel_row,
                    column=col_num,
                    value=value
                )

                cell.border = border

                cell.font = Font(
                    size=12,
                    bold=True
                )

                cell.alignment = Alignment(
                    horizontal="center",
                    vertical="center"
                )

            excel_row += 1

            sl_no += 1

        # ======================================================
        # 17. TOTAL ROW
        # ======================================================

        total_count = (
            collection_total
            + purchase_total
            + sales_total
        )

        collection_total_display = (
            collection_total
            if collection_total != 0
            else ""
        )

        purchase_total_display = (
            purchase_total
            if purchase_total != 0
            else ""
        )

        sales_total_display = (
            sales_total
            if sales_total != 0
            else ""
        )

        total_values = [
            "Total",
            "",
            collection_total_display,
            purchase_total_display,
            sales_total_display,
            total_count
        ]

        for col_num, value in enumerate(
            total_values,
            start=1
        ):

            cell = ws.cell(
                row=excel_row,
                column=col_num,
                value=value
            )

            cell.border = border

            cell.font = Font(
                bold=True,
                size=12
            )

            cell.alignment = Alignment(
                horizontal="center",
                vertical="center"
            )

        # ======================================================
        # 18. COLUMN WIDTHS
        # ======================================================

        ws.column_dimensions["A"].width = 14

        ws.column_dimensions["B"].width = 40

        ws.column_dimensions["C"].width = 22

        ws.column_dimensions["D"].width = 30

        ws.column_dimensions["E"].width = 25

        ws.column_dimensions["F"].width = 14

        # ======================================================
        # 19. ROW HEIGHTS
        # ======================================================

        ws.row_dimensions[1].height = 28

        for row_number in range(
            2,
            excel_row + 1
        ):

            ws.row_dimensions[row_number].height = 26

        # ======================================================
        # 20. FREEZE HEADER
        # ======================================================

        ws.freeze_panes = "A2"

    # ==========================================================
    # 21. SAVE REPORT
    # ==============================================================

    wb.save(output_file)

    print(
        "Delivery Report Generated Successfully!"
    )

    print(
        "Output File:",
        output_file
    )
