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
        # 16. TOTAL ROW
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

        for col_num, value in enumerate(total_values, start=1):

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
        # 17. COLUMN WIDTHS
        # ======================================================

        ws.column_dimensions["A"].width = 14
        ws.column_dimensions["B"].width = 40
        ws.column_dimensions["C"].width = 22
        ws.column_dimensions["D"].width = 30
        ws.column_dimensions["E"].width = 25
        ws.column_dimensions["F"].width = 14

        # ======================================================
        # 18. ROW HEIGHTS
        # ======================================================

        ws.row_dimensions[1].height = 28

        for row_number in range(2, excel_row + 1):

            ws.row_dimensions[row_number].height = 26

        # ======================================================
        # 19. FREEZE HEADER
        # ======================================================

        ws.freeze_panes = "A2"

    # ==========================================================
    # 20. SAVE REPORT
    # ==========================================================

    wb.save(output_file)

    print("Delivery Report Generated Successfully!")

    print("Output File:", output_file)
