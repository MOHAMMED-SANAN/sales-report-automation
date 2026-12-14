































                    output_path = (
                        workdir / "Daywise_Sales_Report.xlsx"
                    )

                    split_date_into_columns(
                        str(input_path),
                        str(output_path)
                    )

                elif selected_report == "Salesman Daily Target Report":

                    if not all([
                        salesman_newfile,
                        sales_person_report,
                        create_excel_report
                    ]):
                        raise ImportError(
                            "salesman_report.py is missing or incomplete."
                        )

                    df = salesman_newfile(str(input_path))

                    report_df, report_date = sales_person_report(df)

                    output_path = (
                        workdir / "Sales_Man_Daily_Target_Review.xlsx"
                    )

                    create_excel_report(
                        report_df,
                        report_date,
                        str(output_path)
                    )

                elif selected_report == "Mabellah Sales Report":

                    if not generate_mabellah_sales_report:
                        raise ImportError(
                            "mabellah_sales_report.py is missing."
                        )

                    output_path = (
                        workdir / "Mabellah_Sales_Report.xlsx"
                    )

                    generate_mabellah_sales_report(
                        str(input_path),
                        str(output_path)
                    )

                elif selected_report == "Store Wise Pick / Internal Transfer Report":

                    if not generate_store_pick_report:
                        raise ImportError(
                            "store_pick_report.py is missing."
                        )

                    output_path = (
                        workdir / "Store_Wise_Pick_Count_Report.xlsx"
                    )

                    generate_store_pick_report(
                        str(input_path),
                        str(output_path)
                    )

                elif selected_report == "Store Wise Delivery Report":

                    if not generate_delivery_report:
                        raise ImportError(
                            "delivery_report.py is missing."
                        )

                    if (
                        date_error
                        or delivery_start_date is None
                        or delivery_end_date is None
                    ):
                        raise ValueError(
                            date_error
                            or "Please select valid delivery dates."
                        )

                    if collections_upload is None:
                        raise ValueError(
                            "Please upload the Collections Excel Report."
                        )

                    collections_path = (
                        workdir / collections_upload.name
                    )
                    collections_path.write_bytes(
                        collections_upload.getvalue()
                    )

                    output_path = (
                        workdir / "Store_Wise_Delivery_Report.xlsx"
                    )

                    generate_delivery_report(
                        input_file=str(input_path),
                        collections_file=str(collections_path),
                        output_file=str(output_path),
                        start_date=delivery_start_date,
                        end_date=delivery_end_date
                    )

            if output_path is None or not output_path.exists():
                raise FileNotFoundError(
                    "The report output file was not created."
                )

            st.success("Report generated successfully!")

            st.download_button(
                "📥 Download Report",
                data=output_path.read_bytes(),
                file_name=output_path.name,
                mime=EXCEL_MIME,
                use_container_width=True
            )

        except Exception as exc:

            st.error(
                f"{selected_report} generation failed: {exc}"
            )





