r"""
Ramaiah Analytics Report Generator

A trimmed report that reuses the data-fetching and sheet-building logic from
daily_analytics.py. It produces ONLY the following sheets:

  1. Manual Prescription Upload        (manual prescription trend)
  2. Opportunities Captured            (summary by action type)
  3. Opportunities Captured Detail     (detailed breakdown)
  4. Manual Upload - Uploader Wise      (user-wise upload)
  5. Patient Engagement                (admin EXCLUDED, but titled simply
                                        "Patient Engagement Performance")
  6. Not Interested Patients

Everything (DB connection, queries, styling, builders) is imported from
daily_analytics so this stays in sync with the source report.
"""

import os
import warnings
from datetime import datetime

from openpyxl import Workbook

import daily_analytics as da


def main():
    """Generate the Ramaiah analytics report (subset of daily_analytics)."""

    print("\n" + "=" * 80)
    print("RAMAIAH ANALYTICS REPORT GENERATOR")
    print("=" * 80 + "\n")

    # Reuse the same date/center prompt as daily_analytics.
    start_date, end_date, center_name = da.get_date_input()

    print("\nFetching data from database...\n")

    try:
        # ── 1. Manual prescription trend (MTD: 1st of month → end date) ──────
        print("1. Fetching manual prescription trend (admin excluded)...")
        mtd_start_date = start_date.replace(day=1)
        manual_prescription_df = da.fetch_manual_prescription_count(
            mtd_start_date, end_date, center_name
        )
        manual_uploader_summary_df, manual_uploader_daywise_df = (
            da.fetch_manual_uploader_wise(start_date, end_date, center_name)
        )
        print(f"   Manual prescription days: {len(manual_prescription_df)}")
        print(f"   Uploaders: {len(manual_uploader_summary_df)}")

        # ── 2. Opportunities captured (summary + detail) ─────────────────────
        print("\n2. Fetching opportunities data...")
        opportunities_df = da.fetch_opportunities_count(start_date, end_date, center_name)
        opportunities_detail_df = da.fetch_opportunities_detail_rows(
            start_date, end_date, center_name
        )
        total_prescriptions = da.fetch_total_prescription_count(
            start_date, end_date, center_name
        )
        print(f"   Opportunity types: {len(opportunities_df)}")
        print(f"   Total prescriptions: {total_prescriptions}")

        # ── 3. Patient engagement (admin excluded) ───────────────────────────
        print("\n3. Fetching patient engagement data (admin excluded)...")
        excl_admin_emails = ['admin@kalaam.com']
        engagement_df, pending_df = da.fetch_patient_engagement_data(
            start_date, end_date, center_name, exclude_emails=excl_admin_emails
        )
        topline_counts = da.fetch_patient_engagement_topline_counts(
            start_date, end_date, center_name, exclude_emails=excl_admin_emails
        )
        print(f"   Engagement records (admin excluded): {len(engagement_df)}")

        # ── 4. Not interested patients ───────────────────────────────────────
        print("\n4. Fetching not-interested patients...")
        not_interested_df = da.fetch_not_interested_patients(
            start_date, end_date, center_name
        )
        print(f"   Not-interested patients: {len(not_interested_df)}")

        # ── Metrics for the engagement sheet ─────────────────────────────────
        print("\nCalculating patient engagement metrics...")
        metrics, action_metrics, connected_pct, not_connected_pct, action_names = (
            da.calculate_patient_engagement_metrics(
                engagement_df, pending_df, start_date, end_date,
                topline_counts=topline_counts,
            )
        )
        print("   Metrics calculated")

        # ── Build workbook with only the requested sheets ────────────────────
        print("\nCreating Excel report...\n")
        wb = Workbook()
        if 'Sheet' in wb.sheetnames:
            wb.remove(wb['Sheet'])

        # 1. Manual prescription trend
        da.create_manual_prescription_trend_sheet(
            wb, manual_prescription_df, mtd_start_date, end_date
        )
        # 2. Opportunities captured (summary)
        da.create_opportunities_sheet(
            wb, opportunities_df, end_date, total_prescriptions
        )
        # 3. Opportunities captured (detail)
        da.create_opportunities_captured_detail_sheet(
            wb, opportunities_detail_df, end_date, total_prescriptions
        )
        # 4. User-wise upload
        da.create_manual_uploader_sheet(
            wb, manual_uploader_summary_df, manual_uploader_daywise_df,
            start_date, end_date
        )
        # 5. Patient Engagement Performance — admin excluded, but the title
        #    reads simply "Patient Engagement Performance" (no "Excluding ...").
        da.create_patient_engagement_sheet(
            wb,
            metrics,
            action_metrics,
            connected_pct,
            not_connected_pct,
            end_date,
            action_names,
            sheet_name="Patient Engagement",
            title_prefix="Patient Engagement Performance",
        )
        # 6. Not interested patients
        da.create_not_interested_sheet(
            wb, not_interested_df, start_date, end_date
        )

        # ── Save (with open-file retry) ──────────────────────────────────────
        filename = (
            f"Ramaiah_Analytics_Report_"
            f"{start_date.strftime('%d-%m-%Y')}_to_{end_date.strftime('%d-%m-%Y')}.xlsx"
        )
        filepath = os.path.join(os.getcwd(), filename)
        try:
            wb.save(filepath)
        except PermissionError:
            print(f"\nWarning: Could not save to {filename} because it is open.")
            print("   Trying to save with timestamp...")
            timestamp = datetime.now().strftime("%H%M%S")
            filename = (
                f"Ramaiah_Analytics_Report_"
                f"{start_date.strftime('%d-%m-%Y')}_to_{end_date.strftime('%d-%m-%Y')}"
                f"_{timestamp}.xlsx"
            )
            filepath = os.path.join(os.getcwd(), filename)
            wb.save(filepath)

        print(f"\n{'=' * 80}")
        print("REPORT GENERATED SUCCESSFULLY!")
        print(f"{'=' * 80}")
        print(f"\nFile saved: {filepath}")
        print(f"Date Range: {start_date.strftime('%d-%m-%Y')} to {end_date.strftime('%d-%m-%Y')}")
        print(f"\n{'=' * 80}\n")

    except Exception as e:
        print(f"\nAn error occurred: {e}")
        import traceback
        traceback.print_exc()


if __name__ == "__main__":
    warnings.filterwarnings('ignore', category=UserWarning, module='pandas')
    main()
