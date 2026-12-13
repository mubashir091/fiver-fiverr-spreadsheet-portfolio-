"""Tests for the final two reports using the latest persisted closure snapshots."""
import unittest
from datetime import date
from decimal import Decimal

from openpyxl import Workbook

from core.attribution import ClosureAttribution
from workbook.historical_sales_reports_integration import connect_historical_sales_reports


class TestHistoricalSalesReportsIntegration(unittest.TestCase):
    def setUp(self):
        self.wb = Workbook()
        reports = self.wb.active
        reports.title = "Reports"
        sales = self.wb.create_sheet("Sales Targets")
        reports_result = {
            "worksheet": reports,
            "section_rows": {"sales_performance": 7, "sales_targets": 30},
            "detail_rows": 5,
        }
        sales_result = {"worksheet": sales, "first_data_row": 2, "last_data_row": 10}
        sales.cell(2, 1, "TGT-0001")
        reports.cell(11, 1, "All")
        reports.cell(11, 4, "All")
        reports.cell(11, 7, "All")
        reports.cell(11, 10, "All")
        reports.cell(34, 1, "All")
        reports.cell(34, 4, "All")
        reports.cell(34, 7, "All")
        reports.cell(34, 10, "All")
        self.reports_result = reports_result
        self.sales_result = sales_result
        self.owners = [{
            "Workspace ID": "WS-1", "Owner ID": "OWN-1", "Owner Name": "Alex",
            "Active Status": "Active", "Start Date": "2025-01-01", "End Date": "",
        }]
        self.teams = [{
            "Workspace ID": "WS-1", "Team ID": "TEAM-1", "Team Name": "North",
            "Active Status": "Active",
        }]
        self.stages = [
            {"Stage Key": "won", "Stage Name": "Closed Won", "Stage Category": "Won"},
            {"Stage Key": "open", "Stage Name": "Discovery", "Stage Category": "Open"},
        ]
        self.deals = [{
            "Workspace ID": "WS-1", "Deal ID": "DEAL-0001", "Deal Stage": "Closed Won",
            "Actual Close Date": "2026-12-12", "Deal Value": 5000,
        }]
        self.snapshots = [ClosureAttribution(
            "WS-1", "DEAL-0001", date(2026, 12, 12), "OWN-1", "TEAM-1"
        )]
        self.targets = [{
            "Target ID": "TGT-0001", "Target Name": "December Goal",
            "Target Owner": "Alex", "Target Scope": "Individual",
            "Period Type": "Monthly", "Period Start Date": "2026-12-01",
            "Period End Date": "2026-12-31", "Sales Target": 4000,
            "Won Deals Target": 1,
        }]

    def run_integration(self, **kwargs):
        return connect_historical_sales_reports(
            self.wb, reports_result=self.reports_result,
            sales_targets_result=self.sales_result, deals_records=self.deals,
            targets_records=self.targets, closure_snapshots=self.snapshots,
            workspace_id="WS-1", owners=self.owners, teams=self.teams,
            stage_settings=self.stages, reporting_currency="USD",
            today=date(2026, 12, 13), **kwargs,
        )

    def test_sales_performance_and_target_actuals_use_historical_ids(self):
        result = self.run_integration()
        reports = self.wb["Reports"]
        self.assertEqual(reports["A15"].value, Decimal("5000"))
        self.assertEqual(reports["D15"].value, 1)
        self.assertEqual(reports["A19"].value, "OWN-1")
        self.assertEqual(reports["B19"].value, "Alex")
        self.assertEqual(reports["C19"].value, "TEAM-1")
        self.assertEqual(reports["D19"].value, "North")
        self.assertIsNotNone(result["sales_targets"][0][1],
            msg=repr(result["sales_targets"][0][2]))
        self.assertEqual(self.wb["Sales Targets"]["J2"].value, 5000.0)
        self.assertEqual(self.wb["Sales Targets"]["K2"].value, 1)
        self.assertEqual(self.wb["Sales Targets"]["L2"].value, 1.25)
        self.assertEqual(self.wb["Sales Targets"]["M2"].value, 0.0)
        self.assertEqual(result["sales_targets"][0][0], "TGT-0001")
        self.assertEqual(result["sales_targets"][0][1].actual_won_sales, Decimal("5000"))

    def test_duplicate_current_snapshots_fail_closed(self):
        self.snapshots.append(self.snapshots[0])
        with self.assertRaises(ValueError):
            self.run_integration()

    def test_missing_snapshot_excludes_sales_performance_and_target_actuals(self):
        self.snapshots = []
        self.run_integration()
        self.assertEqual(self.wb["Reports"]["D15"].value, 0)
        self.assertEqual(self.wb["Sales Targets"]["J2"].value, 0.0)

    def test_sales_target_filters_do_not_change_sales_targets_sheet_actuals(self):
        reports = self.wb["Reports"]
        reports["G34"] = "Alex"
        reports["J34"] = "Individual"
        result = self.run_integration()
        self.assertEqual(len([x for x in result["sales_targets"] if x[1] and not x[1].issues]), 1)
        self.assertEqual(self.wb["Sales Targets"]["J2"].value, 5000.0)
        reports["J34"] = "Team"
        result = self.run_integration()
        self.assertEqual(self.wb["Reports"]["A38"].value, Decimal("0"))
        # Report filters affect the report only, not the underlying target calculations.
        self.assertEqual(self.wb["Sales Targets"]["J2"].value, 5000.0)

    def test_duplicate_deal_rows_are_all_excluded_and_reported(self):
        self.deals.append(dict(self.deals[0]))
        result = self.run_integration()
        self.assertEqual(self.wb["Reports"]["D15"].value, 0)
        self.assertTrue(any("duplicate Deal ID" in warning for warning in result["warnings"]))

    def test_sales_performance_detail_overflow_is_reported(self):
        self.deals.append({
            "Workspace ID": "WS-1", "Deal ID": "DEAL-0002", "Deal Stage": "Closed Won",
            "Actual Close Date": "2026-12-12", "Deal Value": 2500,
        })
        self.snapshots.append(ClosureAttribution(
            "WS-1", "DEAL-0002", date(2026, 12, 12), "OWN-2", "TEAM-2"
        ))
        self.reports_result["detail_rows"] = 1
        result = self.run_integration()
        self.assertTrue(any("Sales Performance detail overflow" in warning for warning in result["warnings"]))

    def test_historical_owner_and_team_filters_use_snapshot_ids(self):
        reports = self.wb["Reports"]
        reports["G11"] = "Alex"
        reports["J11"] = "North"
        self.run_integration()
        self.assertEqual(reports["D15"].value, 1)
        reports["J11"] = "Other Team"
        with self.assertRaises(ValueError):
            self.run_integration()


if __name__ == "__main__":
    unittest.main()
