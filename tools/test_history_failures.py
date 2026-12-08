"""Check isolated failure tolerance without calling C4C."""
import contextlib
import io
from pathlib import Path
import sys
import unittest
from unittest.mock import patch

sys.path.insert(0, str(Path(__file__).resolve().parents[1]))
import update_ticket_lastchangedtime as history
from openpyxl import Workbook


class HistoryFailuresTests(unittest.TestCase):
    def fetch(self, count, failures, skipped=(), limit=50):
        def fake_fetch(ticket_id):
            return ticket_id, [], "HTTP 500" if int(ticket_id) < failures else None

        with patch.multiple(history, FETCH_HISTORY=True, HISTORY_WORKERS=2,
                            HISTORY_SKIP_TICKET_IDS=frozenset(skipped), HISTORY_MAX_FAILURES=limit), \
                patch.object(history, "fetch_ticket_history_task", side_effect=fake_fetch) as fetch, \
                contextlib.redirect_stdout(io.StringIO()):
            result = history.fetch_lastchanged_by_ticket([str(i) for i in range(count)])
            return result, fetch.call_count

    def test_isolated_errors_keep_existing_values_and_tickets(self):
        result, calls = self.fetch(100, 2)
        self.assertEqual(calls, 100)
        self.assertEqual(len(result), 98)
        wb = Workbook()
        ws = wb.active
        ws.title = "Tickets"
        ws.append(["TicketID", "CreatedOn", "lastchangedtime"])
        ws.append(["0", "", "2026-11-01 12:00:00"])
        ws.append(["1", "", None])
        ws.append(["2", "", "2026-11-02 12:00:00"])
        history.write_lastchangedtime(wb, result)
        self.assertEqual(ws.max_row, 4)
        self.assertEqual(ws.cell(2, 3).value, "2026-11-01 12:00:00")
        self.assertIsNone(ws.cell(3, 3).value)
        self.assertEqual(ws.cell(4, 3).value, "")

    def test_count_and_percentage_limits(self):
        self.assertEqual(len(self.fetch(100, 10)[0]), 90)
        self.assertEqual(len(self.fetch(1000, 50)[0]), 950)
        for count, failures in [(1000, 51), (100, 11), (10, 2), (3, 3)]:
            with self.subTest(count=count, failures=failures), self.assertRaises(SystemExit):
                self.fetch(count, failures)

    def test_strict_mode(self):
        with self.assertRaises(SystemExit):
            self.fetch(100, 1, limit=0)

    def test_explicit_skips_never_requested(self):
        result, calls = self.fetch(100, 2, skipped={"0", "1"})
        self.assertEqual(calls, 98)
        self.assertEqual(len(result), 98)
        self.assertEqual(self.fetch(2, 2, skipped={"0", "1"}), ({}, 0))

    def test_empty_and_successful_runs(self):
        self.assertEqual(self.fetch(0, 0), ({}, 0))
        self.assertEqual(self.fetch(1, 0), ({"0": ""}, 1))


if __name__ == "__main__":
    unittest.main()
