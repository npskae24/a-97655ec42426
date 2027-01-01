#!/usr/bin/env python3
"""Fake-data checks for the public air board builder."""
from __future__ import annotations

import datetime
import json
import os
import re
import subprocess
import sys
import tempfile
import unittest

import openpyxl

ROOT = os.path.dirname(os.path.dirname(os.path.abspath(__file__)))
BUILDER = os.path.join(ROOT, "tools", "build_board.py")
PRICE = re.compile(
    r"\b(usd|thb|eur|baht|฿|\$)\s*[\d.,]+|[\d.,]+\s*(usd|thb|baht)\b|/\s*kg\b|\brate\s*[\d.,]+",
    re.I,
)

AIR_HEADERS = [
    "Type",
    "ETA BKK",
    "Load date",
    "ETD BKK",
    "Destination",
    "Commodity",
    "Pkgs",
    "GW (kg)",
    "Flight",
    "MAWB",
    "Origin MAWB",
    "Co-loader",
    "Selling rate",
    "Terminal / cut-off",
    "TS inbound / nights / storage",
    "Special cargo",
    "Last updated (BKK)",
]
DEP_HEADERS = [
    "Type",
    "ETA BKK",
    "Load date",
    "ETD BKK",
    "ATD (actual)",
    "Destination",
    "Commodity",
    "Pkgs",
    "GW (kg)",
    "Flight",
    "MAWB",
    "Origin MAWB",
    "Co-loader",
    "Selling rate",
    "Terminal / cut-off",
    "TS inbound / nights / storage",
    "Special cargo",
    "Last updated (BKK)",
]
IN_HEADERS = [
    "Type",
    "Origin",
    "ETD origin",
    "Flight (inbound)",
    "ETA BKK",
    "ATA BKK (actual)",
    "Commodity",
    "Pkgs",
    "GW (kg)",
    "MAWB",
    "HAWB",
    "Shipper agent",
    "Terminal",
    "Customs / D/O status",
    "Missing documents",
    "Free storage until",
    "Onward / delivery",
    "Special cargo",
    "Status",
    "Last updated (BKK)",
]


def write_ledger(path, inbound=True, empty_inbound=False, missing_inbound=False):
    wb = openpyxl.Workbook()
    ws = wb.active
    ws.title = "Air shipments"
    ws.append(AIR_HEADERS)
    ws.append(["Week 1: 4–10 Jan 2027 (example)"])
    load = datetime.datetime(2027, 1, 5)
    ws.append(
        [
            "EX",
            "-",
            load,
            "05-Jan-2027 23:55",
            "NRT",
            "Sample garments",
            10,
            200,
            "TG642 (05 Jan) 23:55-07:40 BKK-NRT",
            "217-11639401",
            None,
            "COLOADA",
            "USD 9.99/kg",
            "Thai Cargo · cut-off 05-Jan 15:55",
            None,
            "GCR; contact fake.person@example.test; FakeCustomer note",
            "01-Jan-2027 morning BKK",
        ]
    )
    ws.append(
        [
            "TS",
            "PENDING",
            load,
            "06-Jan-2027 10:00",
            "RGN",
            "Sample parts",
            2,
            40,
            "TG301 (06 Jan) 07:45-08:35 BKK-RGN",
            "217-11327186",
            "PENDING",
            "COLOADB",
            "THB 100",
            "Thai Cargo",
            "ETA BKK PENDING",
            "GCR",
            "01-Jan-2027 morning BKK",
        ]
    )
    dep = wb.create_sheet("Departed (last 7 days)")
    dep.append(DEP_HEADERS)
    dep.append(
        [
            "EX",
            None,
            load,
            "28-Dec-2026 07:45",
            "ATD Mon 28-Dec-2026 08:45 (TG0301 BKK-RGN)",
            "RGN",
            "Hidden departed commodity",
            10,
            210,
            "TG301 (28 Dec) 07:45-08:35 BKK-RGN",
            "217-11327186",
            None,
            "COLOADA",
            "USD 1.00/kg",
            None,
            None,
            None,
            None,
        ]
    )
    removed = wb.create_sheet("Removed per K")
    removed.append(AIR_HEADERS + ["Removal note"])
    removed.append(
        [
            "EX",
            None,
            load,
            "01-Jan-2027 10:00",
            "XXX",
            "Should never publish",
            1,
            1,
            "XX1",
            "000-11112222",
            None,
            "SECRETCO",
            "USD 8.00/kg",
            None,
            None,
            None,
            None,
            "removed FakeCustomer",
        ]
    )
    if not missing_inbound:
        inn = wb.create_sheet("Inbound")
        inn.append(IN_HEADERS)
    if inbound and not empty_inbound and not missing_inbound:
        today = datetime.datetime.now().date()
        arrived = today - datetime.timedelta(days=2)
        inn.append(
            [
                "IM",
                "MIA",
                "2027-01-02 09:00",
                "TG628 (02 Jan) 09:00-12:00 MIA-BKK",
                "PENDING",
                None,
                "Sample inbound fabric",
                5,
                120,
                "217-20001111",
                "HIDDENHAWB99",
                "Hidden Shipper Agent",
                "Thai Cargo",
                "Docs pending",
                "Invoice, packing list",
                "2027-01-08",
                "Truck delivery BKK",
                "GCR; mail fake.person@example.test",
                "Awaiting arrival",
                "01-Jan-2027 08:40",
            ]
        )
        inn.append(
            [
                "IM",
                "FRA",
                "2026-12-28 11:00",
                "LH772 (28 Dec) 11:00-05:00 FRA-BKK",
                "2026-12-29 05:00",
                arrived.isoformat(),
                "Sample arrived goods",
                3,
                80,
                "020-30002222",
                "HIDDENHAWB88",
                "Hidden Shipper Agent",
                "BFS",
                "D/O ready",
                "none",
                "2027-01-03",
                "Consignee pickup",
                None,
                "Arrived",
                "01-Jan-2027 08:40",
            ]
        )
        inn.append(
            [
                "IM",
                "DMK",
                "2027-01-03 14:00",
                "FD3001 (03 Jan) 14:00-15:10 DMK-DMK",
                "2027-01-03 15:10",
                None,
                "Sample DMK inbound",
                1,
                12,
                "900-40003333",
                "HIDDENHAWB77",
                "Hidden Shipper Agent",
                "AGS DMK",
                "PENDING",
                "Invoice",
                "PENDING",
                "PENDING",
                None,
                "PENDING",
                "01-Jan-2027 08:40",
            ]
        )
    wb.save(path)


def write_config(path):
    cfg = {
        "names": ["fakecustomer", "jane fake"],
        "name_rewrite": [{"pattern": r"\bFakePerson\b", "replacement": "CoLoaderZ", "ignore_case": True}],
    }
    with open(path, "w", encoding="utf-8") as fh:
        json.dump(cfg, fh)


class BoardBuildTests(unittest.TestCase):
    def run_build(self, inbound=True, empty_inbound=False, missing_inbound=False):
        tmp = tempfile.TemporaryDirectory()
        self.addCleanup(tmp.cleanup)
        ledger = os.path.join(tmp.name, "ledger.xlsx")
        cfg = os.path.join(tmp.name, "private.json")
        out = os.path.join(tmp.name, "site")
        write_ledger(ledger, inbound=inbound, empty_inbound=empty_inbound, missing_inbound=missing_inbound)
        write_config(cfg)
        proc = subprocess.run(
            [sys.executable, BUILDER, ledger, "--private-config", cfg, "--out", out],
            cwd=ROOT,
            capture_output=True,
            text=True,
        )
        self.assertEqual(proc.returncode, 0, proc.stderr + proc.stdout)
        html_path = os.path.join(out, "index.html")
        with open(html_path, encoding="utf-8") as fh:
            page = fh.read()
        return page, out

    def test_inbound_and_privacy(self):
        page, out = self.run_build()
        self.assertIn("Inbound (", page)
        self.assertIn("Export / Transit", page)
        self.assertIn("MIA → BKK", page)
        self.assertIn("Sample inbound fabric", page)
        self.assertIn("Arrived (last 7 days)", page)
        self.assertIn("FRA → BKK", page)
        self.assertIn("No public tracking link", page)
        self.assertIn("chorus.thaicargo.com", page)
        self.assertIn("Load", page)
        self.assertIn("Flight / ETD", page)
        self.assertIn("PENDING", page)
        self.assertIn("n/a (export)", page)
        self.assertNotIn("HIDDENHAWB99", page)
        self.assertNotIn("Hidden Shipper Agent", page)
        self.assertNotIn("fakecustomer", page.lower())
        self.assertNotIn("jane fake", page.lower())
        self.assertNotIn("Should never publish", page)
        self.assertNotIn("USD 9.99", page)
        self.assertNotIn("@", page)
        self.assertIsNone(PRICE.search(page))
        self.assertTrue(os.path.isfile(os.path.join(out, "board.css")))
        self.assertTrue(os.path.isfile(os.path.join(out, "styles.css")))

    def test_missing_inbound_sheet_is_friendly(self):
        page, _ = self.run_build(missing_inbound=True)
        self.assertIn("No inbound air jobs", page)

    def test_empty_inbound_sheet_is_friendly(self):
        page, _ = self.run_build(empty_inbound=True)
        self.assertIn("No inbound air jobs", page)

    def test_private_config_inside_repo_is_rejected(self):
        proc = subprocess.run(
            [
                sys.executable,
                BUILDER,
                "missing.xlsx",
                "--private-config",
                os.path.join(ROOT, "tools", "private_config.example.json"),
            ],
            cwd=ROOT,
            capture_output=True,
            text=True,
        )
        self.assertNotEqual(proc.returncode, 0)
        self.assertIn("outside this public repo", proc.stderr + proc.stdout)


if __name__ == "__main__":
    unittest.main()
