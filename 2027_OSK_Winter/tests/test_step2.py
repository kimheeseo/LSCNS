import json
import struct
import sys
import tempfile
import unittest
from pathlib import Path

ROOT = Path(__file__).resolve().parents[1]
sys.path.insert(0, str(ROOT / "gns3/step2"))
sys.path.insert(0, str(ROOT / "optical_cabling"))

from pcap import udp_flows
from traffic import workloads
from verify_step1 import verify


class OpticalFollowupTests(unittest.TestCase):
    def setUp(self):
        self.model = json.loads((ROOT / "optical_cabling/model.json").read_text())

    def test_polarity_and_loss_boundary(self):
        channels, lanes = verify(self.model)
        self.assertEqual(len(lanes), 192)
        self.assertEqual(len(channels), 48)
        self.assertEqual(sum(row["status"] == "PASS" for row in channels if row["scenario"] == "design"), 24)
        self.assertEqual(sum(row["status"] == "FAIL" for row in channels if row["scenario"] == "stress"), 16)
        worst = max(float(row["channel_loss_db"]) for row in channels if row["scenario"] == "design")
        self.assertAlmostEqual(worst, 2.0284, places=4)

    def test_wrong_fanout_pin_is_detected(self):
        self.model["cases"]["A"]["fibers"][0]["leaf_mpo_position"] = 1
        with self.assertRaisesRegex(ValueError, "Incorrect polarity"):
            verify(self.model)


class Step2EvidenceTests(unittest.TestCase):
    def test_workloads_cover_all_directed_pairs_and_barrier_rounds(self):
        plans = workloads()
        self.assertEqual(len(plans), 6)
        self.assertEqual(len(set(plans["all_to_all"][0])), 12)
        self.assertEqual(len(plans["ai_sync_ring"]), 3)
        self.assertEqual(set(target for _, target in plans["incast"][0]), {4})

    def test_ethernet_capture_filters_packets_by_tuple(self):
        header = struct.pack("<IHHiiii", 0xa1b2c3d4, 2, 4, 0, 0, 65535, 1)
        ethernet = b"\x00" * 12 + b"\x08\x00"
        ip = bytes.fromhex("4500001c0000000040110000c0a8010ac0a8030a")
        selected = ethernet + ip + struct.pack("!HHHH", 43123, 5201, 8, 0)
        rejected = ethernet + ip + struct.pack("!HHHH", 43124, 5300, 8, 0)
        with tempfile.TemporaryDirectory() as temporary:
            path = Path(temporary) / "traffic.pcap"
            path.write_bytes(header + b"".join(
                struct.pack("<IIII", 1, 2, len(frame), len(frame)) + frame
                for frame in (selected, selected, rejected)
            ))
            self.assertEqual(udp_flows(path, "192.168.1.10", "192.168.3.10", 5201), {43123: 2})


if __name__ == "__main__":
    unittest.main()
