"""Tests for the three-state status check (08/12/2026).

The server answers good, bad, or neither: for a device with no recent
reading it says {"status": "no_data", "reason": "No battery reading in the
last 24 hours"} (seen on the Greek staging server, 08/12/2026). Such a
device used to be printed as «ΑΔΥΝΑΜΗ». No network: requests.post is
replaced.

    python -m unittest test_status_checker
"""
from __future__ import annotations

import unittest
from unittest import mock

import status_checker as sc


class _Resp:
    def __init__(self, status_code=200, body=None, headers=None):
        self.status_code = status_code
        self._body = body
        self.headers = headers or {}
        self.text = str(body)

    def json(self):
        if isinstance(self._body, Exception):
            raise self._body
        return self._body


def _check(*responses):
    """check_battery-like call with requests.post answering `responses` in turn."""
    seq = list(responses)
    with mock.patch.object(sc, "API_KEY", "test-key"), \
         mock.patch.object(sc.requests, "post", side_effect=lambda *a, **k: seq.pop(0)), \
         mock.patch.object(sc.time, "sleep"), \
         mock.patch.object(sc, "note_gave_up") as gave_up, \
         mock.patch("builtins.print"):
        result = sc.check_status(
            "123", endpoint="battery_status", log_label="Battery",
            explain_good="Η μπαταρία είναι ΚΑΛΗ ({latest}).",
            explain_bad="Η μπαταρία είναι ΑΔΥΝΑΜΗ ({latest}).",
            metrics=(("Battery Voltage", "latest"),))
    return result, gave_up.call_count


class VerdictTests(unittest.TestCase):
    def test_words(self):
        v = lambda status: sc.verdict_of({"status": status}, sc.BASE_PASS_WORDS)
        self.assertIs(v("good"), True)
        self.assertIs(v("Within range"), True)
        self.assertIs(v("bad"), False)
        self.assertIs(v("κακή"), False)
        self.assertIs(v("low_battery"), False)
        for none in ("no_data", "unknown", "", "something new", "undefined"):
            self.assertIsNone(v(none), none)

    def test_words_ignore_accents_and_match_whole_words(self):
        v = lambda status: sc.verdict_of({"status": status}, sc.BASE_PASS_WORDS + ("καλό",))
        for bad in ("ΑΔΥΝΑΜΗ", "ΕΚΤΟΣ ΟΡΙΩΝ", "abnormal", "anomaly", "faulty", "offline",
                    "warning", "disconnected", "not ok", "not good"):
            self.assertIs(v(bad), False, bad)
        for none in ("below threshold", "slow", "flow", "allowed", "no reading within 24 hours"):
            self.assertIsNone(v(none), none)
        self.assertIs(v("ΚΑΛΟ"), True)

    def test_boolean_ok_wins(self):
        self.assertIs(sc.verdict_of({"ok": False, "status": "good"}, sc.BASE_PASS_WORDS), False)
        self.assertIs(sc.verdict_of({"ok": True, "status": "no_data"}, sc.BASE_PASS_WORDS), True)

    def test_reasons_in_greek(self):
        self.assertEqual(sc.reason_text("No battery reading in the last 24 hours"),
                         "Δεν υπάρχουν μετρήσεις μπαταρίας τις τελευταίες 24 ώρες")
        self.assertEqual(sc.reason_text("No recent acceleration reading."),
                         "Δεν υπάρχουν πρόσφατες μετρήσεις επιτάχυνσης")
        self.assertEqual(sc.reason_text("No strain reading since Monday"),
                         "Δεν υπάρχουν πρόσφατες μετρήσεις")
        self.assertEqual(sc.reason_text("Something unexpected"), sc.NO_VERDICT_DEFAULT)
        self.assertEqual(sc.reason_text(""), sc.NO_VERDICT_DEFAULT)


class CheckStatusTests(unittest.TestCase):
    def test_no_data_is_no_verdict_not_bad(self):
        r, gave_up = _check(_Resp(200, {"status": "no_data",
                                        "reason": "No battery reading in the last 24 hours"}))
        self.assertFalse(r["ok"])
        self.assertIsNone(r["verdict"])
        self.assertEqual(r["reason"], "Δεν υπάρχουν μετρήσεις μπαταρίας τις τελευταίες 24 ώρες")
        self.assertNotIn("ΑΔΥΝΑΜΗ", r["explain"])
        self.assertEqual(gave_up, 0)

    def test_good_and_bad(self):
        good, _ = _check(_Resp(200, {"status": "good", "latest": "2.921 V",
                                     "latest_time": "2026-12-08 10:25:38"}))
        self.assertTrue(good["ok"])
        self.assertIs(good["verdict"], True)
        self.assertIn("ΚΑΛΗ", good["explain"])
        self.assertEqual(good["latest_time"], "2026-12-08 10:25:38")
        bad, _ = _check(_Resp(200, {"status": "bad", "latest": "2.1 V"}))
        self.assertIs(bad["verdict"], False)
        self.assertIn("ΑΔΥΝΑΜΗ", bad["explain"])

    def test_200_with_error_is_a_failed_check(self):
        r, gave_up = _check(_Resp(200, {"error": "device not found"}))
        self.assertEqual(set(r), {"ok", "error"})
        self.assertTrue(r["error"].startswith("invalid response"))
        self.assertEqual(gave_up, 0)
        r, _ = _check(_Resp(200, ValueError("not json")))
        self.assertTrue(r["error"].startswith("invalid response"))

    def test_503_is_retried(self):
        r, gave_up = _check(_Resp(503), _Resp(200, {"status": "good", "latest": "2.9 V"}))
        self.assertTrue(r["ok"])
        self.assertEqual(gave_up, 0)

    def test_last_503_is_a_give_up(self):
        r, gave_up = _check(*[_Resp(503) for _ in range(sc.MAX_ATTEMPTS)])
        self.assertEqual(r.get("status_code"), 503)
        self.assertEqual(gave_up, 1)

    def test_retry_after_is_capped(self):
        seq = [_Resp(503, headers={"Retry-After": "999999"}),
               _Resp(200, {"status": "good", "latest": "2.9 V"})]
        with mock.patch.object(sc, "API_KEY", "test-key"), \
             mock.patch.object(sc.requests, "post", side_effect=lambda *a, **k: seq.pop(0)), \
             mock.patch.object(sc.time, "sleep") as sleep, \
             mock.patch("builtins.print"):
            r = sc.check_status("123", endpoint="battery_status", log_label="Battery",
                                explain_good="{latest}", explain_bad="{latest}",
                                metrics=(("Battery Voltage", "latest"),))
        self.assertTrue(r["ok"])
        self.assertEqual(sleep.call_args[0][0], sc.MAX_RETRY_AFTER_SECONDS)

    def test_unrecognised_status_is_shown_not_called_no_verdict(self):
        r, gave_up = _check(_Resp(200, {"status": "calibrating", "latest": "2.9 V"}))
        self.assertIsNone(r["verdict"])
        self.assertEqual(r["reason"], "Απάντηση του διακομιστή: «calibrating»")
        self.assertEqual(gave_up, 0)

    def test_404_is_not_retried(self):
        r, gave_up = _check(_Resp(404, {"error": "no such device"}))
        self.assertEqual(r.get("status_code"), 404)
        self.assertEqual(gave_up, 0)


class TableRowTests(unittest.TestCase):
    """main._checked_bad / _checked_unknown decide the table row."""

    @classmethod
    def setUpClass(cls):
        with mock.patch("builtins.print"):
            import main
        cls.main = main

    def test_rows(self):
        m = self.main
        unknown = {"ok": False, "verdict": None, "metrics": {"Battery Voltage": ""},
                   "reason": "Δεν υπάρχουν μετρήσεις μπαταρίας τις τελευταίες 24 ώρες"}
        bad = {"ok": False, "verdict": False, "metrics": {"Battery Voltage": "2.1 V"}}
        legacy_bad = {"ok": False, "metrics": {"Battery Voltage": "2.1 V"}}
        failed = {"ok": False, "error": "invalid response: device not found"}
        self.assertFalse(m._checked_bad(unknown))
        self.assertTrue(m._checked_unknown(unknown))
        self.assertTrue(m._checked_bad(bad))
        self.assertFalse(m._checked_unknown(bad))
        self.assertTrue(m._checked_bad(legacy_bad))
        self.assertFalse(m._checked_bad(failed))
        self.assertFalse(m._checked_unknown(failed))
        self.assertIn("έγκυρη απάντηση", m._check_failure_text(failed))


if __name__ == "__main__":
    unittest.main()
