"""The iterative progress callback: arguments, truthiness, failures and reentry."""

from __future__ import annotations

import gc
import unittest
import weakref
from typing import Any, List, Optional, Tuple

from formulon import FormulonError, IterativeProgressCallback, StatusCode, Workbook


def _cyclic(wb: Workbook) -> None:
    wb.update_iterative(enabled=True, max_iterations=100, max_change=0.0001)


def _enter_cycle(wb: Workbook) -> None:
    # Entering the cycle solves it from 0, which takes several sweeps; a calculation on the converged cycle
    # afterwards would run only one.
    wb.sheet(0).set_formula(0, 0, "=(A1+10)/2")


class IterativeProgressTests(unittest.TestCase):
    def test_a_return_value_is_read_by_truthiness(self) -> None:
        for returned, stops in (("keep going", False), (0, True), (None, False), (True, False), (False, True)):
            with self.subTest(returned=returned), Workbook.create_default() as wb:
                _cyclic(wb)
                calls = []

                def progress(*_args: Any, returned: Any = returned) -> Any:
                    calls.append(1)
                    return returned

                wb.set_iterative_progress(progress)
                _enter_cycle(wb)
                if stops:
                    self.assertEqual(len(calls), 1)
                else:
                    self.assertGreater(len(calls), 1)

    def test_the_callback_receives_iteration_residual_and_count(self) -> None:
        with Workbook.create_default() as wb:
            _cyclic(wb)
            seen: List[Tuple[Any, Any, Any]] = []
            callback: IterativeProgressCallback = lambda *args: seen.append(args)  # noqa: E731
            wb.set_iterative_progress(callback)
            _enter_cycle(wb)
            self.assertGreater(len(seen), 1)
            self.assertEqual([args[0] for args in seen], list(range(1, len(seen) + 1)))
            for iteration, residual, max_iterations in seen:
                self.assertIs(type(iteration), int)
                self.assertIs(type(residual), float)
                self.assertEqual(max_iterations, 100)
            self.assertLess(seen[-1][1], seen[0][1])
            self.assertAlmostEqual(wb.sheet(0).get_value("A1"), 10.0, places=3)

    def test_none_clears_and_a_new_callback_replaces(self) -> None:
        with Workbook.create_default() as wb:
            _cyclic(wb)
            first: List[int] = []
            second: List[int] = []
            wb.set_iterative_progress(lambda *_: first.append(1))
            wb.set_iterative_progress(lambda *_: second.append(1))
            _enter_cycle(wb)
            self.assertEqual(first, [])
            self.assertGreater(len(second), 1)
            wb.set_iterative_progress(None)
            wb.sheet(0).set_formula(0, 0, "=(A1+20)/2")
            count = len(second)
            self.assertAlmostEqual(wb.sheet(0).get_value("A1"), 20.0, places=3)
            self.assertEqual(len(second), count)
            wb.set_iterative_progress(None)

    def test_each_workbook_keeps_its_own_callback(self) -> None:
        with Workbook.create_default() as a, Workbook.create_default() as b:
            _cyclic(a)
            _cyclic(b)
            seen_a: List[int] = []
            seen_b: List[int] = []
            a.set_iterative_progress(lambda *_: seen_a.append(1))
            b.set_iterative_progress(lambda *_: seen_b.append(1))
            _enter_cycle(a)
            self.assertGreater(len(seen_a), 1)
            self.assertEqual(seen_b, [])
            _enter_cycle(b)
            self.assertGreater(len(seen_b), 1)

    def test_a_raised_exception_stops_the_solve_and_is_raised_by_the_call(self) -> None:
        with Workbook.create_default() as wb:
            _cyclic(wb)
            error = ValueError("stop here")
            calls: List[int] = []

            def progress(*_args: Any) -> None:
                calls.append(1)
                raise error

            wb.set_iterative_progress(progress)
            with self.assertRaises(ValueError) as caught:
                _enter_cycle(wb)
            self.assertIs(caught.exception, error)
            self.assertEqual(calls, [1])
            # The edit stays in effect and the workbook stays usable: re-entering the formula solves it again.
            self.assertEqual(wb.sheet(0).get_formula("A1"), "=(A1+10)/2")
            wb.set_iterative_progress(lambda *_: calls.append(1))
            _enter_cycle(wb)
            self.assertGreater(len(calls), 2)
            self.assertAlmostEqual(wb.sheet(0).get_value("A1"), 10.0, places=3)

    def test_an_exception_from_a_settings_edit_is_raised_by_that_edit(self) -> None:
        with Workbook.create_default() as wb:
            wb.sheet(0).set_formula(0, 0, "=(A1+10)/2")
            error = RuntimeError("settings")

            def progress(*_args: Any) -> None:
                raise error

            wb.set_iterative_progress(progress)
            with self.assertRaises(RuntimeError) as caught:
                _cyclic(wb)
            self.assertIs(caught.exception, error)
            self.assertTrue(wb.get_iterative().enabled)

    def test_a_keyboard_interrupt_stops_the_solve_and_propagates(self) -> None:
        with Workbook.create_default() as wb:
            _cyclic(wb)
            interrupt = KeyboardInterrupt()

            def progress(*_args: Any) -> None:
                raise interrupt

            wb.set_iterative_progress(progress)
            with self.assertRaises(KeyboardInterrupt) as caught:
                _enter_cycle(wb)
            self.assertIs(caught.exception, interrupt)
            wb.set_iterative_progress(None)
            _enter_cycle(wb)
            self.assertAlmostEqual(wb.sheet(0).get_value("A1"), 10.0, places=3)

    def test_a_falsy_value_whose_truth_test_raises_stops_the_solve(self) -> None:
        class Undecided:
            def __bool__(self) -> bool:
                raise LookupError("no answer")

        with Workbook.create_default() as wb:
            _cyclic(wb)
            wb.set_iterative_progress(lambda *_: Undecided())
            with self.assertRaises(LookupError):
                _enter_cycle(wb)

    def test_every_call_from_the_callback_is_refused(self) -> None:
        with Workbook.create_default() as wb, Workbook.create_default() as other:
            _cyclic(wb)
            sheet = wb.sheet(0)
            calls = {
                "Workbook.has_dirty_cells": wb.has_dirty_cells,
                "Workbook.has_pending_host_calls": wb.has_pending_host_calls,
                "Workbook.recalc": wb.recalc,
                "Workbook.set_iterative_progress": lambda: wb.set_iterative_progress(None),
                "Workbook.close": wb.close,
                "Sheet.name": lambda: sheet.name,
                "Sheet.get_value": lambda: sheet.get_value("A1"),
                "Workbook.list_sheets": other.list_sheets,
            }
            caught: List[Tuple[str, Optional[BaseException]]] = []

            def progress(*_args: Any) -> bool:
                if not caught:
                    for label, call in calls.items():
                        try:
                            call()
                        except FormulonError as error:
                            caught.append((label, error))
                        else:
                            caught.append((label, None))
                return True

            wb.set_iterative_progress(progress)
            _enter_cycle(wb)
            self.assertEqual([label for label, _ in caught], list(calls))
            for label, error in caught:
                with self.subTest(call=label):
                    assert error is not None
                    self.assertEqual(error.code, StatusCode.GRAPH_RECALC_REENTRANT)
                    self.assertEqual(
                        error.message, f"{label} cannot call a Workbook method from its iterative progress callback"
                    )
            self.assertFalse(wb.closed)
            self.assertAlmostEqual(sheet.get_value("A1"), 10.0, places=3)

    def test_a_callback_that_is_not_callable_keeps_the_installed_one(self) -> None:
        with Workbook.create_default() as wb:
            _cyclic(wb)
            seen: List[int] = []
            wb.set_iterative_progress(lambda *_: seen.append(1))
            with self.assertRaises(TypeError):
                wb.set_iterative_progress("not callable")  # type: ignore[arg-type]
            _enter_cycle(wb)
            self.assertGreater(len(seen), 1)

    def test_a_cleared_or_closed_workbook_releases_the_callback(self) -> None:
        class Progress:
            def __call__(self, *_args: Any) -> bool:
                return True

        for close in (False, True):
            with self.subTest(close=close):
                wb = Workbook.create_default()
                callback = Progress()
                ref = weakref.ref(callback)
                wb.set_iterative_progress(callback)
                del callback
                if close:
                    wb.close()
                else:
                    wb.set_iterative_progress(None)
                gc.collect()
                self.assertIsNone(ref())
                wb.close()


if __name__ == "__main__":
    unittest.main()
