"""Тести з наперед відомою часовою діаграмою (статья СІТ, тест 4)."""
import numpy as np
import pytest
from simulation.priority_simulator import PriorityQueueSimulation


class _FixedArrivals:
    """Замість генератора: моменти надходження подій МРЧ задаються явно."""
    def __init__(self, arrivals, lam):
        self.arrivals, self.lam = arrivals, lam

    def random(self, n):
        return np.exp(-np.diff([0.0] + self.arrivals) * self.lam)


def _run(arrivals, s1, s2, lambda2, s2b):
    sim = PriorityQueueSimulation(seed=0)
    sim.rng = _FixedArrivals(arrivals, 1.0)
    cap = {}
    orig = sim._calculate_job_statistics

    def wrap(i_start, i_end, cnt2, t_start, t_end, arr1, arr2, sp1, sp2, ep1, ep2, ss1, ss2, es1, es2, D1, D2):
        cap.update(arr1=arr1, arr2=arr2[:cnt2 + 1], es1=es1, es2=es2[:cnt2 + 1])
        return orig(i_start, i_end, cnt2, t_start, t_end, arr1, arr2, sp1, sp2, ep1, ep2, ss1, ss2, es1, es2, D1, D2)
    sim._calculate_job_statistics = wrap
    sim.run_simulation_priority2_full(1.0, s1, s2, len(arrivals), 100.0, lambda2, s2b, 100.0)
    return cap


def test_isr_backlog_before_hard_event():
    c = _run([9.92, 9.95] + [40.0 + i for i in range(18)], 0.1, 1.0, 0.1, 0.5)
    assert c['es2'][1] - c['arr2'][1] == pytest.approx(0.72, abs=1e-9)   # s1 + s2b + j*s1 + δ, j=1, δ=0,02
    assert list(c['es1'][1:3]) == pytest.approx([11.72, 12.72])


def test_repeated_preemption():
    c = _run([1.0, 1.3, 1.6] + [30.0 + i for i in range(17)], 0.1, 1.0, 1e-9, 0.5)
    assert c['es1'][1] - c['arr1'][1] == pytest.approx(1.3, abs=1e-9)
    assert list(c['es1'][2:4]) == pytest.approx([3.3, 4.3])


def test_arrival_at_completion_instant():
    c = _run([14.0] + [60.0 + i for i in range(19)], 0.5, 5.5, 0.1, 1.0)
    assert c['es1'][1] - c['arr1'][1] == pytest.approx(6.0, abs=1e-9)    # завершення не вважається перерваним
    assert c['es2'][2] - c['arr2'][2] == pytest.approx(1.5, abs=1e-9)
