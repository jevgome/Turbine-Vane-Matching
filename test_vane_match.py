import itertools
import random
import unittest

from vane_match import _stats, match_vanes


class TestMatch(unittest.TestCase):
    def test_against_brute_force(self):
        rng = random.Random(1)
        for t in range(40):
            n = rng.randint(2, 8)
            cc = [rng.gauss(5, .1) for _ in range(n)]
            cv = [rng.gauss(5, .1) for _ in range(n)]
            best = min(
                _stats([cc[o[k - 1]] + cv[o[k]] for k in range(n)])[1]
                for p in itertools.permutations(range(1, n)) for o in [(0, *p)])
            r = match_vanes(cc, cv, time_limit=0.1)
            self.assertEqual(sorted(r.order), list(range(n)))
            self.assertAlmostEqual(r.std, best, places=9)
            self.assertGreaterEqual(r.std, r.bound_std - 1e-12)

    def test_identical_vanes(self):
        r = match_vanes([5.0] * 10, [4.0] * 10)
        self.assertEqual(r.spread, 0)
        self.assertTrue(r.proven)

    def test_bad_input(self):
        for cc, cv in [([1], [1]), ([1, 2], [1]), ([1, float("nan")], [1, 2])]:
            with self.assertRaises(ValueError):
                match_vanes(cc, cv)


if __name__ == "__main__":
    unittest.main()
