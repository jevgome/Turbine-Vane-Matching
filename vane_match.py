#!/usr/bin/env python3
"""Order turbine vanes around a ring so the flow areas are as equal as possible.

Passage k lies between the vane in slot k and the vane in slot k+1 (wrapping):

    area[k] = cc[vane in slot k] + cv[vane in slot k+1]

The mean area is the same for every order, so we minimise the sum of squared
deviations from it. Method:
  1. Pair the largest cc with the smallest cv, and so on. This is the best
     possible pairing, but may form several separate rings. Its cost is a
     lower bound on any valid answer.
  2. Merge the rings into one using the cheapest successor swaps.
  3. Improve with segment-exchange local search plus random kicks until the
     bound is reached or time runs out.

Usage: python3 vane_match.py vanes.csv [-o order.csv] [--time 5] [--seed 0]
The CSV needs columns id, cc, cv.
"""
import argparse
import csv
import math
import random
import sys
import time
from dataclasses import dataclass


@dataclass
class Result:
    order: list         # vane indices, slot by slot
    areas: list         # areas[k] is between slot k and slot k+1
    mean: float
    std: float
    spread: float       # max - min
    bound_std: float    # no arrangement can have a lower std than this
    bound_spread: float  # nor a lower spread than this
    proven: bool        # std reached the bound, so it is optimal


def _stats(areas):
    mean = math.fsum(areas) / len(areas)
    std = math.sqrt(math.fsum((a - mean) ** 2 for a in areas) / len(areas))
    return mean, std, max(areas) - min(areas)


def _initial_ring(cc, cv, succ):
    """Merge the cycles of succ into one, cheapest swap first."""
    n = len(cc)
    succ = succ[:]
    while True:
        label = [-1] * n
        count = 0
        for s in range(n):
            if label[s] < 0:
                i = s
                while label[i] < 0:
                    label[i] = count
                    i = succ[i]
                count += 1
        if count == 1:
            break
        _, i, j = min(
            ((cc[i] - cc[j]) * (cv[succ[j]] - cv[succ[i]]), i, j)
            for i in range(n) for j in range(i) if label[i] != label[j])
        succ[i], succ[j] = succ[j], succ[i]
    order = [0]
    while len(order) < n:
        order.append(succ[order[-1]])
    return order


def _descend(order, cc, cv, eps, deadline):
    """Exchange adjacent segments until no exchange helps."""
    n = len(order)
    improved = True
    while improved and time.monotonic() < deadline:
        improved = False
        a = [cc[v] for v in order]
        b = [cv[order[(k + 1) % n]] for k in range(n)]
        best, move = -eps, None
        # Cut after slots i<j<k: i joins j+1, k joins i+1, j joins k+1.
        for i in range(n - 2):
            ai, bi = a[i], b[i]
            for j in range(i + 1, n - 1):
                aj, bj = a[j], b[j]
                fixed = ai * (bj - bi) - aj * bj
                for k in range(j + 1, n):
                    d = fixed + aj * b[k] + a[k] * (bi - b[k])
                    if d < best:
                        best, move = d, (i, j, k)
        if move:
            i, j, k = move
            order = order[:i+1] + order[j+1:k+1] + order[i+1:j+1] + order[k+1:]
            improved = True
    return order


def match_vanes(cc, cv, time_limit=5.0, seed=0):
    """Return the best ring found as a Result."""
    n = len(cc)
    if n != len(cv):
        raise ValueError("cc and cv must have the same length")
    if n < 2:
        raise ValueError("need at least 2 vanes")
    if not all(math.isfinite(x) for x in [*cc, *cv]):
        raise ValueError("areas must be finite numbers")

    # Centre the values: sum of squares = constant + 2 * sum(cc_i * cv_next).
    mc, mv = math.fsum(cc) / n, math.fsum(cv) / n
    c, v = [x - mc for x in cc], [x - mv for x in cv]
    scale = math.fsum(x * x for x in c) + math.fsum(x * x for x in v)
    eps = 1e-12 * scale

    def cost(order):
        return math.fsum(c[order[k - 1]] * v[order[k]] for k in range(n))

    def areas_of(order):
        return [cc[order[k]] + cv[order[(k + 1) % n]] for k in range(n)]

    succ = [0] * n
    for i, j in zip(sorted(range(n), key=lambda i: c[i]),
                    sorted(range(n), key=lambda i: -v[i])):
        succ[i] = j
    bound = math.fsum(c[i] * v[succ[i]] for i in range(n))
    _, bound_std, bound_spread = _stats([cc[i] + cv[succ[i]] for i in range(n)])

    rng = random.Random(seed)
    deadline = time.monotonic() + time_limit
    best = _descend(_initial_ring(c, v, succ), c, v, eps, deadline)
    best_cost = cost(best)
    cur, cur_cost = best, best_cost
    tol = 1e-9 * scale
    while n > 3 and best_cost > bound + tol and time.monotonic() < deadline:
        trial = cur[:]
        for _ in range(rng.randint(1, 3)):
            i, j = rng.sample(range(n), 2)
            trial[i], trial[j] = trial[j], trial[i]
        trial = _descend(trial, c, v, eps, deadline)
        t = cost(trial)
        # Accept slightly worse rings occasionally to escape local optima.
        if t <= cur_cost or rng.random() < 0.05:
            cur, cur_cost = trial, t
        if t < best_cost:
            best, best_cost = trial, t

    areas = areas_of(best)
    return Result(best, areas, *_stats(areas), bound_std, bound_spread,
                  best_cost <= bound + tol)


def main():
    p = argparse.ArgumentParser(description="Match turbine vanes around a ring.")
    p.add_argument("csv", help="input CSV with columns id, cc, cv")
    p.add_argument("-o", "--output", help="write the order here (default: stdout)")
    p.add_argument("--time", type=float, default=5.0, help="search seconds")
    p.add_argument("--seed", type=int, default=0)
    args = p.parse_args()

    try:
        with open(args.csv, newline="", encoding="utf-8-sig") as f:
            rows = [{(k or "").strip().lower(): x for k, x in r.items()}
                    for r in csv.DictReader(f)]
        ids = [r["id"].strip() for r in rows]
        if len(set(ids)) != len(ids):
            raise ValueError("duplicate vane ids")
        cc, cv = [float(r["cc"]) for r in rows], [float(r["cv"]) for r in rows]
        r = match_vanes(cc, cv, args.time, args.seed)
    except KeyError as e:
        sys.exit(f"error: missing column {e}")
    except (OSError, ValueError, TypeError, AttributeError) as e:
        sys.exit(f"error: {e}")

    out = open(args.output, "w", newline="") if args.output else sys.stdout
    w = csv.writer(out)
    w.writerow(["slot", "id", "cc", "cv", "area_to_next"])
    for k, i in enumerate(r.order):
        w.writerow([k + 1, ids[i], cc[i], cv[i], f"{r.areas[k]:.6g}"])
    if args.output:
        out.close()

    _, s0, r0 = _stats([cc[i] + cv[(i + 1) % len(cc)] for i in range(len(cc))])
    print(f"mean area    {r.mean:.6g}\n"
          f"std dev      {r.std:.4g}  (input order {s0:.4g}, bound {r.bound_std:.4g})\n"
          f"max - min    {r.spread:.4g}  (input order {r0:.4g}, bound {r.bound_spread:.4g})\n"
          f"optimal      {'proven' if r.proven else 'not proven; compare std dev with bound'}",
          file=sys.stderr)


if __name__ == "__main__":
    main()
