# Turbine vane matching

Orders turbine vanes around a ring so the flow areas between them are as equal as possible.

**[Try the demo](https://jevgome.github.io/Turbine-Vane-Matching/)** (works on phones; data stays in your browser)

Each gap is taken as `cc` of one vane + `cv` of the next, with the last vane wrapping to the
first. Check that this matches your own procedure before using it on real parts.

- `docs/`: the web demo. Test with `node --test docs/matcher.test.js`.
- `excel/`: the Excel add-in. See [excel/README.md](excel/README.md).
- `vane_match.py`: the command-line version. Test with `python3 -m unittest`.

      python3 vane_match.py example_vanes.csv -o order.csv

`example_vanes.csv` and the demo's example list are made-up data.
