"""Round-trip an INC file through the Python `inccsv` library: read, then write."""

import sys

import inccsv

inp, out = sys.argv[1], sys.argv[2]
f = inccsv.read_inc(inp)
inccsv.write_inc(out, f.rows, metadata=f.metadata)
print(f"PY ok: {inp} -> {out}")
