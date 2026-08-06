# Round-trip an INC file through the Julia IncCSV.jl library: read, then write.
import Pkg
Pkg.activate(joinpath(@__DIR__, ".jl-env"); io=devnull)

using IncCSV
using DataFrames

inp = ARGS[1]
out = ARGS[2]

file = readinc(inp, DataFrame)
writeinc(out, table(file); metadata=metadata(file))
println("JL ok: ", inp, " -> ", out)
