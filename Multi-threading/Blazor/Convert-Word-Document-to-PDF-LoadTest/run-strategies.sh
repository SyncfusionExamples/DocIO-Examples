#!/bin/bash
# Runs every concurrency strategy for 4 and 10 conversions (same and different documents), 2 repetitions each.
# Usage: ./run-strategies.sh <docs-folder> <out-folder>
DOCS=${1:-/tmp/docs}
OUT=${2:-/tmp/out}
DLL="$(dirname "$0")/bin/Release/net8.0/LoadTest.dll"
for rep in 1 2; do
  for count in 4 10; do
    for mode in same diff; do
      for s in sequential taskrun parallel semaphore channel threads process processcapped; do
        dotnet "$DLL" strategy $s $count $mode "$DOCS" "$OUT" | grep '^STRAT' | sed "s/$/|rep$rep/"
      done
    done
  done
done
