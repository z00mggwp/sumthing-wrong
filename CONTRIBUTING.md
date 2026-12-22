# Contributing

`python build.py` makes `dist/SumThingWrong.oxt`. `bash tests/run.sh` installs it in a fresh profile of your LibreOffice and runs the tests there. Your own settings stay as they are.

The checks are in `src/Check.bas`. A new one needs a sheet in `tests/run.py` where it speaks up, and one that looks alike where it must stay quiet.

LibreOffice Basic has a few traps:

- `If ... Then ReDim Preserve ...` in one line takes the next line into the If. Write it in three lines.
- `And` and `Or` always evaluate both sides.
- A mistake in one procedure makes the whole module disappear. The tests then name the procedure.
