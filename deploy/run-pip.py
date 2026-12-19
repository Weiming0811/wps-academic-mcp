"""Run a verified pip wheel without installing pip or modifying global Python."""
import runpy
import sys

sys.path.insert(0, sys.argv.pop(1))
runpy.run_module("pip", run_name="__main__")
