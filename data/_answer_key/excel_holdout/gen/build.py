import sys, importlib
mods = ["files_a", "files_b", "files_c", "files_d"]
sel = sys.argv[1:]
for m in mods:
    try:
        mod = importlib.import_module(m)
    except ModuleNotFoundError as e:
        if e.name == m:
            continue
        raise
    for f in mod.ALL:
        if not sel or f.__name__ in sel:
            print("build", f.__name__)
            f()
