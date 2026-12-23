def shared_modules_work(t):
    t.put("A1", [["x"], ["'007"]])

    t.same(t.run("coreRange.ValuesOf", t.ws.Range("A1:A2")), (("x",), ("007",)), "values")


CASES = {"core/shared": shared_modules_work}
