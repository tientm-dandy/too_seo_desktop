"""Run as Python FILE rather than -c to avoid PowerShell quoting bugs."""
import struct
import sys

if __name__ == "__main__":
    ok = (sys.implementation.name == "cpython" and
          sys.version_info[:2] in ((3, 11), (3, 12), (3, 13)) and
          struct.calcsize("P") == 8)
    print(f"Python={sys.version.split()[0]} bits={struct.calcsize('P')*8} ok={ok}")
    raise SystemExit(0 if ok else 1)
