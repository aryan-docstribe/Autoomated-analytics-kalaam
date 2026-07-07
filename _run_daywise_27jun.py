"""One-shot runner: generates daywise performance for 01-Jun to 27-Jun-2026."""
import sys
from io import StringIO
sys.stdin = StringIO("01-06-2026\n27-06-2026\n")

import continental_counsellor_daywise_performance as m
m.main()
