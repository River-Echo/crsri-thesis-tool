"""Private CLI for the AI workflow and isolated Word subprocesses."""
import sys

from crsri.cli import main

if __name__ == "__main__":
    if len(sys.argv)==3 and sys.argv[1]=="--word-worker":
        from crsri.word import worker
        raise SystemExit(worker(sys.argv[2]))
    raise SystemExit(main())
