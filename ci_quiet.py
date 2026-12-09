"""ci_quiet.py - runs one GitHub Actions step without showing its output, because a public repository's run logs can
be read by anyone and the transcription prints callers' numbers and what was said.

Used as the workflow's shell (defaults: run: shell: python3 ci_quiet.py {0}): GitHub writes each step's script to a
file and calls this with its path. The script runs under bash -e as usual; its output is thrown away. The public log
shows only "done" or "failed (exit N)". To see a step's output, run transcribe_calls.py on a PC.
"""
import sys, subprocess

def main(script):
    rc = subprocess.run(["bash", "-e", script], stdout=subprocess.DEVNULL, stderr=subprocess.DEVNULL).returncode
    print("done" if rc == 0 else f"failed (exit {rc})")
    return rc

if __name__ == "__main__":
    sys.exit(main(sys.argv[1]))
