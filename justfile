# Unified VX + just toolchain entry point.

set shell := ["sh", "-cu"]
set windows-shell := ["powershell.exe", "-NoLogo", "-Command"]

default:
    @vx just@1.58 --list

# Verify the pinned VX and just toolchain and run contract tests.
toolchain-ci:
    vx just@1.58 --version
    vx python -m unittest discover -s tests -v

# Run the standard-library driver contract tests.
test:
    vx python -m unittest discover -s tests -v
