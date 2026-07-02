import argparse
import runpy
import sys
from pathlib import Path

from akv_env import load_keyvault_env


def main():
    parser = argparse.ArgumentParser()
    parser.add_argument("script")
    parser.add_argument("script_args", nargs=argparse.REMAINDER)
    parser.add_argument("--repo-root", default=str(Path(__file__).resolve().parents[1]))
    args = parser.parse_args()

    repo_root = Path(args.repo_root).resolve()
    load_keyvault_env(repo_root=repo_root)

    script_path = Path(args.script)
    if not script_path.is_absolute():
        script_path = repo_root / script_path

    sys.argv = [str(script_path), *args.script_args]
    runpy.run_path(str(script_path), run_name="__main__")


if __name__ == "__main__":
    main()
