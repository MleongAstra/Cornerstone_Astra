import argparse
import os

from akv_env import load_keyvault_env


def main():
    parser = argparse.ArgumentParser()
    parser.add_argument("--required", nargs="+", required=True)
    args = parser.parse_args()

    loaded = load_keyvault_env()
    missing = [name for name in args.required if not os.environ.get(name)]
    if missing:
        raise SystemExit(f"Missing required environment variables after AKV load: {', '.join(missing)}")

    print(f"Loaded {len(loaded)} AKV secrets; required variables are present.")


if __name__ == "__main__":
    main()
