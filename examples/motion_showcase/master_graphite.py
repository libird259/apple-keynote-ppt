"""Conform a 1080p presentation with its original silent Blender shot."""
import argparse
import json
import sys
from pathlib import Path

sys.path.insert(0, str(Path(__file__).resolve().parents[2]))
from scripts.video_master import locate, master, samples

__all__ = ["locate", "master", "samples"]

if __name__ == "__main__":
    parser = argparse.ArgumentParser(description=__doc__)
    parser.add_argument("source", type=Path)
    parser.add_argument("target", type=Path)
    parser.add_argument("--insert", type=Path, help="Original silent 1080p60 shot")
    args = parser.parse_args()
    print(json.dumps(master(args.source, args.target, args.insert)))
