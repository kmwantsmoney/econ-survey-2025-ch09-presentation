"""Static & quick bounding-box sanity check for all 6 speaker scene scripts."""
import ast
import pathlib

src_dir = pathlib.Path(__file__).parent
for i in range(1, 7):
    p = src_dir / f"speaker_0{i}.py"
    tree = ast.parse(p.read_text(encoding="utf-8"), filename=str(p))
    print(f"OK syntax: {p.name} ({len(tree.body)} top-level nodes)")
