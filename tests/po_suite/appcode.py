"""Gets single functions out of app.py. Importing app.py would run the whole page and call Odoo,
so this reads the file and keeps only the imports, the CONSTANTS and the functions."""
import ast
from pathlib import Path

APP = Path(__file__).resolve().parents[2] / "app.py"


def load() -> dict:
    keep = []
    for node in ast.parse(APP.read_text(encoding="utf-8")).body:
        if isinstance(node, (ast.Import, ast.ImportFrom)):
            keep.append(node)
        elif isinstance(node, ast.FunctionDef):
            node.decorator_list = []                # no Streamlit cache around the function
            keep.append(node)
        elif isinstance(node, ast.Assign) and all(isinstance(t, ast.Name) and t.id.isupper() for t in node.targets):
            keep.append(node)
    space = {"__file__": str(APP), "__name__": "app_functions"}
    exec(compile(ast.Module(keep, []), str(APP), "exec"), space)      # noqa: S102 - our own file
    return space
