from pathlib import Path
import pandas as pd
import json
import shutil

out = Path("dados_ia")
tmp = Path("dados_ia_tmp")
if tmp.exists():
    shutil.rmtree(tmp)
tmp.mkdir()
manifest = []
for i, path in enumerate(sorted(Path(".").glob("*.xlsx")), 1):
    with pd.ExcelFile(path, engine="openpyxl") as book:
        for j, sheet in enumerate(book.sheet_names, 1):
            df = pd.read_excel(book, sheet_name=sheet, header=None, dtype=object)
            parts = []
            for k, start in enumerate(range(0, max(len(df), 1), 1000), 1):
                name = f"base_{i:02d}_aba_{j:02d}_parte_{k:04d}.csv"
                df.iloc[start:start+1000].to_csv(tmp / name, index=False, header=False, encoding="utf-8")
                parts.append(name)
            manifest.append({"arquivo": path.name, "aba": sheet, "linhas": len(df), "colunas": len(df.columns), "partes": parts, "observacao": "Linhas originais sem cabeçalho artificial; valores armazenados no Excel."})
(tmp / "manifesto.json").write_text(json.dumps(manifest, ensure_ascii=False, indent=2), encoding="utf-8")
if out.exists():
    shutil.rmtree(out)
tmp.rename(out)
