"""Create a source offer from an explicit allowlist, never from runtime data."""

from pathlib import Path
from zipfile import ZIP_DEFLATED, ZipFile

root = Path(__file__).resolve().parents[1]
names = [
    "LICENSE",
    "README.md",
    "AGENTS.md",
    ".gitignore",
    "index.html",
    "package.json",
    "package-lock.json",
    "tsconfig.json",
    "vite.config.ts",
    "pyproject.toml",
    "uv.lock",
    "office/__init__.py",
    "office/store.py",
    "office/demo.py",
    "office/web.py",
    "src/App.vue",
    "src/Review.vue",
    "src/Ribbon.vue",
    "src/style.css",
    "src/main.ts",
    "src/session.ts",
    "scripts/bundle.py",
    "scripts/accept.mjs",
    "tests/test_store.py",
    "integration/test_homepage.py",
]
notices = root / "dist/THIRD-PARTY-NOTICES.txt"
notices.write_text(
    "\n\n".join(
        package
        + "\n"
        + (root / "node_modules" / package / "LICENSE").read_text(encoding="utf-8")
        for package in ("vue", "@lucide/vue")
    ),
    encoding="utf-8",
)
with ZipFile(root / "dist/core-office-source.zip", "w", ZIP_DEFLATED) as bundle:
    for name in names:
        bundle.write(root / name, name)
    bundle.write(notices, notices.name)
    for path in sorted((root / "docs").glob("0[1-6]-*.md")):
        bundle.write(path, path.relative_to(root))
