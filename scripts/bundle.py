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
    "office/cloud.py",
    "office/cloud_files.py",
    "tests/test_cloud_preview.py",
    "src/CloudDraft.vue",
    "src/AccountAssistant.vue",
    "src/documentAgent.ts",
    "src/App.vue",
    "src/OfficeBadge.vue",
    "src/Word.vue",
    "src/paper.ts",
    "src/PaperTools.vue",
    "src/InsertTools.vue",
    "src/equation.ts",
    "office/equation.py",
    "src/ColorPalette.vue",
    "src/FontDialog.vue",
    "src/PageSetupDialog.vue",
    "src/PageNumberMenu.vue",
    "src/pageNumbers.ts",
    "src/SplitCellDialog.vue",
    "src/DeleteCellDialog.vue",
    "src/TabsDialog.vue",
    "src/ParagraphDialog.vue",
    "src/word.ts",
    "src/wordModel.ts",
    "src/word.css",
    "src/paginate.ts",
    "src/formula.ts",
    "src/ExcelTools.vue",
    "src/PptTools.vue",
    "src/ContextMenu.vue",
    "src/DrawPad.vue",
    "office/word.py",
    "office/paper_io.py",
    "office/docx_io.py",
    "office/xlsx_io.py",
    "office/pptx_io.py",
    "src/Review.vue",
    "src/Ribbon.vue",
    "src/style.css",
    "src/web-office.css",
    "src/main.ts",
    "src/session.ts",
    "scripts/bundle.py",
    "scripts/accept.mjs",
    "scripts/word_cases.mjs",
    "scripts/paper_cases.mjs",
    "scripts/table_cases.mjs",
    "scripts/image_cases.mjs",
    "scripts/equation_cases.mjs",
    "scripts/layout_cases.mjs",
    "scripts/structure_cases.mjs",
    "scripts/ref_comment_cases.mjs",
    "scripts/section_cases.mjs",
    "scripts/advanced_edit_cases.mjs",
    "scripts/academic_cases.mjs",
    "scripts/review_refine_cases.mjs",
    "scripts/agent_cases.mjs",
    "scripts/excel_cases.mjs",
    "scripts/ppt_cases.mjs",
    "scripts/office_tree.py",
    "tests/test_store.py",
    "tests/test_word.py",
    "tests/test_paper.py",
    "tests/test_xlsx.py",
    "tests/test_pptx.py",
    "integration/test_homepage.py",
]
notices = root / "dist/THIRD-PARTY-NOTICES.txt"
notices.write_text(
    "\n\n".join(
        package
        + "\n"
        + (root / "node_modules" / package / "LICENSE").read_text(encoding="utf-8")
        for package in (
            "vue",
            "@lucide/vue",
            "prosemirror-commands",
            "prosemirror-keymap",
            "prosemirror-model",
            "prosemirror-state",
            "prosemirror-view",
            "prosemirror-transform",
            "orderedmap",
            "w3c-keyname",
        )
    ),
    encoding="utf-8",
)
with ZipFile(root / "dist/core-office-source.zip", "w", ZIP_DEFLATED) as bundle:
    for name in names:
        bundle.write(root / name, name)
    bundle.write(notices, notices.name)
    for path in sorted((root / "docs").glob("0[1-6]-*.md")):
        bundle.write(path, path.relative_to(root))
