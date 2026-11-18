"""Пути проекта для генераторов документов и ассетов."""

from pathlib import Path

REPO_ROOT = Path(__file__).resolve().parent.parent

DOCS_DIR = REPO_ROOT / "docs"
DOCS_SOURCES_DIR = DOCS_DIR / "sources"
DOCS_REPORTS_DIR = DOCS_DIR / "reports"
DOCS_OUTPUT_DIR = DOCS_DIR / "output"

ASSETS_DIR = REPO_ROOT / "assets"
DIAGRAMS_DIR = ASSETS_DIR / "diagrams"
GENERATED_FIGS_DIR = ASSETS_DIR / "generated"
SCRIPTS_DIR = REPO_ROOT / "scripts"
DEFAULT_TOML_CONFIG = REPO_ROOT / "config.toml"

DEFAULT_VKR_DOCX = DOCS_OUTPUT_DIR / "Руководство_и_шаблон_ВКР.docx"
DEFAULT_VKR_PDF = DOCS_OUTPUT_DIR / "Руководство_и_шаблон_ВКР.pdf"

DEFAULT_GOST732_DOCX = DOCS_OUTPUT_DIR / "Руководство_и_шаблон_ГОСТ_7.32-2017.docx"
DEFAULT_GOST732_PDF = DOCS_OUTPUT_DIR / "Руководство_и_шаблон_ГОСТ_7.32-2017.pdf"

DEFAULT_VKR_DOTX = DOCS_OUTPUT_DIR / "Шаблон_ВКР.dotx"
DEFAULT_GOST732_DOTX = DOCS_OUTPUT_DIR / "Шаблон_ГОСТ_7.32-2017.dotx"


def ensure_generated_charts(force: bool = False) -> None:
    """Убедиться, что базовые диаграммы matplotlib сгенерированы в assets/generated/."""
    needed = [
        GENERATED_FIGS_DIR / "fig_chart1.png",
        GENERATED_FIGS_DIR / "fig_table_anatomy.png",
    ]
    if force or any(not p.exists() for p in needed):
        from scripts.generate_charts import generate_all_charts

        generate_all_charts()
