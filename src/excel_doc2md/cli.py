"""CLI entry point for excel-document2markdown."""

from __future__ import annotations

import json
from pathlib import Path

import click

from excel_doc2md import __version__
from excel_doc2md.config import load_config


@click.group()
@click.version_option(version=__version__, prog_name="excel-doc2md")
def main() -> None:
    """Convert Japanese grid-paper Excel design specs into AI-readable Markdown."""


@main.command("config-check")
@click.option(
    "--config",
    "config_path",
    type=click.Path(exists=True, dir_okay=False, path_type=Path),
    default=None,
    help="Optional local YAML config file overriding config/default.yaml.",
)
def config_check(config_path: Path | None) -> None:
    """Validate configuration and display effective settings with secrets redacted."""
    cfg = load_config(config_path=config_path)
    click.echo(json.dumps(cfg.redacted_dict(), ensure_ascii=False, indent=2))


if __name__ == "__main__":
    main()
