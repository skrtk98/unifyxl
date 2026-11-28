"""Sphinx configuration for the unifyxl documentation."""

from __future__ import annotations

import tomllib
from pathlib import Path

ROOT = Path(__file__).resolve().parent.parent

# -- Project information -----------------------------------------------------

project = "unifyxl"
author = "skrtk98"
copyright = "skrtk98"
release = tomllib.loads((ROOT / "pyproject.toml").read_text(encoding="utf-8"))["project"]["version"]
version = release

# -- General configuration ---------------------------------------------------

extensions = [
    "sphinx.ext.autodoc",
    "sphinx.ext.napoleon",
    "sphinx.ext.viewcode",
    "sphinx.ext.intersphinx",
]

exclude_patterns = ["_build"]

# Google style docstrings only.
napoleon_google_docstring = True
napoleon_numpy_docstring = False
napoleon_use_rtype = False
napoleon_attr_annotations = True

autodoc_member_order = "bysource"
autodoc_typehints = "description"
autodoc_typehints_description_target = "documented_params"
autodoc_default_options = {
    "members": True,
    "exclude-members": "__init__, __new__, replace",
}

intersphinx_mapping = {
    "python": ("https://docs.python.org/3", None),
}

# -- HTML output -------------------------------------------------------------

html_theme = "furo"
html_title = f"unifyxl {release}"
html_static_path: list[str] = []
html_theme_options = {
    "source_repository": "https://github.com/skrtk98/unifyxl/",
    "source_branch": "main",
    "source_directory": "docs/",
}

# -- Cross references ----------------------------------------------------------

# The public classes are defined in submodules (unifyxl._base, unifyxl.styles,
# ...) but documented under the package namespace.  Type hints refer to the
# defining module, so resolve e.g. "unifyxl.styles.Color" to "unifyxl.Color".


def _resolve_public_name(app, env, node, contnode):
    target = node.get("reftarget", "")
    if node.get("refdomain") != "py" or not target.startswith("unifyxl."):
        return None
    public = "unifyxl." + target.rsplit(".", 1)[-1]
    if public == target:
        return None
    domain = env.get_domain("py")
    return domain.resolve_xref(
        env, node["refdoc"], app.builder, node["reftype"], public, node, contnode
    )


def setup(app):
    app.connect("missing-reference", _resolve_public_name)
