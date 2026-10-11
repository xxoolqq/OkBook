"""
Markdown parser using markdown-it-py.
Phân tích cú pháp Markdown thành token stream.

Extension points (populated by md_extensions modules):
- register_plugin(fn): append a markdown-it plugin applied by create_parser;
- register_preprocessor(fn): append a raw-text preprocessor fn(text) -> tokens | None;
  first non-None result wins and skips default md.parse.
"""

from markdown_it import MarkdownIt
from mdit_py_plugins.dollarmath import dollarmath_plugin
from mdit_py_plugins.footnote import footnote_plugin
from mdit_py_plugins.front_matter import front_matter_plugin


# ── Extension-point registries ───────────────────────────────────────
_parser_plugins: list = []      # fn(md) -> None
_preprocessors: list = []       # fn(text) -> list[Token] | None


def register_plugin(fn):
    """Register a markdown-it plugin to be applied by create_parser (idempotent)."""
    if fn not in _parser_plugins:
        _parser_plugins.append(fn)


def register_preprocessor(fn):
    """Register a raw-text preprocessor: fn(text) -> tokens | None.

    Preprocessors are tried in registration order; the first non-None result
    short-circuits and is returned. Falls through to default md.parse otherwise.
    """
    if fn not in _preprocessors:
        _preprocessors.append(fn)


def create_parser():
    """
    Create a configured markdown-it-py parser with all necessary plugins.
    Supports: tables, strikethrough, math ($...$, $$...$$), footnotes, front matter,
    plus any plugins registered via register_plugin().
    """
    md = MarkdownIt("commonmark", {"breaks": True, "html": True})

    # Enable built-in extensions
    md.enable("table")
    md.enable("strikethrough")

    # Enable math support: $inline$ and $$display$$
    md.use(dollarmath_plugin, double_inline=True)

    # Enable footnotes
    md.use(footnote_plugin)

    # Enable front matter (YAML)
    md.use(front_matter_plugin)

    # Apply registered extension plugins
    for fn in _parser_plugins:
        md.use(fn)

    return md


def parse_markdown(text):
    """
    Parse markdown text into a list of tokens.

    Runs registered preprocessors first (first non-None result wins);
    otherwise falls back to default md.parse.
    """
    for pre in _preprocessors:
        result = pre(text)
        if result is not None:
            return result
    md = create_parser()
    tokens = md.parse(text)
    return tokens


def render_html(text):
    """
    Render markdown text to HTML (for debugging/preview).

    Args:
        text: Raw markdown string

    Returns:
        HTML string
    """
    md = create_parser()
    return md.render(text)
