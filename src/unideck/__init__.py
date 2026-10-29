"""unideck: build multi-slide PowerPoint decks from plots and text, fast.

    from unideck import Deck

    with Deck("results.pptx") as deck:
        deck.add_slide("title", title="Experiment results", subtitle="Batch 7")
        for fig, summary in zip(figures, summaries):
            deck.add_slide("image_text", image=fig, text=summary, title=fig.get_label())

Call ``unideck.help()`` (or ``deck.help()``) for a categorized API overview.
"""

from ._help import show_help as help
from .deck import Deck, Slide, TextOverflowWarning
from .images import render_image
from .templates import ImageSlot, SlideTemplate, TextBox
from .markup import md
from .render import RenderError
from .text import Numbered, Rich, Span
from .theme import TextStyle, Theme

# help is left out of __all__ so ``from unideck import *`` keeps the builtin.
__all__ = ["Deck", "ImageSlot", "Numbered", "RenderError", "Rich", "Slide", "SlideTemplate", "Span", "TextBox", "TextOverflowWarning",
           "TextStyle", "Theme", "md", "render_image"]
__version__ = "0.1.0"
