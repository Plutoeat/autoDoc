"""Bibliography builder (simplified -- generates formatted list, not full citation tracking)."""
from autodoc.builders.base import BaseBuilder
from autodoc.core.context import BuildContext


class BibliographyBuilder(BaseBuilder):
    def build(self, context, config):
        """Generate a bibliography list from entries."""
        doc = context.document.doc

        for i, entry in enumerate(config.entries, 1):
            # Format: [N] Author. Title. Publisher/Journal, Year.
            parts = []
            if entry.author:
                parts.append(entry.author)
            if entry.title:
                parts.append(entry.title)
            if entry.journal:
                parts.append(entry.journal)
                if entry.volume:
                    parts[-1] += f', {entry.volume}'
                if entry.pages:
                    parts[-1] += f': {entry.pages}'
            elif entry.publisher:
                parts.append(entry.publisher)
            if entry.year:
                parts.append(entry.year)
            if entry.url:
                parts.append(entry.url)

            text = f'[{i}] ' + '. '.join(parts) + '.'
            p = doc.add_paragraph(text, config.style)
