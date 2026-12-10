#!/usr/bin/env python3
"""Plan at most 15 pages per fresh worker; emit metadata only, never source text."""
import argparse
import json
import sys
from pathlib import Path


def make_chunks(total, pages=None, size=15):
    if total < 1 or not 1 <= size <= 15:
        raise ValueError('Require total >= 1 and chunk size 1..15')
    if pages is None:
        numbers = list(range(1, total + 1))
    else:
        numbers = set()
        for part in pages.split(','):
            ends = part.strip().split('-')
            if len(ends) > 2:
                raise ValueError(f'Invalid range: {part}')
            first, last = int(ends[0]), int(ends[-1])
            if not 1 <= first <= last <= total:
                raise ValueError(f'Range outside 1..{total}: {part}')
            numbers.update(range(first, last + 1))
        numbers = sorted(numbers)
    return [{'chunk': f'{i // size + 1:02}', 'pages': numbers[i:i + size],
             'page_spec': ','.join(map(str, numbers[i:i + size]))}
            for i in range(0, len(numbers), size)]


def main():
    sys.stdout.reconfigure(encoding='utf-8')
    parser = argparse.ArgumentParser(description=__doc__)
    parser.add_argument('source')
    parser.add_argument('--pages')
    parser.add_argument('--size', type=int, default=15)
    args = parser.parse_args()
    source = Path(args.source).resolve()
    if source.suffix.lower() == '.pptx':
        from pptx import Presentation
        total = len(Presentation(source).slides)
    elif source.suffix.lower() == '.pdf':
        import fitz
        with fitz.open(source) as doc:
            total = len(doc)
    else:
        parser.error('Expected .pdf or .pptx')
    print(json.dumps({'source': str(source), 'total_pages': total,
                      'chunks': make_chunks(total, args.pages, args.size)}, ensure_ascii=False))


if __name__ == '__main__':
    main()
