"""Command-line interface for MD2PPTX converter."""

import argparse
import sys
import os

from md2pptx.main import Pipeline


def main():
    parser = argparse.ArgumentParser(
        prog='md2pptx',
        description='Convert Markdown files to professional PowerPoint presentations using AI.',
    )
    subparsers = parser.add_subparsers(dest='command', help='Available commands')

    # Convert command
    convert_parser = subparsers.add_parser('convert', help='Convert a single markdown file')
    convert_parser.add_argument('input', help='Path to the input markdown (.md) file')
    convert_parser.add_argument('-t', '--template', required=True,
                               help='Path to the Slide Master PPTX template')
    convert_parser.add_argument('-o', '--output', default=None,
                               help='Output PPTX file path (default: {input_stem}_output.pptx)')
    convert_parser.add_argument('-v', '--verbose', action='store_true',
                               help='Show detailed progress')
    convert_parser.add_argument('--api-key', default=None,
                               help='Anthropic API key (default: ANTHROPIC_API_KEY env var)')

    # Batch command
    batch_parser = subparsers.add_parser('batch', help='Convert all markdown files in a directory')
    batch_parser.add_argument('input_dir', help='Directory containing .md files')
    batch_parser.add_argument('-t', '--template', required=True,
                             help='Path to the Slide Master PPTX template')
    batch_parser.add_argument('-o', '--output-dir', default=None,
                             help='Output directory (default: {input_dir}/outputs/)')
    batch_parser.add_argument('-v', '--verbose', action='store_true',
                             help='Show detailed progress')
    batch_parser.add_argument('--api-key', default=None,
                             help='Anthropic API key (default: ANTHROPIC_API_KEY env var)')

    args = parser.parse_args()

    if not args.command:
        parser.print_help()
        sys.exit(1)

    try:
        pipeline = Pipeline(
            template_path=args.template,
            api_key=args.api_key,
            verbose=args.verbose,
        )

        if args.command == 'convert':
            output = pipeline.convert(args.input, args.output)
            print(f"\nSuccess! Output saved to: {output}")

        elif args.command == 'batch':
            results = pipeline.batch_convert(args.input_dir, args.output_dir)
            print(f"\nBatch complete! Generated {len(results)} presentations.")

    except FileNotFoundError as e:
        print(f"Error: {e}", file=sys.stderr)
        sys.exit(1)
    except ValueError as e:
        print(f"Error: {e}", file=sys.stderr)
        sys.exit(1)
    except Exception as e:
        print(f"Error: {e}", file=sys.stderr)
        if args.verbose if hasattr(args, 'verbose') else False:
            import traceback
            traceback.print_exc()
        sys.exit(1)


if __name__ == '__main__':
    main()
