"""Pipeline orchestrator - coordinates the full MD-to-PPTX conversion."""

import os
import time
import logging
from pathlib import Path

from md2pptx.parser.markdown_parser import MarkdownParser
from md2pptx.agents.quality_checker import QualityCheckerAgent
from md2pptx.layout.engine import LayoutEngine
from md2pptx.renderer.pptx_renderer import PPTXRenderer
from md2pptx.config import MAX_INPUT_SIZE

logger = logging.getLogger(__name__)


class Pipeline:
    """Main pipeline that orchestrates the full conversion."""

    def __init__(self, template_path: str, api_key: str = None, verbose: bool = False):
        self.template_path = template_path
        self.api_key = api_key or os.getenv('ANTHROPIC_API_KEY')
        self.verbose = verbose
        self.use_ai = bool(self.api_key)

        if not os.path.exists(template_path):
            raise FileNotFoundError(f"Template not found: {template_path}")

        if not self.use_ai:
            self._log("No API key found. Using rule-based fallback analyst.")

    def convert(self, md_path: str, output_path: str = None) -> str:
        """Convert a markdown file to PPTX.

        Args:
            md_path: Path to the input markdown file
            output_path: Optional output path. Defaults to {input_stem}_output.pptx

        Returns:
            Path to the generated PPTX file
        """
        md_path = Path(md_path)
        if not md_path.exists():
            raise FileNotFoundError(f"Markdown file not found: {md_path}")

        if output_path is None:
            output_path = md_path.parent / f"{md_path.stem}_output.pptx"
        output_path = Path(output_path)

        self._log(f"Starting conversion: {md_path.name}")
        start = time.time()

        # Step 1: Read and validate input
        self._log("Step 1/6: Reading markdown file...")
        raw_text = md_path.read_text(encoding='utf-8')
        byte_size = len(raw_text.encode('utf-8'))
        if byte_size > MAX_INPUT_SIZE:
            self._log(f"  Warning: File is {byte_size//(1024*1024)}MB, truncating to {MAX_INPUT_SIZE//(1024*1024)}MB")
            # Truncate to 5MB, cutting at last complete section
            raw_text = raw_text[:MAX_INPUT_SIZE]
            last_section = raw_text.rfind('\n## ')
            if last_section > len(raw_text) // 2:
                raw_text = raw_text[:last_section]

        # Step 2: Parse markdown
        self._log("Step 2/6: Parsing markdown structure...")
        parser = MarkdownParser()
        doc = parser.parse(raw_text)
        self._log(f"  Parsed: {doc.section_count} sections, {len(doc.all_tables)} tables, {doc.line_count} lines")

        # Step 3: Content analysis (AI or fallback)
        if self.use_ai:
            self._log("Step 3/6: AI content analysis (Claude)...")
            from md2pptx.agents.content_analyst import ContentAnalystAgent
            analyst = ContentAnalystAgent(api_key=self.api_key)
            storyline = analyst.analyze(doc)
        else:
            self._log("Step 3/6: Rule-based content analysis...")
            from md2pptx.agents.fallback_analyst import FallbackAnalyst
            analyst = FallbackAnalyst()
            storyline = analyst.analyze(doc)
        self._log(f"  Storyline: {len(storyline.slides)} slides planned")

        # Step 4: Quality check
        self._log("Step 4/6: Quality validation...")
        checker = QualityCheckerAgent(api_key=self.api_key)
        report = checker.validate(storyline)
        if report.issues:
            self._log(f"  Issues: {', '.join(report.issues)}")
        if report.suggestions:
            self._log(f"  Suggestions: {', '.join(report.suggestions)}")

        # Step 5: Layout engine
        self._log("Step 5/6: Computing slide layouts...")
        engine = LayoutEngine()
        blueprints = engine.create_blueprints(storyline)

        # Step 6: Render PPTX
        self._log("Step 6/6: Rendering PPTX...")
        renderer = PPTXRenderer(str(self.template_path))
        prs = renderer.render(storyline)

        # Save
        output_path.parent.mkdir(parents=True, exist_ok=True)
        prs.save(str(output_path))

        elapsed = time.time() - start
        self._log(f"Done! Generated {len(storyline.slides)} slides in {elapsed:.1f}s")
        self._log(f"Output: {output_path}")

        return str(output_path)

    def batch_convert(self, input_dir: str, output_dir: str = None) -> list[str]:
        """Convert all markdown files in a directory.

        Args:
            input_dir: Directory containing .md files
            output_dir: Output directory. Defaults to {input_dir}/outputs/

        Returns:
            List of generated PPTX file paths
        """
        input_dir = Path(input_dir)
        if output_dir is None:
            output_dir = input_dir / "outputs"
        output_dir = Path(output_dir)
        output_dir.mkdir(parents=True, exist_ok=True)

        md_files = sorted(input_dir.glob("*.md"))
        if not md_files:
            raise FileNotFoundError(f"No .md files found in {input_dir}")

        self._log(f"Batch converting {len(md_files)} markdown files...")
        results = []
        failures = []

        for i, md_file in enumerate(md_files, 1):
            self._log(f"\n{'='*60}")
            self._log(f"File {i}/{len(md_files)}: {md_file.name}")
            self._log(f"{'='*60}")

            output_path = output_dir / f"{md_file.stem}.pptx"
            try:
                result = self.convert(str(md_file), str(output_path))
                results.append(result)
            except Exception as e:
                self._log(f"FAILED: {e}")
                failures.append((md_file.name, str(e)))
                if self.verbose:
                    import traceback
                    traceback.print_exc()

        self._log(f"\n{'='*60}")
        self._log(f"Batch complete: {len(results)} succeeded, {len(failures)} failed")
        if failures:
            for name, error in failures:
                self._log(f"  FAILED: {name} - {error}")

        return results

    def _log(self, msg: str):
        if self.verbose:
            print(msg)
        logger.info(msg)
