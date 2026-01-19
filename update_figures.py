#!/usr/bin/env python3
"""
Word Document Figure Updater
Updates all figures in a Word document with new versions from a specified folder.
Uses python-docx library (free and open source).
"""

import sys
import argparse
import shutil
from pathlib import Path
from datetime import datetime
from docx import Document


class FigureUpdater:
    def __init__(self, doc_path, figures_folder, output_folder=None):
        """
        Initialize the Figure Updater.

        Args:
            doc_path: Path to the Word document
            figures_folder: Path to folder containing new figures
            output_folder: Optional output folder (defaults to same as input doc)
        """
        self.doc_path = Path(doc_path)
        self.figures_folder = Path(figures_folder)
        self.output_folder = Path(output_folder) if output_folder else self.doc_path.parent

        # Validate inputs
        if not self.doc_path.exists():
            raise FileNotFoundError(f"Document not found: {self.doc_path}")
        if not self.figures_folder.exists():
            raise FileNotFoundError(f"Figures folder not found: {self.figures_folder}")

        # Create output folder if it doesn't exist
        self.output_folder.mkdir(parents=True, exist_ok=True)

        # Supported image extensions
        self.image_extensions = {'.png', '.jpg', '.jpeg', '.bmp', '.gif', '.tiff', '.tif', '.emf', '.wmf'}

    def get_figure_files(self):
        """
        Get all image files from the figures folder.
        Returns a dictionary mapping filename (without extension) to full path.
        """
        figure_files = {}
        for file_path in self.figures_folder.iterdir():
            if file_path.is_file() and file_path.suffix.lower() in self.image_extensions:
                # Store both with and without extension as keys for flexible matching
                figure_files[file_path.name.lower()] = file_path  # full filename
                figure_files[file_path.stem.lower()] = file_path  # filename without extension
        return figure_files

    def get_image_name_from_relationship(self, image_part):
        """
        Extract the original filename from the image part.
        """
        if hasattr(image_part, 'partname'):
            # Extract filename from the part name (e.g., '/word/media/image1.png')
            return Path(image_part.partname).name
        return None

    def update_figures(self):
        """
        Main method to update figures in the Word document.
        Returns tuple of (backup_path, updated_path, stats)
        """
        print(f"Loading document: {self.doc_path}")

        # Create backup first by copying the file
        timestamp = datetime.now().strftime("%Y%m%d_%H%M%S")
        backup_filename = f"{self.doc_path.stem}_backup_{timestamp}{self.doc_path.suffix}"
        backup_path = self.output_folder / backup_filename

        print(f"Creating backup: {backup_path}")
        shutil.copy2(self.doc_path, backup_path)

        # Now load the document for modification
        doc = Document(str(self.doc_path))

        # Get all available figure files
        figure_files = self.get_figure_files()
        print(f"Found {len(set(figure_files.values()))} image files in {self.figures_folder}")

        stats = {
            'total_images': 0,
            'updated': 0,
            'not_found': 0,
            'errors': 0
        }

        # Process all inline shapes (images) in the document
        print(f"\nProcessing images in document...")

        # Iterate through all paragraphs and tables to find inline shapes
        for paragraph in doc.paragraphs:
            self._process_paragraph(paragraph, figure_files, stats)

        # Also check images in tables
        for table in doc.tables:
            for row in table.rows:
                for cell in row.cells:
                    for paragraph in cell.paragraphs:
                        self._process_paragraph(paragraph, figure_files, stats)

        # Also check in headers and footers
        for section in doc.sections:
            # Header
            header = section.header
            for paragraph in header.paragraphs:
                self._process_paragraph(paragraph, figure_files, stats)

            # Footer
            footer = section.footer
            for paragraph in footer.paragraphs:
                self._process_paragraph(paragraph, figure_files, stats)

        # Save updated document
        updated_filename = f"{self.doc_path.stem}_updated{self.doc_path.suffix}"
        updated_path = self.output_folder / updated_filename

        print(f"\nSaving updated document to: {updated_path}")
        doc.save(str(updated_path))

        return backup_path, updated_path, stats

    def _process_paragraph(self, paragraph, figure_files, stats):
        """Process a single paragraph to find and update images."""
        if not hasattr(paragraph, '_element'):
            return

        # Find all inline shapes (images) in the paragraph
        from docx.oxml.ns import qn

        # Look for drawing elements that contain images
        for run in paragraph.runs:
            if not hasattr(run, '_element'):
                continue

            # Find all drawing elements in the run
            drawings = run._element.findall(qn('w:drawing'))

            for drawing in drawings:
                # Find inline shapes
                inline_shapes = drawing.findall(qn('wp:inline'))

                for inline in inline_shapes:
                    self._process_inline_shape(inline, run, figure_files, stats)

    def _process_inline_shape(self, inline, run, figure_files, stats):
        """Process a single inline shape (image) and update if match found."""
        from docx.oxml.ns import qn

        stats['total_images'] += 1

        # Try to get the image name from various places
        image_name = None
        rId = None

        # Look for the blip element which contains the image reference
        blip_elements = inline.findall(qn('.//a:blip'))

        if not blip_elements:
            print(f"  Warning: Could not find image reference in inline shape #{stats['total_images']}")
            stats['not_found'] += 1
            return

        blip = blip_elements[0]

        # Get the relationship ID
        rId = blip.get(qn('r:embed'))

        if not rId:
            print(f"  Warning: No relationship ID found for image #{stats['total_images']}")
            stats['not_found'] += 1
            return

        # Try to get description/alt text
        doc_pr = inline.find(qn('.//wp:docPr'))
        if doc_pr is not None:
            image_name = doc_pr.get('name') or doc_pr.get('descr')

        # Get the image part from the relationship
        try:
            # Access the document part that contains this run
            part = run.part
            image_part = part.related_parts[rId]

            # Get the original filename from the image part
            original_name = self.get_image_name_from_relationship(image_part)

            if not image_name and original_name:
                image_name = original_name

            # Try to find a matching figure file
            new_figure_path = self._find_matching_figure(
                image_name, original_name, figure_files
            )

            if new_figure_path:
                print(f"  Updating: {image_name or 'unnamed'} -> {new_figure_path.name}")

                # Read the new image
                with open(new_figure_path, 'rb') as img_file:
                    image_bytes = img_file.read()

                # Replace the image binary data in the image part
                image_part._blob = image_bytes

                stats['updated'] += 1
            else:
                print(f"  Warning: No matching figure found for '{image_name or original_name or 'unnamed'}'")
                stats['not_found'] += 1

        except Exception as e:
            print(f"  Error processing image '{image_name or 'unnamed'}': {e}")
            stats['errors'] += 1

    def _find_matching_figure(self, image_name, original_name, figure_files):
        """
        Try to find a matching figure file using various strategies.

        Args:
            image_name: Name from alt text or description
            original_name: Original filename from the image part
            figure_files: Dictionary of available figure files

        Returns:
            Path to matching figure file or None
        """
        # Strategy 1: Match by image name (with extension)
        if image_name and image_name.lower() in figure_files:
            return figure_files[image_name.lower()]

        # Strategy 2: Match by image name (without extension)
        if image_name:
            stem = Path(image_name).stem.lower()
            if stem in figure_files:
                return figure_files[stem]

        # Strategy 3: Match by original name (with extension)
        if original_name and original_name.lower() in figure_files:
            return figure_files[original_name.lower()]

        # Strategy 4: Match by original name (without extension)
        if original_name:
            stem = Path(original_name).stem.lower()
            if stem in figure_files:
                return figure_files[stem]

        return None

    def print_summary(self, stats):
        """Print summary of the update operation."""
        print("\n" + "="*60)
        print("UPDATE SUMMARY")
        print("="*60)
        print(f"Total images found in document: {stats['total_images']}")
        print(f"Images updated: {stats['updated']}")
        print(f"Images not found in folder: {stats['not_found']}")
        print(f"Errors encountered: {stats['errors']}")
        print("="*60)


def main():
    parser = argparse.ArgumentParser(
        description='Update figures in a Word document with new versions from a folder.',
        formatter_class=argparse.RawDescriptionHelpFormatter,
        epilog="""
Example usage:
  python update_figures.py document.docx ./figures
  python update_figures.py document.docx ./figures -o ./output
        """
    )

    parser.add_argument('document', help='Path to the Word document')
    parser.add_argument('figures_folder', help='Path to folder containing new figures')
    parser.add_argument('-o', '--output', help='Output folder (default: same as input document)')

    args = parser.parse_args()

    try:
        updater = FigureUpdater(args.document, args.figures_folder, args.output)
        backup_path, updated_path, stats = updater.update_figures()
        updater.print_summary(stats)

        print(f"\nSuccess!")
        print(f"  Backup: {backup_path}")
        print(f"  Updated: {updated_path}")

        return 0

    except Exception as e:
        print(f"Error: {e}", file=sys.stderr)
        import traceback
        traceback.print_exc()
        return 1


if __name__ == '__main__':
    sys.exit(main())
