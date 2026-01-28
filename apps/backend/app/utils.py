from pptx import Presentation
from pptx.util import Inches, Pt
from pptx.chart.data import CategoryChartData
from pptx.enum.chart import XL_CHART_TYPE
import os
import datetime
import logging
from typing import List, Dict, Any, Optional, Union
from pathlib import Path

# Configure logging
logger = logging.getLogger(__name__)

class SlideCreationError(Exception):
    """Custom exception for slide creation errors."""
    pass

class SlideOperationError(Exception):
    """Custom exception for slide operation errors."""
    pass

class PPTBuilder:
    """
    A robust PowerPoint presentation builder with error handling and logging.
    
    This class provides methods to create, modify, and manage PowerPoint presentations
    with comprehensive error handling and logging capabilities.
    """
    
    def __init__(self, filename: Optional[str] = None, output_dir: Optional[Union[str, Path]] = None):
        """
        Initialize the PPTBuilder.
        
        Args:
            filename: Optional custom filename. If None, generates a timestamped name.
            output_dir: Optional output directory. If None, uses current directory.
        """
        self.timestamp = datetime.datetime.now().strftime("%Y%m%d_%H%M%S")
        
        if filename:
            self.filename = filename if filename.endswith('.pptx') else f"{filename}.pptx"
        else:
            self.filename = f"hr_report_{self.timestamp}.pptx"
        
        if output_dir:
            output_path = Path(output_dir)
            output_path.mkdir(parents=True, exist_ok=True)
            self.filename = str(output_path / self.filename)
        
        self.prs = Presentation()
        self._slide_count = 0
        logger.info(f"PPTBuilder initialized with filename: {self.filename}")

    def _validate_slide_index(self, index: int, operation: str) -> None:
        """Validate slide index for operations."""
        if not isinstance(index, int):
            raise TypeError(f"Slide index must be an integer, got {type(index)}")
        if index < 0:
            raise ValueError(f"Slide index cannot be negative: {index}")
        if index >= len(self.prs.slides):
            raise IndexError(f"Slide index {index} is out of bounds. Total slides: {len(self.prs.slides)}")

    def _log_operation(self, operation: str, details: str) -> None:
        """Log slide operations."""
        logger.info(f"{operation}: {details}")

    def save(self) -> str:
        """
        Save the presentation to disk.
        
        Returns:
            The full path to the saved file.
            
        Raises:
            SlideOperationError: If saving fails.
        """
        try:
            self.prs.save(self.filename)
            self._log_operation("Presentation saved", f"File: {self.filename}")
            return self.filename
        except Exception as e:
            error_msg = f"Failed to save presentation: {str(e)}"
            logger.error(error_msg)
            raise SlideOperationError(error_msg) from e

    def delete_slide(self, index: int) -> None:
        """
        Delete a slide at the specified index.
        
        Args:
            index: The 0-based index of the slide to delete.
            
        Raises:
            SlideOperationError: If deletion fails.
        """
        try:
            self._validate_slide_index(index, "delete")
            
            # Get the slide ID before deletion for logging
            slide_id = self.prs.slides._sldIdLst[index].rId
            
            # Remove the slide
            self.prs.slides.part.drop_rel(slide_id)
            del self.prs.slides._sldIdLst[index]
            
            self._slide_count = len(self.prs.slides)
            self._log_operation("Slide deleted", f"Index: {index}, Remaining slides: {self._slide_count}")
            
        except Exception as e:
            error_msg = f"Failed to delete slide at index {index}: {str(e)}"
            logger.error(error_msg)
            raise SlideOperationError(error_msg) from e

    def read_slide(self, index: int) -> str:
        """
        Read the content of a slide at the specified index.
        
        Args:
            index: The 0-based index of the slide to read.
            
        Returns:
            A string containing the slide content.
            
        Raises:
            SlideOperationError: If reading fails.
        """
        try:
            self._validate_slide_index(index, "read")
            
            slide = self.prs.slides[index]
            content_parts = []
            
            for shape in slide.shapes:
                if hasattr(shape, "text_frame") and shape.text_frame:
                    text = shape.text_frame.text.strip()
                    if text:
                        content_parts.append(text)
                elif hasattr(shape, "table") and shape.table:
                    table_content = self._extract_table_content(shape.table)
                    if table_content:
                        content_parts.append(table_content)
            
            content = "\n".join(content_parts) if content_parts else "No readable content found"
            self._log_operation("Slide read", f"Index: {index}, Content length: {len(content)}")
            
            return content
            
        except Exception as e:
            error_msg = f"Failed to read slide at index {index}: {str(e)}"
            logger.error(error_msg)
            raise SlideOperationError(error_msg) from e

    def _extract_table_content(self, table) -> str:
        """Extract content from a table shape."""
        try:
            rows = []
            for row in table.rows:
                row_content = [cell.text.strip() for cell in row.cells if cell.text.strip()]
                if row_content:
                    rows.append("\t".join(row_content))
            return "\n".join(rows)
        except Exception as e:
            logger.warning(f"Failed to extract table content: {str(e)}")
            return ""

    def _apply_markdown(self, text_frame, text: str) -> None:
        """
        Apply markdown formatting to a text frame.
        
        Args:
            text_frame: The text frame to format.
            text: The text with markdown formatting.
        """
        try:
            text_frame.clear()
            text_frame.word_wrap = True
            
            if not text:
                return
                
            # Split by bold markers
            parts = text.split('**')
            current_paragraph = text_frame.paragraphs[0]
            
            for i, part in enumerate(parts):
                if not part:  # Skip empty parts
                    continue
                    
                # Handle newlines
                sub_parts = part.split('\n')
                for j, sub_part in enumerate(sub_parts):
                    if j > 0:  # Add new paragraph for newlines
                        current_paragraph = text_frame.add_paragraph()
                    
                    if sub_part.strip():  # Only add non-empty text
                        run = current_paragraph.add_run()
                        run.text = sub_part
                        
                        # Apply bold formatting for odd-indexed parts
                        if i % 2 == 1:
                            run.font.bold = True
                            
        except Exception as e:
            logger.warning(f"Failed to apply markdown formatting: {str(e)}")
            # Fallback: just set the text without formatting
            text_frame.text = text

    def add_text_slide(self, title: str, body: str) -> None:
        """
        Add a text slide to the presentation.
        
        Args:
            title: The slide title.
            body: The slide body text (supports markdown).
            
        Raises:
            SlideCreationError: If slide creation fails.
        """
        try:
            slide = self.prs.slides.add_slide(self.prs.slide_layouts[6])  # blank layout
            
            # Add title
            title_box = slide.shapes.add_textbox(Inches(0.5), Inches(0.5), Inches(8), Inches(1))
            title_frame = title_box.text_frame
            title_run = title_frame.paragraphs[0].add_run()
            title_run.text = title
            title_run.font.size = Pt(24)
            title_run.font.bold = True
            
            # Add body
            body_box = slide.shapes.add_textbox(Inches(0.5), Inches(1.5), Inches(8), Inches(4))
            self._apply_markdown(body_box.text_frame, body)
            
            self._slide_count = len(self.prs.slides)
            self._log_operation("Text slide added", f"Title: {title}, Total slides: {self._slide_count}")
            
        except Exception as e:
            error_msg = f"Failed to create text slide '{title}': {str(e)}"
            logger.error(error_msg)
            raise SlideCreationError(error_msg) from e

    def add_two_column_slide(self, title: str, left_text: str, right_text: str) -> None:
        """
        Add a two-column slide to the presentation.
        
        Args:
            title: The slide title.
            left_text: The left column text.
            right_text: The right column text.
            
        Raises:
            SlideCreationError: If slide creation fails.
        """
        try:
            slide = self.prs.slides.add_slide(self.prs.slide_layouts[6])  # blank layout
            
            # Add title
            title_box = slide.shapes.add_textbox(Inches(0.5), Inches(0.5), Inches(8), Inches(1))
            title_frame = title_box.text_frame
            title_run = title_frame.paragraphs[0].add_run()
            title_run.text = title
            title_run.font.size = Pt(24)
            title_run.font.bold = True
            
            # Add left column
            left_box = slide.shapes.add_textbox(Inches(0.5), Inches(1.5), Inches(4), Inches(4))
            self._apply_markdown(left_box.text_frame, left_text)
            
            # Add right column
            right_box = slide.shapes.add_textbox(Inches(4.5), Inches(1.5), Inches(4), Inches(4))
            self._apply_markdown(right_box.text_frame, right_text)
            
            self._slide_count = len(self.prs.slides)
            self._log_operation("Two-column slide added", f"Title: {title}, Total slides: {self._slide_count}")
            
        except Exception as e:
            error_msg = f"Failed to create two-column slide '{title}': {str(e)}"
            logger.error(error_msg)
            raise SlideCreationError(error_msg) from e

    def add_chart_slide(self, title: str, chart_type: str, data: List[Dict[str, Any]]) -> None:
        """
        Add a chart slide to the presentation.
        
        Args:
            title: The slide title.
            chart_type: The type of chart ('bar', 'line', 'pie').
            data: List of dictionaries with 'label' and 'value' keys.
            
        Raises:
            SlideCreationError: If slide creation fails.
        """
        try:
            if not data:
                raise ValueError("Chart data cannot be empty")
                
            slide = self.prs.slides.add_slide(self.prs.slide_layouts[6])  # blank layout
            
            # Add title
            title_box = slide.shapes.add_textbox(Inches(0.5), Inches(0.5), Inches(8), Inches(1))
            title_frame = title_box.text_frame
            title_run = title_frame.paragraphs[0].add_run()
            title_run.text = title
            title_run.font.size = Pt(24)
            title_run.font.bold = True
            
            # Prepare chart data
            chart_data = CategoryChartData()
            chart_data.categories = [str(item.get("label", "")) for item in data]
            chart_data.add_series("Series 1", [float(item.get("value", 0)) for item in data])
            
            # Chart type mapping
            chart_type_map = {
                "bar": XL_CHART_TYPE.COLUMN_CLUSTERED,
                "line": XL_CHART_TYPE.LINE,
                "pie": XL_CHART_TYPE.PIE
            }
            
            if chart_type not in chart_type_map:
                raise ValueError(f"Unsupported chart type: {chart_type}. Supported types: {list(chart_type_map.keys())}")
            
            # Add chart
            x, y, cx, cy = Inches(1), Inches(1.5), Inches(8), Inches(4.5)
            slide.shapes.add_chart(
                chart_type_map[chart_type],
                x, y, cx, cy,
                chart_data
            )
            
            self._slide_count = len(self.prs.slides)
            self._log_operation("Chart slide added", f"Title: {title}, Chart type: {chart_type}, Total slides: {self._slide_count}")
            
        except Exception as e:
            error_msg = f"Failed to create chart slide '{title}': {str(e)}"
            logger.error(error_msg)
            raise SlideCreationError(error_msg) from e

    @property
    def slide_count(self) -> int:
        """Get the current number of slides."""
        return len(self.prs.slides)

    @property
    def file_path(self) -> str:
        """Get the full file path."""
        return self.filename

