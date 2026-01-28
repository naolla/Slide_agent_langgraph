from schemas import TextSlide, TwoColumnSlide, ChartSlide, ChartDataItem
from typing import Union, Dict, Any, Optional, List, Literal
import logging
from functools import wraps
import time

# Configure logging
logging.basicConfig(level=logging.INFO)
logger = logging.getLogger(__name__)

def log_execution_time(func):
    """Decorator to log function execution time."""
    @wraps(func)
    def wrapper(*args, **kwargs):
        start_time = time.time()
        try:
            result = func(*args, **kwargs)
            execution_time = time.time() - start_time
            logger.info(f"{func.__name__} executed successfully in {execution_time:.4f}s")
            return result
        except Exception as e:
            execution_time = time.time() - start_time
            logger.error(f"{func.__name__} failed after {execution_time:.4f}s: {str(e)}")
            raise
    return wrapper

def validate_slide_creation_args(title: str, **kwargs) -> None:
    """Validate slide creation arguments."""
    if not title or not title.strip():
        raise ValueError("Title cannot be empty")
    
    # Check that at least one slide type is specified
    slide_types = ['body', 'left_text', 'right_text', 'chart_type', 'data']
    if not any(kwargs.get(slide_type) for slide_type in slide_types):
        raise ValueError("At least one slide type must be specified (body, left_text/right_text, or chart_type/data)")

@log_execution_time
def create_slide(title: str, 
                 body: Optional[str] = None, 
                 left_text: Optional[str] = None, 
                 right_text: Optional[str] = None, 
                 chart_type: Optional[Literal["bar", "line", "pie"]] = None, 
                 data: Optional[List[ChartDataItem]] = None) -> Dict[str, Any]:
    """
    Creates a slide based on the provided data.

    Args:
        title: The title of the slide.
        body: (Optional) Main text content for a text slide.
        left_text: (Optional) Text content for the left column of a two-column slide.
        right_text: (Optional) Text content for the right column of a two-column slide.
        chart_type: (Optional) Type of chart for a chart slide (e.g., "bar", "line", "pie").
        data: (Optional) List of ChartDataItem for a chart slide.

    Returns:
        A dictionary confirming the slide creation and its details, including the validated slide data.
        
    Raises:
        ValueError: If invalid arguments are provided or slide type cannot be determined.
    """
    # Validate input arguments
    validate_slide_creation_args(title, body=body, left_text=left_text, right_text=right_text, 
                                chart_type=chart_type, data=data)

    # Determine slide type and create appropriate slide
    slide_data: Union[TextSlide, TwoColumnSlide, ChartSlide]
    
    try:
        if body is not None:
            slide_data = TextSlide(title=title, body=body)
            logger.info(f"Creating text slide: {title}")
        elif left_text is not None and right_text is not None:
            slide_data = TwoColumnSlide(title=title, left_text=left_text, right_text=right_text)
            logger.info(f"Creating two-column slide: {title}")
        elif chart_type is not None and data is not None:
            slide_data = ChartSlide(title=title, chart_type=chart_type, data=data)
            logger.info(f"Creating chart slide: {title} with {chart_type} chart")
        else:
            raise ValueError(f"Unknown slide type for title '{title}' with provided arguments.")
    except Exception as e:
        logger.error(f"Failed to create slide '{title}': {str(e)}")
        raise ValueError(f"Slide creation failed for '{title}': {str(e)}")

    logger.info(f"Slide data validated successfully for title: {slide_data.title}")
    return {
        "status": "Slide data validated successfully", 
        "title": slide_data.title, 
        "slide_data": slide_data.dict()
    }

@log_execution_time
def delete_slide(index: int) -> Dict[str, Any]:
    """
    Delete Slide Tool

    Removes a slide from the current presentation by its 0-based index.
    Use this tool whenever the user asks to delete, remove, or erase a slide.
    
    Args:
        index: The 0-based index of the slide to delete (e.g., 0 for the first slide).

    Returns:
        A dictionary confirming the slide deletion.
        
    Raises:
        ValueError: If index is negative.
    """
    if index < 0:
        raise ValueError(f"Slide index cannot be negative: {index}")
    
    logger.info(f"Validating delete slide request for index: {index}")
    return {
        "status": "Delete slide request validated successfully", 
        "index": index
    }

@log_execution_time
def read_slide(index: int) -> Dict[str, Any]:
    """
    Read Slide Tool

    Reads the content of a slide from the current presentation by its 0-based index.
    Use this tool whenever the user asks to read, show, or display a slide.
    
    Args:
        index: The 0-based index of the slide to read (e.g., 0 for the first slide).

    Returns:
        A dictionary with the slide content.
        
    Raises:
        ValueError: If index is negative.
    """
    if index < 0:
        raise ValueError(f"Slide index cannot be negative: {index}")
    
    logger.info(f"Validating read slide request for index: {index}")
    return {
        "status": "Read slide request validated successfully", 
        "index": index
    }
