"""
Slide Agent - A LangGraph-based PowerPoint presentation builder.

This package provides a state-of-the-art, modular, OOP, and async-ready
agent architecture for creating, modifying, and managing PowerPoint presentations.

Main Components:
- SlideAgent: The main agent class for orchestrating slide operations
- SlideToolExecutor: Handles tool execution and slide operations
- PPTBuilder: Robust PowerPoint presentation builder with error handling
- AgentState: Manages agent state and message history
"""

from .main import (
    SlideAgent,
    SlideToolExecutor,
    AgentState,
    run_agent,
    rewrite_prompt_for_tools,
    main
)

from .tool import (
    create_slide,
    delete_slide,
    read_slide,
    log_execution_time,
    validate_slide_creation_args
)

from .utils import (
    PPTBuilder,
    SlideCreationError,
    SlideOperationError
)

from .schemas import (
    SlideBase,
    TextSlide,
    TwoColumnSlide,
    ChartSlide,
    ChartDataItem
)

__version__ = "1.0.0"
__author__ = "Slide Agent Team"
__description__ = "A LangGraph-based PowerPoint presentation builder"

__all__ = [
    # Main agent classes
    "SlideAgent",
    "SlideToolExecutor", 
    "AgentState",
    
    # Agent functions
    "run_agent",
    "rewrite_prompt_for_tools",
    "main",
    
    # Tool functions
    "create_slide",
    "delete_slide", 
    "read_slide",
    "log_execution_time",
    "validate_slide_creation_args",
    
    # Utility classes
    "PPTBuilder",
    "SlideCreationError",
    "SlideOperationError",
    
    # Schema classes
    "SlideBase",
    "TextSlide",
    "TwoColumnSlide", 
    "ChartSlide",
    "ChartDataItem",
]
