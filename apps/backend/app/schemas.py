from typing import List, Literal

from pydantic import BaseModel, Field


class SlideBase(BaseModel):
    title: str = Field(..., max_length=100)


class TextSlide(SlideBase):
    """Title + Main Text"""
    body: str = Field(..., description="Markdown formatted text")


class TwoColumnSlide(SlideBase):
    """Two Columns (Left and Right Text)"""
    left_text: str = Field(..., max_length=500)
    right_text: str = Field(..., max_length=500)


class ChartDataItem(BaseModel):
    label: str
    value: float


class ChartSlide(SlideBase):
    """Chart Slide (Placeholder)"""
    chart_type: Literal["bar", "line", "pie"]
    data: List[ChartDataItem]

