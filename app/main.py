import asyncio
from typing import List, Dict, Any
from pydantic import BaseModel, Field
from langchain_openai import ChatOpenAI
from langchain_core.messages import BaseMessage, HumanMessage, AIMessage, ToolMessage
from langgraph.graph import StateGraph, END
from utils import PPTBuilder
from tool import create_slide, delete_slide, read_slide
from schemas import TextSlide, TwoColumnSlide, ChartSlide
from app.core.config import settings

# ----------------- Load environment -----------------

OPENAI_API_KEY = settings.openai_api_key

# ----------------- Tools -----------------
tools = [create_slide, delete_slide, read_slide]

# ----------------- Initialize LLM -----------------
llm = ChatOpenAI(
    model="gpt-4o",
    api_key=OPENAI_API_KEY,
    temperature=0
)
llm_with_tools = llm.bind_tools(tools)

# ----------------- Agent State -----------------
class AgentState(BaseModel):
    messages: List[BaseMessage] = Field(default_factory=list)
    
    def add_message(self, message: BaseMessage):
        self.messages.append(message)
        
    def get_messages(self) -> List[BaseMessage]:
        return self.messages

# ----------------- Agent Functions -----------------
def run_agent(state: AgentState) -> Dict[str, Any]:
    """
    Agent loop: repeatedly call the LLM, execute all tool calls, and append results, until no more tool calls are generated.
    """
    builder = PPTBuilder()  # initialize PPTBuilder once
    tool_executor = SlideToolExecutor(builder)
    agent = SlideAgent(llm_with_tools, tool_executor)
    
    # Run the agent asynchronously
    loop = asyncio.new_event_loop()
    asyncio.set_event_loop(loop)
    try:
        final_messages = loop.run_until_complete(agent.run(state.get_messages()))
        state.messages = final_messages
    finally:
        loop.close()
    
    return {"messages": state.get_messages()}

class SlideToolExecutor:
    def __init__(self, builder):
        self.builder = builder

    async def execute(self, tool_name: str, tool_args: dict):
        if tool_name == "create_slide":
            validated_slide_data = create_slide(**tool_args)
            slide_data = validated_slide_data["slide_data"]
            if "body" in slide_data:
                slide = TextSlide(**slide_data)
                self.builder.add_text_slide(slide.title, slide.body)
                print(f"Created Text Slide: {slide.title}")
            elif "left_text" in slide_data and "right_text" in slide_data:
                slide = TwoColumnSlide(**slide_data)
                self.builder.add_two_column_slide(slide.title, slide.left_text, slide.right_text)
                print(f"Created Two-Column Slide: {slide.title}")
            elif "chart_type" in slide_data and "data" in slide_data:
                slide = ChartSlide(**slide_data)
                chart_data_for_builder = [{"label": item.label, "value": item.value} for item in slide.data]
                self.builder.add_chart_slide(slide.title, slide.chart_type, chart_data_for_builder)
                print(f"Created Chart Slide: {slide.title}")
            else:
                raise ValueError(f"Unknown slide type: {slide_data}")
            return validated_slide_data
        elif tool_name == "delete_slide":
            validated_delete_data = delete_slide(**tool_args)
            index_to_delete = validated_delete_data["index"]
            self.builder.delete_slide(index_to_delete)
            print(f"Deleted Slide at index: {index_to_delete}")
            return validated_delete_data
        elif tool_name == "read_slide":
            validated_read_data = read_slide(**tool_args)
            index_to_read = validated_read_data["index"]
            slide_content = self.builder.read_slide(index_to_read)
            print(f"Read Slide at index {index_to_read}: {slide_content}")
            return {"status": "Slide content read successfully", "index": index_to_read, "content": slide_content}
        else:
            raise ValueError(f"Unknown tool: {tool_name}")

class SlideAgent:
    def __init__(self, llm_with_tools, tool_executor):
        self.llm_with_tools = llm_with_tools
        self.tool_executor = tool_executor

    async def run(self, messages: list) -> list:
        state_messages = list(messages)
        while True:
            ai_message = await asyncio.to_thread(self.llm_with_tools.invoke, state_messages)
            print("Tool calls from LLM:", getattr(ai_message, "tool_calls", []))
            state_messages.append(ai_message)
            tool_calls = getattr(ai_message, "tool_calls", [])
            if not tool_calls:
                break
            for tool_call in tool_calls:
                tool_name = tool_call["name"]
                tool_args = tool_call["args"]
                result = await self.tool_executor.execute(tool_name, tool_args)
                state_messages.append(ToolMessage(content=str(result), tool_call_id=tool_call["id"]))
        self.tool_executor.builder.save()
        print(f"Presentation saved as {self.tool_executor.builder.filename}")
        return state_messages

def should_continue(state: AgentState) -> str:
    """
    Continue only if the last message has tool calls.
    """
    last_message = state.get_messages()[-1]
    if not hasattr(last_message, "tool_calls") or not last_message.tool_calls:
        return "end"
    return "continue"

# ----------------- Workflow -----------------
workflow = StateGraph(AgentState)
workflow.add_node("agent", run_agent)
workflow.set_entry_point("agent")
workflow.add_conditional_edges(
    "agent",
    should_continue,
    {"continue": "agent", "end": END}
)
app = workflow.compile()

# ----------------- Main -----------------
def rewrite_prompt_for_tools(prompt: str) -> str:
    # Simple heuristic-based rewriter for tool invocation
    steps = []
    if "delete" in prompt.lower() and "slide" in prompt.lower():
        steps.append("Step: Use the delete_slide tool with the appropriate index (e.g., delete_slide(index=1)).")
    if "read" in prompt.lower() and "slide" in prompt.lower():
        steps.append("Step: Use the read_slide tool with the appropriate index (e.g., read_slide(index=0)).")
    if steps:
        prompt = prompt.strip() + "\n\n" + "\n".join(steps)
    return prompt

def main():
    """Main function to demonstrate the report agent."""

    hr_task = """
    Create a comprehensive HR report presentation with the following slides:
    
    1. Title slide with title "Q4 2024 HR Performance Report" and body text "This quarterly review covers our team's performance metrics, growth statistics, and organizational insights for the Q4 2024."
    
    2. Two-column slide with title "Employee Metrics", left column "**Current Workforce**\nTotal Employees: 150\nFull-time: 135\nPart-time: 15" and right column "**Growth Metrics**\nNew Hires: 12\nPromotions: 8\nRetention Rate: 94%"
    
    3. Two-column slide with title "Department Headcount", left column "**Engineering & Tech**\nEngineering: 45\nOperations: 10\nTotal: 55" and right column "**Business Functions**\nSales: 35\nMarketing: 25\nHR: 15\nFinance: 20\nTotal: 95"
    
    4. Chart slide with title "Department Distribution", chart type "bar", and data showing Engineering (45), Sales (35), Marketing (25), Finance (20), HR (15), Operations (10)
    
    Use the create_slide tool with proper slide data structures (TextSlide, TwoColumnSlide, ChartSlide) to build this presentation step by step.

    After that read the just created slide.
    """

    print("🎯 PowerPoint Agent Demo")
    print("=" * 50)

    # Use the rewriter to make the prompt tool-friendly
    rewritten_prompt = rewrite_prompt_for_tools(hr_task)

    # Check if we have API key for full demo
    if (settings.openai_api_key and 
        settings.openai_api_key.startswith("sk-")):

        # Initialize agent state
        state = AgentState(messages=[HumanMessage(content=rewritten_prompt)])

        # Stream workflow
        for s in app.stream({"messages": state.get_messages()}):
            print(list(s.values())[0])

    else:
        print("⚠️  OPENROUTER_API_KEY not configured - running simple example")


if __name__ == "__main__":
    main()