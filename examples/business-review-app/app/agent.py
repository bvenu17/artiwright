"""The agent team.

    assistant ── analyst                      questions, answered from the data and notes
              ├─ report_builder (in order)
              │    ├─ brief_writer            gathers every figure the document needs
              │    └─ artiwright_agent          Artiwright: builds, checks and saves the deck and workbook
              └─ editor                       Artiwright: changes a deck or workbook made in this chat

The analyst and the brief writer query the CSV exports with SQL and search the notes. The document
agent gets the brief, puts its tables in a workbook, and builds the deck from them, so Artiwright's
finalize can check that every number on a slide is in the workbook. Every agent hands control back
when it's done, so the assistant routes each new message.
"""

from artiwright.adk import artiwright_agent
from google.adk.agents import LlmAgent, SequentialAgent

from . import prompts
from .config import SESSIONS_DIR, THEME, THINKING_LEVEL, generation, model
from .tools import query_data, save_table, search_notes

MODEL = model()


# Agents that answer and return: the next message goes back to the assistant.
RETURNS = {"disallow_transfer_to_parent": True, "disallow_transfer_to_peers": True}


def analyst(name: str, instruction: str, description: str, tools: list | None = None) -> LlmAgent:
    return LlmAgent(
        name=name,
        model=MODEL,
        description=description,
        instruction=instruction,
        tools=tools or [query_data, search_notes],
        generate_content_config=generation("low"),
        **RETURNS,
    )


def documents(name: str, description: str, instruction: str) -> LlmAgent:
    agent = artiwright_agent(
        root=SESSIONS_DIR, model=MODEL, theme=THEME, name=name, description=description, instruction=instruction
    )
    agent.generate_content_config = generation(THINKING_LEVEL)
    agent.disallow_transfer_to_parent = agent.disallow_transfer_to_peers = True
    return agent


report_builder = SequentialAgent(
    name="report_builder",
    description="Makes PowerPoint decks and Excel workbooks from Brightline's data: a brief, then the files.",
    sub_agents=[
        analyst(
            "brief_writer",
            prompts.BRIEF_WRITER,
            "Gathers the figures and facts for a document.",
            [save_table, query_data, search_notes],
        ),
        documents(
            "artiwright_agent",
            "Builds the deck and its workbook from the brief, checks and saves them.",
            prompts.DOCUMENTS,
        ),
    ],
)

root_agent = LlmAgent(
    name="assistant",
    model=MODEL,
    description="Brightline's assistant for the leadership team.",
    instruction=prompts.ASSISTANT,
    sub_agents=[
        analyst("analyst", prompts.ANALYST, "Answers questions from Brightline's data and notes."),
        report_builder,
        documents("editor", "Changes a deck or workbook already made in this chat.", prompts.EDITOR),
    ],
    generate_content_config=generation("low"),
)
