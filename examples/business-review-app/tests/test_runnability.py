from app.agent import root_agent


def test_root_agent_loads() -> None:
    assert root_agent is not None
    assert [a.name for a in root_agent.sub_agents] == ["analyst", "report_builder", "editor"]
