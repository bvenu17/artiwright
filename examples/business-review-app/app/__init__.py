from dotenv import load_dotenv

load_dotenv()

# After .env is loaded, so the agents see its settings; `adk web` and `adk api_server` find
# root_agent through this import.
from . import agent  # noqa: F401
