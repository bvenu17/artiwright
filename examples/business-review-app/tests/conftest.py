"""The tests run the whole app with the scripted model, so they need no API key."""

import os
import tempfile

os.environ["MODEL_NAME"] = "demo"
os.environ.setdefault("ARTIWRIGHT_ROOT", tempfile.mkdtemp(prefix="business-review-"))
