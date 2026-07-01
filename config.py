"""config.py — settings for the FACTORY-PREP service (read from Render env vars).
Mirrors the inventory-prep config; only the paths and recipients differ."""
import os

WEBHOOK_TOKEN = os.environ["WEBHOOK_TOKEN"]

# Microsoft Graph (same Azure app / same OneDrive as inventory-prep)
GRAPH_TENANT_ID     = os.environ["GRAPH_TENANT_ID"]
GRAPH_CLIENT_ID     = os.environ["GRAPH_CLIENT_ID"]
GRAPH_CLIENT_SECRET = os.environ["GRAPH_CLIENT_SECRET"]
GRAPH_DRIVE_ID = os.environ.get("GRAPH_DRIVE_ID")
GRAPH_USER_UPN = os.environ.get("GRAPH_USER_UPN")     # dejan@streamlinebath.com

# The 'workflows' folder that holds both inventory_streams/ and 'dmitrys files'/.
BASE_PATH = os.environ.get("BASE_PATH", "Pacific - Financial Documents/workflows")

# Source files (paths RELATIVE to BASE_PATH):
PENDING_USA = os.environ.get("PENDING_USA", "inventory_streams/trigger/pending/USA.xlsx")
PENDING_CAN = os.environ.get("PENDING_CAN", "inventory_streams/trigger/pending/CANADA.xlsx")
PROC_USA    = os.environ.get("PROC_USA",    "inventory_streams/USA/inventory-USA-Processing.xlsx")
PROC_CAN    = os.environ.get("PROC_CAN",    "inventory_streams/CANADA/inventory-CANADA-Processing.xlsx")

# Folder holding the 10 factory workbooks (relative to BASE_PATH):
FACTORY_DIR = os.environ.get("FACTORY_DIR", "dmitrys files/Factories")

# Email via Graph sendMail (same invprep@ shared mailbox). Factory notification goes
# to Dmitry, cc Dejan (matching the original flow's single "READY" email).
MAIL_SENDER = os.environ.get("MAIL_SENDER", "invprep@streamlinebath.com")
MAIL_TO     = os.environ.get("MAIL_TO", "dmitry@streamlinebath.com").split(",")
MAIL_CC     = os.environ.get("MAIL_CC", "dejan@streamlinebath.com").split(",")
MAIL_CC_FINISHED = MAIL_CC   # same list for this service

TEST_REDIRECT_EMAIL = os.environ.get("TEST_REDIRECT_EMAIL")
