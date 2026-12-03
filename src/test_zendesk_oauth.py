"""
Test that the Zendesk OAuth client works from Python.

Reads ZENDESK_SUBDOMAIN, ZENDESK_CLIENT_ID and ZENDESK_CLIENT_SECRET
from the .env file in the project folder, gets a temporary pass
(access token), then makes two read-only API calls.

Run from the project folder:  python test_zendesk_oauth.py
"""

import os
import sys

import truststore
truststore.inject_into_ssl()  # use Windows' trusted certificates (needed on the company network)

import requests
from dotenv import load_dotenv

load_dotenv()

subdomain = os.getenv("ZENDESK_SUBDOMAIN")
client_id = os.getenv("ZENDESK_CLIENT_ID")
client_secret = os.getenv("ZENDESK_CLIENT_SECRET")

missing = [name for name, value in [
    ("ZENDESK_SUBDOMAIN", subdomain),
    ("ZENDESK_CLIENT_ID", client_id),
    ("ZENDESK_CLIENT_SECRET", client_secret),
] if not value]
if missing:
    sys.exit(f"Missing in .env: {', '.join(missing)}")

base_url = f"https://{subdomain}.zendesk.com"

# Step 1: ask Zendesk for a temporary pass
token_response = requests.post(
    f"{base_url}/oauth/tokens",
    json={
        "grant_type": "client_credentials",
        "client_id": client_id,
        "client_secret": client_secret,
        "scope": "read",
    },
    timeout=30,
)
if token_response.status_code != 200:
    sys.exit(f"Could not get a pass: {token_response.status_code} {token_response.text}")

token_data = token_response.json()
print(f"Pass received. Scope: {token_data.get('scope')}, "
      f"expires in {token_data.get('expires_in')} seconds")

headers = {"Authorization": f"Bearer {token_data['access_token']}"}

# Step 2: use the pass for real API calls
me = requests.get(f"{base_url}/api/v2/users/me.json", headers=headers, timeout=30)
me.raise_for_status()
user = me.json()["user"]
print(f"Logged in as: {user['name']} ({user['role']})")

count = requests.get(f"{base_url}/api/v2/tickets/count.json", headers=headers, timeout=30)
count.raise_for_status()
print(f"Total tickets: {count.json()['count']['value']}")

print("OAuth test passed.")
