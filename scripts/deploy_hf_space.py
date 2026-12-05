"""Deploy biu-draft-studio directly to a Hugging Face Docker Space (no Git LFS required)."""

from __future__ import annotations

import os
import sys
from pathlib import Path

from huggingface_hub import HfApi

IGNORE_PATTERNS = [
    ".git",
    ".git/**",
    ".venv",
    ".venv/**",
    ".pip-cache",
    ".pip-cache/**",
    ".tmp",
    ".tmp/**",
    ".pytest_cache",
    ".pytest_cache/**",
    "**/__pycache__/**",
    "*.pyc",
    ".env",
    "outputs/*.docx",
]


def main() -> int:
    token = os.getenv("HF_TOKEN", "").strip()
    if not token:
        print("Error: HF_TOKEN environment variable is required.", file=sys.stderr)
        return 1

    space_name = os.getenv("HF_SPACE_NAME", "biu-draft-studio").strip() or "biu-draft-studio"
    api = HfApi(token=token)

    username = os.getenv("HF_USERNAME", "").strip()
    if not username:
        username = api.whoami()["name"]

    repo_id = f"{username}/{space_name}"
    print(f"Ensuring Hugging Face Docker Space exists: {repo_id}")
    api.create_repo(
        repo_id=repo_id,
        repo_type="space",
        space_sdk="docker",
        private=False,
        exist_ok=True,
    )

    for secret_key in ("APP_PASSCODE", "GEMINI_API_KEY"):
        secret_val = os.getenv(secret_key, "").strip()
        if secret_val:
            api.add_space_secret(repo_id=repo_id, key=secret_key, value=secret_val)
            print(f"Synced Space secret: {secret_key}")

    root_dir = Path(__file__).resolve().parents[1]
    print(f"Uploading workspace from {root_dir} to {repo_id} ...")
    api.upload_folder(
        folder_path=str(root_dir),
        repo_id=repo_id,
        repo_type="space",
        ignore_patterns=IGNORE_PATTERNS,
        commit_message="Sync biu-draft-studio to Hugging Face Spaces",
    )

    space_slug = f"{username.lower().replace('_', '-')}-{space_name.lower().replace('_', '-')}"
    print(f"Space page : https://huggingface.co/spaces/{repo_id}")
    print(f"Direct app : https://{space_slug}.hf.space")
    return 0


if __name__ == "__main__":
    raise SystemExit(main())
