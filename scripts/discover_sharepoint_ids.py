"""Helper to print SharePoint site_id and drive_id and validate folders."""
from __future__ import annotations

import sys

from dotenv import load_dotenv

from run_watcher import GraphApiError, GraphClient, load_config


def main() -> None:
    load_dotenv()
    cfg = load_config()
    if not all([cfg.tenant_id, cfg.client_id, cfg.client_secret, cfg.sharepoint_site_url, cfg.library_name]):
        sys.exit("Missing required environment variables. Check .env")

    client = GraphClient(cfg.tenant_id, cfg.client_id, cfg.client_secret)
    site_id = client.resolve_site_id(cfg.sharepoint_site_url)
    drive_id = client.get_drive_id(site_id, cfg.library_name)

    print(f"site_id: {site_id}")
    print(f"drive_id: {drive_id}")

    for label, path in [("INCOMING_FOLDER_PATH", cfg.incoming_folder), ("OUTPUT_FOLDER_PATH", cfg.output_folder)]:
        try:
            client.list_children(drive_id, path)
            print(f"{label} exists: {path}")
        except GraphApiError as exc:
            print(f"{label} missing or inaccessible ({path}): {exc}")


if __name__ == "__main__":
    main()
