"""MCP tool for whole-profile Outlook discovery."""

from __future__ import annotations

import asyncio
from typing import Annotated

from pydantic import Field

from outlook_mcp.client import inventory as inventory_client
from outlook_mcp.pst_files import discover_unmounted_psts
from outlook_mcp.utils.formatting import format_response
from outlook_mcp.utils.safety import safe_call


def register(mcp, bridge) -> None:
    @mcp.tool(
        name="outlook_inventory",
        annotations={
            "title": "Discover Outlook mailboxes, PSTs, folders, and calendars",
            "readOnlyHint": True,
            "destructiveHint": False,
            "idempotentHint": True,
            "openWorldHint": False,
        },
    )
    @safe_call
    async def outlook_inventory(
        max_depth: Annotated[
            int,
            Field(ge=1, le=10, description="Maximum folder depth per store."),
        ] = 6,
        include_counts: Annotated[
            bool,
            Field(description="Include item and unread counts for each folder."),
        ] = True,
        include_unmounted_psts: Annotated[
            bool,
            Field(
                description=(
                    "Scan standard Outlook data directories for local PST files "
                    "that are not currently mounted. Read-only; never mounts them."
                )
            ),
        ] = True,
        response_format: Annotated[
            str,
            Field(description="'json' (default) or 'markdown'."),
        ] = "json",
    ) -> str:
        """Map every mounted store, mail folder, calendar, and local PST.

        Call this before searching when an item is missing from the default
        Inbox, when the user mentions another account/archive, or when a
        calendar outside the default calendar may contain the event.
        Returned folder paths can be passed directly to the mail, folder,
        and calendar tools.
        """
        data = await bridge.call(
            inventory_client.build_inventory,
            max_depth=max_depth,
            include_counts=include_counts,
        )
        if include_unmounted_psts:
            mounted_paths = [
                store["file_path"] for store in data["stores"] if store.get("file_path")
            ]
            unmounted, warnings = await asyncio.to_thread(
                discover_unmounted_psts,
                mounted_paths,
            )
            data["pst_files"] = unmounted
            data["unmounted_psts"] = [item for item in unmounted if not item["mounted"]]
            data["warnings"].extend(warnings)
        return format_response(data, response_format)
