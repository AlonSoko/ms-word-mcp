"""Start an unpacked offline bundle the way an MCP client does, through its
launcher, and check what it answers: the handshake, the catalog's three tools
and the catalog itself. Needs neither Word nor a network, and starts no Word.

    <bundle>/python/python.exe -I offline/smoke.py <bundle>      (Windows)
    <bundle>/python/bin/python3 -I offline/smoke.py <bundle>     (macOS)

It runs with the bundle's own Python, so the MCP client it uses is the one
the bundle ships.
"""
import asyncio
import sys
from importlib import metadata
from pathlib import Path

from mcp import ClientSession, StdioServerParameters
from mcp.client.stdio import stdio_client

CATALOG = ["word_describe", "word_run", "word_run_steps"]


async def main(bundle: Path):
    name = next(bundle.glob("run-*")).stem.removeprefix("run-")
    if sys.platform == "win32":
        server = StdioServerParameters(command="cmd", args=["/c", str(bundle / f"run-{name}.cmd")])
    else:
        server = StdioServerParameters(command=str(bundle / f"run-{name}.sh"))
    async with stdio_client(server) as (read, write):
        async with ClientSession(read, write) as session:
            started = await session.initialize()
            listed = sorted(t.name for t in (await session.list_tools()).tools)
            catalog = await session.call_tool("word_describe", {})
    # mcp 2.x names the fields in snake_case, 1.x in camelCase.
    info = getattr(started, "server_info", None) or started.serverInfo
    failed = getattr(catalog, "is_error", None)
    failed = catalog.isError if failed is None else failed
    text = "".join(getattr(c, "text", "") for c in catalog.content)
    installed = metadata.version(name)
    print(f"server: {info.name} {info.version or '(no version)'}; package {installed}")
    print(f"listed: {', '.join(listed)}")
    print(f"catalog: {text.count('word_')} tool names")
    problems = []
    if listed != CATALOG:
        problems.append(f"catalog mode lists {listed}")
    if failed or "word_insert_paragraphs" not in text:
        problems.append("word_describe did not list the tools")
    # Releases before 1.0.1 left the version out of the handshake; one that
    # names a version must name this one.
    if info.version and info.version != installed:
        problems.append(f"the server says version {info.version!r}; the bundle holds {installed}")
    if problems:
        sys.exit("FAIL: " + "; ".join(problems))
    print("Smoke test passed.")


if __name__ == "__main__":
    asyncio.run(main(Path(sys.argv[1]).resolve()))
