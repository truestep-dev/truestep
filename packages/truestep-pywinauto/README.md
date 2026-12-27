# truestep-pywinauto

On the **IR path**, truestep turns a Power Automate Desktop (PAD) or
UiPath flow into a flow program in JSON. This package supplies the runner
that interprets the program step by step and the MCP server of generic
UI tools that the runner drives.

The runner can check the screen against expectations taken from reference
runs. The binding tells it which servers to use and supplies the expectations.

## Requirements

Use Python 3.10 or later. The runner works on any platform. The UI server
needs Windows with an interactive desktop to drive applications.
You can print the tool catalog without Windows.

## Install

```bash
pip install truestep-pywinauto
```

### Install from the repository

For development or the latest source, use [uv](https://docs.astral.sh/uv/).

The default development
group includes `truestep-pywinauto`.

```bash
git clone https://github.com/truestep-dev/truestep.git
cd truestep
uv sync
```

## Quick start

The examples use `uv run` from the repository. If you installed with pip, omit `uv run`.

Given a flow program and its binding (see [flow/README.md](https://github.com/truestep-dev/truestep/blob/main/flow/README.md) for how to make them), run the program from the repository root. The runner itself works on any OS; a binding that drives the UI server needs Windows.

```bash
uv run python -m truestep_pywinauto.runner program.json --binding binding.json
```

To start the UI server on Windows, give it a directory for its journal.
The server speaks MCP over standard input and output.

```bash
uv run truestep-ui-server --journal-dir journal
```

To print the catalog and exit, use the same command with `--catalog`.

## Main modules in `truestep_pywinauto`

- `runner.binding` loads the binding and `runner.check` checks the program before it runs.
- `runner.interp` interprets the program.
- `runner.client` opens MCP sessions with the servers named in the binding.
- `ui_server.server` exposes the tools in `ui_server.tools` over MCP.
- `ui_server.uia_backend` drives the Windows desktop through UI Automation.

## License

MIT. See [LICENSE](https://github.com/truestep-dev/truestep/blob/main/packages/truestep-pywinauto/LICENSE).
