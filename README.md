# truestep

[日本語](https://github.com/truestep-dev/truestep/blob/main/README.ja.md)

truestep turns Power Automate Desktop (PAD) and UiPath flows into code you can read, test and run outside those products. There are two ways through it.

```mermaid
flowchart LR
    PAD["PAD flow<br/>(text copied from the designer)"]
    UIP["UiPath workflow<br/>(.xaml)"]
    PARSE["truestep.pad<br/>truestep.uipath<br/>(parsers)"]
    PAD --> PARSE
    UIP --> PARSE

    subgraph direct["Direct path"]
        CODEGEN["truestep.codegen"] --> PY["Python script<br/>(pywinauto / pyautogui)"]
        PY --> ACT["runs with truestep-actions (PAD)<br/>or pad2py-runtime (UiPath)"]
    end

    subgraph ir["IR path"]
        FLOW["truestep.flow<br/>(pad2flow / uipath2flow)"] --> PROG["flow program<br/>(JSON, flow/spec)"]
        PROG --> RUN["runs with<br/>truestep-pywinauto"]
        REC["truestep-record<br/>(recordings)"] -.->|"optional UI expectations<br/>(truestep-expect)"| RUN
    end

    PARSE --> CODEGEN
    PARSE --> FLOW
```

- **Direct path.** The flow becomes a plain Python script. You can read it, edit it and keep it in version control. At run time, PAD scripts need `truestep-actions` (the helpers they import, plus its extras for some actions, such as `desktop-input` for pyautogui). UiPath scripts need `pad2py-runtime` instead, which the generator copies next to the script by default.
- **IR path.** The flow becomes a program in the flow IR, a JSON format with a written specification (`flow/spec/`). A runner interprets it step by step. It can also check the screen against expectations taken from reference runs (`truestep-expect derive`), given in the binding. Use this path when a step must not be taken unless the screen is in the expected state.

The two paths share the parsers and nothing else: `truestep.codegen` does not import `truestep.flow` (a test checks this).

## Packages

| Package | What it is | Platform |
|---|---|---|
| `truestep` | Parsers, the Python code generator, the flow IR converters. Depends only on lark and lxml. | any |
| `truestep-actions` | Helpers the generated scripts call (windows, UI elements, Excel, files, clipboard, ...). | Windows (text, date, file, Excel, Word, and PDF helpers also run on Linux) |
| `truestep-pywinauto` | The flow runner, and an MCP server of generic UI tools that the runner drives. | the runner: any; the UI server: Windows |

Related repositories: [truestep-record](https://github.com/truestep-dev/truestep-record) records what a person does on Windows; its recordings feed the IR path's expectations.

## Install

```bash
pip install truestep "truestep-actions[desktop-input]"
```

For the flow runner or UI server, also run `pip install truestep-pywinauto`.

### Install from the repository

For development or the latest source, use [uv](https://docs.astral.sh/uv/).

```bash
git clone https://github.com/truestep-dev/truestep.git
cd truestep
uv sync
```

## Quick start

The examples use `uv run` from the repository. If you installed with pip, omit `uv run`.

### Direct path (PAD)

In the PAD designer, select the actions you want and copy them. Save the copied text to a file, then:

```bash
uv run truestep codegen flow.txt -o converted.py
uv run truestep codegen --strict flow.txt -o converted.py   # fail if anything was left unconverted
uv run truestep codegen --check flow.txt                     # check only, write nothing
```

Flows with embedded images need the `images` extra (`pip install "truestep[images]"`, or `uv sync --extra images` in the repository) to write `images/` next to the script. Anything the converter cannot translate is left as a `# TODO` comment, never as an invented API call. `pad2py` is kept as another name for the same command.

### Direct path (UiPath)

```bash
uv run python -m truestep.codegen.uipath <project_dir> -o converted.py
uv run python -m truestep.codegen.uipath <project_dir> --layout package -o <out_dir> [--runtime vendor|package]
```

The generated code uses `pad2py_runtime`. With `--runtime vendor` (the default) it is copied into the output; with `--runtime package` the output installs the `pad2py-runtime` package from `runtime/`.

### IR path

```bash
uv run pad2flow flow.txt -o program.json --report report.json
uv run uipath2flow Main.xaml -o program.json --report report.json
```

On Windows, run the program with `python -m truestep_pywinauto.runner program.json --binding <binding.json>`. See [flow/README.md](https://github.com/truestep-dev/truestep/blob/main/flow/README.md) and the specification in [flow/spec/](https://github.com/truestep-dev/truestep/tree/main/flow/spec/).

## Repository layout

- `src/truestep/` - the `truestep` package: `pad/`, `uipath/` (parsers), `codegen/` (direct path), `flow/` (IR path).
- `packages/truestep-actions/`, `packages/truestep-pywinauto/` - the Windows packages.
- `runtime/` - `pad2py-runtime`, the helpers UiPath scripts use at run time.
- `flow/` - the IR specification, catalogs, conformance vectors and F# reference servers.
- `tools/` - capture tools used during development (not distributed).
- `design/`, `research_notes/`, `reports/`, `experiments/` - design notes and experiments, mostly in Japanese.

## Development

```bash
uv sync --all-groups
uv run pytest -q
```

Most UI tests run only on Windows and are skipped elsewhere. CI runs the suite on Linux and on a Windows runner with an interactive desktop.

## License

MIT. See [LICENSE](https://github.com/truestep-dev/truestep/blob/main/LICENSE).
