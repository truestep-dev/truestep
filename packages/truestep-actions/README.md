# truestep-actions

On the **direct path**, truestep turns a Power Automate Desktop (PAD)
flow into a plain Python script. At run time, the script imports helpers
from `truestep_actions` to carry out individual actions.

Scripts generated from UiPath projects use `pad2py-runtime` instead.

## Requirements

Use Python 3.10 or later. You can convert a flow and try helpers such as
the text functions on any platform. To drive windows and UI elements,
run the script on Windows with an interactive desktop.

## Install

```bash
pip install "truestep-actions[desktop-input]"
```

The `desktop-input` extra adds pyautogui, which the keyboard and image-on-screen helpers need on Windows. Matching a multicolor image with a tolerance also needs `opencv-python`.

### Install from the repository

For development or the latest source, use [uv](https://docs.astral.sh/uv/).

The default development
group includes `truestep-actions` with the `desktop-input` extra for pyautogui.

```bash
git clone https://github.com/truestep-dev/truestep.git
cd truestep
uv sync
```

## Quick start

The examples use `uv run` from the repository. If you installed with pip, omit `uv run`.

Convert a PAD flow, then run the script on Windows.

```bash
uv run truestep codegen flow.txt -o converted.py
uv run python converted.py
```

You can also try a helper on its own in `uv run python`.

```python
from truestep_actions.text_actions import change_case

assert change_case("Invoice", "UpperCase") == "INVOICE"
```

## Main modules in `truestep_actions`

- `text_actions`, `datetime_actions`, `variables_actions` work with Python values.
- `file_actions` and `folder_actions` work with files and folders.
- `excel_actions`, `word_actions` and `powerpoint_actions` edit Office files directly.
- `pad_ui_helpers` and `ui_selector_actions` find and work with UI elements.
- `keyboard_actions` and `clipboard_actions` handle keyboard input and the clipboard.

## License

MIT. See [LICENSE](https://github.com/truestep-dev/truestep/blob/main/packages/truestep-actions/LICENSE).
