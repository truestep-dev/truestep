"""Include the UI and runner tables when building a wheel directly from the workspace."""

from pathlib import Path

from hatchling.builders.hooks.plugin.interface import BuildHookInterface


class CustomBuildHook(BuildHookInterface):
    def initialize(self, version, build_data):
        root = Path(self.root)
        for module, name in (
            ("ui_server", "pad-keys.json"),
            ("ui_server", "pad-element-tags.json"),
            ("runner", "unicode-15.1.0-case-upper.txt"),
            ("runner", "unicode-15.1.0-case-lower.txt"),
        ):
            target = f"truestep_pywinauto/{module}/data/{name}"
            # The sdist already carries the tables under src/.
            if not (root / "src" / target).is_file():
                source = root.parent.parent / "flow/spec/data" / name
                build_data["force_include"][str(source)] = target
