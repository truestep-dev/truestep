"""Include the UI tables when building a wheel directly from the workspace."""

from pathlib import Path

from hatchling.builders.hooks.plugin.interface import BuildHookInterface


class CustomBuildHook(BuildHookInterface):
    def initialize(self, version, build_data):
        root = Path(self.root)
        for name in ("pad-keys.json", "pad-element-tags.json"):
            target = f"truestep_pywinauto/ui_server/data/{name}"
            # The sdist already carries both tables under src/.
            if not (root / "src" / target).is_file():
                source = root.parent.parent / "flow/spec/data" / name
                build_data["force_include"][str(source)] = target
