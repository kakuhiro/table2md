"""Finder の右クリックに「Markdownに変換」などを加えるクイックアクションを作る。

できた .workflow をダブルクリックするとインストールされる。table2md のフォルダを
移動したときは、場所が変わるので、もう一度実行してインストールし直す。
"""

import plistlib
import shlex
import uuid
from pathlib import Path

PROJECT = Path(__file__).resolve().parent
ACTIONS = {
    "Markdownに変換": "table2md.finder",
    "1つのMDにまとめる": "table2md.finder_merge",
    "PDFに変換": "table2md.finder_pdf",
}


def shell_command(project: Path, module: str) -> str:
    return (
        f"cd {shlex.quote(str(project))} && [ -x .venv/bin/python ] || {{\n"
        "  osascript -e 'display dialog \"table2md のフォルダを開けません。移動した場合は "
        "make_quick_action.py をもう一度実行してください。\" buttons {\"OK\"}'\n"
        "  exit 0\n"
        "}\n"
        f'.venv/bin/python -m {module} "$@"\n'
    )


def build(destination: Path, name: str, command: str) -> None:
    action_path = "/System/Library/Automator/Run Shell Script.action"
    strings = {"Container": "List", "Types": ["com.apple.cocoa.string"]}
    files = "com.apple.Automator.fileSystemObject"
    nothing = "com.apple.Automator.nothing"
    workflow = {
        "AMApplicationVersion": "2.10",
        "AMDocumentVersion": "2",
        "actions": [
            {
                "action": {
                    "AMAccepts": {**strings, "Optional": True},
                    "AMActionVersion": "2.0.3",
                    "AMApplication": ["Automator"],
                    "AMParameterProperties": {
                        key: {} for key in ("COMMAND_STRING", "CheckedForUserDefaultShell", "inputMethod", "shell", "source")
                    },
                    "AMProvides": strings,
                    "ActionBundlePath": action_path,
                    "ActionName": "Run Shell Script",
                    "ActionParameters": {
                        "COMMAND_STRING": command,
                        "CheckedForUserDefaultShell": True,
                        "inputMethod": 1,  # 選択した項目を標準入力ではなく引数で渡す
                        "shell": "/bin/zsh",
                        "source": "",
                    },
                    "BundleIdentifier": "com.apple.RunShellScript",
                    "CFBundleVersion": "2.0.3",
                    "CanShowSelectedItemsWhenRun": False,
                    "CanShowWhenRun": True,
                    "Category": ["AMCategoryUtilities"],
                    "Class Name": "RunShellScriptAction",
                    "InputUUID": str(uuid.uuid4()).upper(),
                    "Keywords": ["Shell", "Script", "Command", "Run", "Unix"],
                    "OutputUUID": str(uuid.uuid4()).upper(),
                    "UUID": str(uuid.uuid4()).upper(),
                    "UnlocalizedApplications": ["Automator"],
                    "arguments": {},
                    "isViewVisible": 1,
                    "nibPath": f"{action_path}/Contents/Resources/Base.lproj/main.nib",
                },
                "isViewVisible": 1,
            }
        ],
        "connectors": {},
        "workflowMetaData": {
            "applicationBundleIDsByPath": {},
            "applicationPaths": [],
            "inputTypeIdentifier": files,
            "outputTypeIdentifier": nothing,
            "presentationMode": 15,
            "processesInput": False,
            "serviceInputTypeIdentifier": files,
            "serviceOutputTypeIdentifier": nothing,
            "serviceProcessesInput": False,
            "systemImageName": "NSActionTemplate",
            "useAutomaticInputType": False,
            "workflowTypeIdentifier": "com.apple.Automator.servicesMenu",
        },
    }
    info = {
        "NSServices": [
            {
                "NSBackgroundColorName": "background",
                "NSIconName": "NSActionTemplate",
                "NSMenuItem": {"default": name},
                "NSMessage": "runWorkflowAsService",
                "NSSendFileTypes": ["public.item"],
            }
        ]
    }
    contents = destination / "Contents"
    contents.mkdir(parents=True, exist_ok=True)
    (contents / "document.wflow").write_bytes(plistlib.dumps(workflow))
    (contents / "Info.plist").write_bytes(plistlib.dumps(info))


if __name__ == "__main__":
    for name, module in ACTIONS.items():
        target = PROJECT / f"{name}.workflow"
        build(target, name, shell_command(PROJECT, module))
        print(f"作成しました: {target}")
    print("ダブルクリックするとインストールできます。")
