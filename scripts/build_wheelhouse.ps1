param([string]$Python = "python")
& $Python -m pip download -r "$PSScriptRoot\..\requirements-lock.txt" -d "$PSScriptRoot\..\wheelhouse"

