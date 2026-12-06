"""Check CLI destinations before writing generated files."""

from pathlib import Path


def _refer_to_same_file(first: Path, second: Path) -> bool:
    if first == second:
        return True
    try:
        return first.samefile(second)
    except FileNotFoundError:
        return False


def check_output_paths(*, outputs: tuple[Path, ...], inputs: tuple[Path, ...]) -> None:
    """Reject collisions with inputs and between outputs, including file aliases."""
    try:
        protected = [(path, path.resolve()) for path in inputs]
        for output in outputs:
            resolved = output.resolve()
            for other, other_resolved in protected:
                if _refer_to_same_file(resolved, other_resolved):
                    raise ValueError(f"Output path {str(output)!r} conflicts with {str(other)!r}")
            protected.append((output, resolved))
    except (OSError, RuntimeError) as exc:
        raise ValueError(f"Cannot verify output paths: {exc}") from exc
