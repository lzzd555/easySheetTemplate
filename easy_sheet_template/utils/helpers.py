"""Helper utility functions."""

from pathlib import Path
from typing import Union, List
import os


def ensure_path(path: Union[str, Path]) -> Path:
    """
    Ensure path is a Path object.

    Args:
        path: String or Path object

    Returns:
        Path object
    """
    return Path(path) if isinstance(path, str) else path


def validate_file_extension(
    file_path: Union[str, Path],
    allowed_extensions: List[str],
) -> bool:
    """
    Validate that file has allowed extension.

    Args:
        file_path: Path to file
        allowed_extensions: List of allowed extensions (with or without dot)

    Returns:
        True if extension is valid
    """
    path = ensure_path(file_path)
    ext = path.suffix.lower()

    # Normalize extensions
    allowed = [e.lower() if e.startswith('.') else f'.{e.lower()}'
               for e in allowed_extensions]

    return ext in allowed


def get_unique_filename(
    directory: Union[str, Path],
    base_name: str,
    extension: str,
) -> Path:
    """
    Get a unique filename in the directory.

    Args:
        directory: Target directory
        base_name: Base filename without extension
        extension: File extension (with or without dot)

    Returns:
        Path to unique filename
    """
    directory = ensure_path(directory)
    directory.mkdir(parents=True, exist_ok=True)

    if not extension.startswith('.'):
        extension = f'.{extension}'

    counter = 0
    while True:
        if counter == 0:
            filename = f"{base_name}{extension}"
        else:
            filename = f"{base_name}_{counter}{extension}"

        full_path = directory / filename
        if not full_path.exists():
            return full_path
        counter += 1


def format_bytes(size: int) -> str:
    """
    Format bytes to human readable string.

    Args:
        size: Size in bytes

    Returns:
        Formatted string
    """
    for unit in ['B', 'KB', 'MB', 'GB', 'TB']:
        if size < 1024:
            return f"{size:.1f} {unit}"
        size /= 1024
    return f"{size:.1f} PB"


def safe_filename(name: str) -> str:
    """
    Convert string to safe filename.

    Args:
        name: Original name

    Returns:
        Safe filename
    """
    # Replace unsafe characters
    unsafe = '<>:"/\\|?*'
    for char in unsafe:
        name = name.replace(char, '_')

    # Remove leading/trailing spaces and dots
    name = name.strip('. ')

    # Limit length
    if len(name) > 200:
        name = name[:200]

    return name or 'unnamed'
