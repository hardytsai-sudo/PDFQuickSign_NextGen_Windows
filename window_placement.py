"""Window centering helper."""
def center_child_window(child, parent, width: int, height: int):
    try:
        x = parent.winfo_rootx() + max(0, (parent.winfo_width() - width) // 2)
        y = parent.winfo_rooty() + max(0, (parent.winfo_height() - height) // 2)
        child.geometry(f'{width}x{height}+{x}+{y}')
    except Exception:
        child.geometry(f'{width}x{height}')
