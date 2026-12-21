from multiprocessing import get_context
from multiprocessing.connection import Connection
from tkinter import Canvas, Tk


_WINDOW_SIZE = 72
_TRANSPARENT_COLOR = "#010203"
_SPINNER_COLOR = "#D9B34C"


def _run_loading_window(connection: Connection) -> None:
    root = Tk()
    root.withdraw()
    root.overrideredirect(True)
    root.wm_attributes("-topmost", True)
    root.wm_attributes("-transparentcolor", _TRANSPARENT_COLOR)
    root.wm_attributes("-alpha", 0.0)
    root.configure(background=_TRANSPARENT_COLOR)
    canvas = Canvas(
        root,
        width=_WINDOW_SIZE,
        height=_WINDOW_SIZE,
        background=_TRANSPARENT_COLOR,
        highlightthickness=0,
        borderwidth=0,
    )
    canvas.pack()
    state = {"angle": 0, "visible": False}

    def animate() -> None:
        canvas.delete("spinner")
        if state["visible"]:
            canvas.create_arc(
                12,
                12,
                _WINDOW_SIZE - 12,
                _WINDOW_SIZE - 12,
                start=state["angle"],
                extent=285,
                style="arc",
                outline=_SPINNER_COLOR,
                width=5,
                tags="spinner",
            )
            state["angle"] = (state["angle"] + 18) % 360
        root.after(35, animate)

    def read_commands() -> None:
        try:
            while connection.poll():
                command = connection.recv()
                if not isinstance(command, tuple) or not command:
                    continue
                if (
                    len(command) == 4
                    and command[0] == "show"
                    and isinstance(command[1], int)
                    and isinstance(command[2], int)
                    and isinstance(command[3], str)
                ):
                    root.title(command[3])
                    root.geometry(
                        f"{_WINDOW_SIZE}x{_WINDOW_SIZE}+{command[1]}+{command[2]}"
                    )
                    root.deiconify()
                    root.wm_attributes("-alpha", 1.0)
                    root.lift()
                    state["visible"] = True
                elif command == ("hide",):
                    state["visible"] = False
                    root.wm_attributes("-alpha", 0.0)
                elif command == ("stop",):
                    connection.close()
                    root.destroy()
                    return
        except EOFError:
            root.destroy()
            return
        root.after(25, read_commands)

    root.after(35, animate)
    root.after(25, read_commands)
    root.mainloop()


class LoadingAnimation:
    def __init__(self) -> None:
        context = get_context("spawn")
        parent_connection, child_connection = context.Pipe()
        self._connection = parent_connection
        self._process = context.Process(
            target=_run_loading_window,
            args=(child_connection,),
            daemon=True,
        )
        self._process.start()
        child_connection.close()

    def show(self, x: int, y: int, message: str) -> None:
        self._connection.send(("show", x, y, message))

    def hide(self) -> None:
        if self._process.is_alive():
            self._connection.send(("hide",))

    def close(self) -> None:
        if self._process.is_alive():
            self._connection.send(("stop",))
            self._process.join(timeout=1)
        self._connection.close()
