from multiprocessing import freeze_support

from app import ViolationApp


if __name__ == "__main__":
    freeze_support()
    ViolationApp().mainloop()
