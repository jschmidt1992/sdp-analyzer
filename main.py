
"""Application entry point."""

import multiprocessing as mp


def main():

    import tkinter as tk

    from gui import App

    root = tk.Tk()

    App(root)

    root.mainloop()


if __name__ == "__main__":

    mp.freeze_support()

    main()
