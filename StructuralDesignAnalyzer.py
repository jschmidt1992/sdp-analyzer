
"""Backward-compatible application launcher."""

import multiprocessing as mp


if __name__ == "__main__":

    mp.freeze_support()

    from main import main

    main()
