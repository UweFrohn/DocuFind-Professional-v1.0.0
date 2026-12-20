import customtkinter as ctk
from controller import ExcelSearchController
from model import ExcelSearchModel
from view import ExcelSearchView


def main():
    root = ctk.CTk()

    model = ExcelSearchModel()
    view = ExcelSearchView(root)
    # Controller verknüpft Model und View miteinander
    controller = ExcelSearchController(model, view)

    root.mainloop()


if __name__ == "__main__":
    main()
