import os
from datetime import datetime
from zipfile import ZipFile
import tkinter as tk
from tkinter import messagebox, ttk
import pandas as pd


DATA_DIR = "data"
DEFAULT_ZIP_FILE = "data.zip"
USERS_FILE = os.path.join(DATA_DIR, "users.xlsx")
BOOKS_FILE = os.path.join(DATA_DIR, "books.xlsx")
BORROWINGS_FILE = os.path.join(DATA_DIR, "borrowings.xlsx")


# --------------------------------------------------
# Helper functions
# --------------------------------------------------
def normalise_status(value):
    return str(value).strip().lower()


def validate_date(date_text):
    try:
        return datetime.strptime(date_text, "%Y-%m-%d")
    except ValueError:
        return None


def ensure_borrowings_columns(df):
    required_columns = [
        "username",
        "book_id",
        "book_name",
        "borrow_date",
        "return_date",
        "actual_return_date",
        "fine_amount",
    ]

    for column in required_columns:
        if column not in df.columns:
            df[column] = 0.0 if column == "fine_amount" else ""

    return df[required_columns]


# --------------------------------------------------
# Data / business logic classes
# --------------------------------------------------
class User:
    def __init__(self, username, password, email, role="user"):
        self.username = username
        self.password = password
        self.email = email
        self.role = role

    @staticmethod
    def load_users():
        if not os.path.exists(USERS_FILE):
            return pd.DataFrame(columns=["username", "password", "email", "role"])
        return pd.read_excel(USERS_FILE)

    @staticmethod
    def save_users(df):
        df.to_excel(USERS_FILE, index=False)

    @classmethod
    def register_gui(cls, username, password, email):
        username = username.strip()
        password = password.strip()
        email = email.strip()

        if not username or not password or not email:
            return False, "All fields are required."

        users_df = cls.load_users()

        if username in users_df["username"].astype(str).values:
            return False, "Username already exists."

        new_user = pd.DataFrame([
            {
                "username": username,
                "password": password,
                "email": email,
                "role": "user",
            }
        ])

        users_df = pd.concat([users_df, new_user], ignore_index=True)
        cls.save_users(users_df)
        return True, "Registration successful."

    @classmethod
    def login_gui(cls, username, password):
        username = username.strip()
        password = password.strip()

        users_df = cls.load_users()
        matched_user = users_df[
            (users_df["username"].astype(str) == username)
            & (users_df["password"].astype(str) == password)
        ]

        if matched_user.empty:
            return None

        row = matched_user.iloc[0]

        if str(row["role"]).lower() == "admin":
            return Admin(row["username"], row["password"], row["email"], row["role"])

        return cls(row["username"], row["password"], row["email"], row["role"])


class Admin(User):
    def __init__(self, username, password, email, role="admin"):
        super().__init__(username, password, email, role)

    @staticmethod
    def load_books():
        if not os.path.exists(BOOKS_FILE):
            return pd.DataFrame(
                columns=["book_id", "book_name", "book_type", "daily_fine_rate", "status"]
            )
        return pd.read_excel(BOOKS_FILE)

    @staticmethod
    def save_books(df):
        df.to_excel(BOOKS_FILE, index=False)

    @staticmethod
    def load_borrowings():
        if not os.path.exists(BORROWINGS_FILE):
            return pd.DataFrame(
                columns=[
                    "username",
                    "book_id",
                    "book_name",
                    "borrow_date",
                    "return_date",
                    "actual_return_date",
                    "fine_amount",
                ]
            )

        df = pd.read_excel(BORROWINGS_FILE)
        return ensure_borrowings_columns(df)

    @staticmethod
    def save_borrowings(df):
        df.to_excel(BORROWINGS_FILE, index=False)

    def add_book_gui(self, book_id, book_name, book_type, fine_rate):
        book_id = str(book_id).strip()
        book_name = str(book_name).strip()
        book_type = str(book_type).strip()

        if not book_id or not book_name or not book_type or str(fine_rate).strip() == "":
            return False, "All book fields are required."

        if book_type not in ["Fiction", "Non-Fiction"]:
            return False, "Book type must be Fiction or Non-Fiction."

        try:
            fine_rate = float(fine_rate)
        except ValueError:
            return False, "Daily fine rate must be a number."

        books_df = self.load_books()
        if book_id in books_df["book_id"].astype(str).values:
            return False, "Book ID already exists."

        new_book = pd.DataFrame([
            {
                "book_id": book_id,
                "book_name": book_name,
                "book_type": book_type,
                "daily_fine_rate": fine_rate,
                "status": "available",
            }
        ])

        books_df = pd.concat([books_df, new_book], ignore_index=True)
        self.save_books(books_df)
        return True, "Book added successfully."

    def remove_book_gui(self, book_id):
        book_id = str(book_id).strip()
        books_df = self.load_books()

        if book_id not in books_df["book_id"].astype(str).values:
            return False, "Book ID not found."

        books_df = books_df[books_df["book_id"].astype(str) != book_id]
        self.save_books(books_df)
        return True, "Book removed successfully."

    def modify_book_gui(self, book_id, new_type, new_rate):
        book_id = str(book_id).strip()
        new_type = str(new_type).strip()

        books_df = self.load_books()
        if book_id not in books_df["book_id"].astype(str).values:
            return False, "Book ID not found."

        if new_type not in ["Fiction", "Non-Fiction"]:
            return False, "Book type must be Fiction or Non-Fiction."

        try:
            new_rate = float(new_rate)
        except ValueError:
            return False, "Daily fine rate must be a number."

        index_no = books_df[books_df["book_id"].astype(str) == book_id].index[0]
        books_df.at[index_no, "book_type"] = new_type
        books_df.at[index_no, "daily_fine_rate"] = new_rate
        self.save_books(books_df)
        return True, "Book modified successfully."


class LibrarySystem:
    def __init__(self):
        self.ensure_data_files()
        self.ensure_admin_exists()

    def ensure_data_files(self):
        fallback_zip = "/mnt/data/data.zip"

        if os.path.exists(DEFAULT_ZIP_FILE) and not os.path.exists(DATA_DIR):
            with ZipFile(DEFAULT_ZIP_FILE, "r") as zip_ref:
                zip_ref.extractall(".")
        elif os.path.exists(fallback_zip) and not os.path.exists(DATA_DIR):
            with ZipFile(fallback_zip, "r") as zip_ref:
                zip_ref.extractall(".")
        else:
            os.makedirs(DATA_DIR, exist_ok=True)

        if not os.path.exists(USERS_FILE):
            pd.DataFrame(columns=["username", "password", "email", "role"]).to_excel(
                USERS_FILE, index=False
            )

        if not os.path.exists(BOOKS_FILE):
            pd.DataFrame(
                columns=["book_id", "book_name", "book_type", "daily_fine_rate", "status"]
            ).to_excel(BOOKS_FILE, index=False)

        if not os.path.exists(BORROWINGS_FILE):
            pd.DataFrame(
                columns=[
                    "username",
                    "book_id",
                    "book_name",
                    "borrow_date",
                    "return_date",
                    "actual_return_date",
                    "fine_amount",
                ]
            ).to_excel(BORROWINGS_FILE, index=False)

        borrowings_df = Admin.load_borrowings()
        Admin.save_borrowings(borrowings_df)

    def ensure_admin_exists(self):
        users_df = User.load_users()
        admins = users_df[users_df["role"].astype(str).str.lower() == "admin"]

        if admins.empty:
            # Create a simple default admin to make first run easier.
            default_admin = pd.DataFrame([
                {
                    "username": "admin",
                    "password": "admin123",
                    "email": "admin@library.com",
                    "role": "admin",
                }
            ])
            users_df = pd.concat([users_df, default_admin], ignore_index=True)
            User.save_users(users_df)

    @staticmethod
    def get_available_books():
        books_df = Admin.load_books()
        return books_df[books_df["status"].apply(normalise_status) == "available"]

    @staticmethod
    def get_all_books():
        return Admin.load_books()

    @staticmethod
    def get_all_borrowings():
        return Admin.load_borrowings()

    def borrow_book_gui(self, user, book_id, borrow_date, return_date):
        book_id = str(book_id).strip()
        borrow_dt = validate_date(borrow_date)
        return_dt = validate_date(return_date)

        if not book_id or not borrow_date or not return_date:
            return False, "All fields are required."

        if not borrow_dt or not return_dt:
            return False, "Invalid date format. Use YYYY-MM-DD."

        if return_dt < borrow_dt:
            return False, "Return date cannot be earlier than borrow date."

        books_df = Admin.load_books()
        selected_book = books_df[books_df["book_id"].astype(str) == book_id]

        if selected_book.empty:
            return False, "Book ID not found."

        book_index = selected_book.index[0]
        if normalise_status(books_df.at[book_index, "status"]) != "available":
            return False, "Book is currently unavailable."

        borrowings_df = Admin.load_borrowings()
        new_borrowing = pd.DataFrame([
            {
                "username": user.username,
                "book_id": books_df.at[book_index, "book_id"],
                "book_name": books_df.at[book_index, "book_name"],
                "borrow_date": borrow_date,
                "return_date": return_date,
                "actual_return_date": "",
                "fine_amount": 0.0,
            }
        ])

        borrowings_df = pd.concat([borrowings_df, new_borrowing], ignore_index=True)
        Admin.save_borrowings(borrowings_df)

        books_df.at[book_index, "status"] = "unavailable"
        Admin.save_books(books_df)

        return True, "Book borrowed successfully."

    def return_book_gui(self, user, book_id, actual_return_date):
        book_id = str(book_id).strip()
        actual_dt = validate_date(actual_return_date)

        if not book_id or not actual_return_date:
            return False, "All fields are required."

        if not actual_dt:
            return False, "Invalid date format. Use YYYY-MM-DD."

        borrowings_df = Admin.load_borrowings()
        active_records = borrowings_df[
            (borrowings_df["username"].astype(str) == user.username)
            & (
                borrowings_df["actual_return_date"].isna()
                | (borrowings_df["actual_return_date"].astype(str) == "")
            )
        ]

        if active_records.empty:
            return False, "You have no borrowed books to return."

        matching_record = active_records[active_records["book_id"].astype(str) == book_id]
        if matching_record.empty:
            return False, "No active borrowing found for that Book ID."

        record_index = matching_record.index[0]
        due_date = validate_date(str(borrowings_df.at[record_index, "return_date"]))

        books_df = Admin.load_books()
        selected_book = books_df[books_df["book_id"].astype(str) == book_id]
        if selected_book.empty:
            return False, "Book record not found."

        book_index = selected_book.index[0]
        fine_rate = float(books_df.at[book_index, "daily_fine_rate"])
        late_days = max((actual_dt - due_date).days, 0)
        fine_amount = late_days * fine_rate

        borrowings_df.at[record_index, "actual_return_date"] = actual_return_date
        borrowings_df.at[record_index, "fine_amount"] = fine_amount
        Admin.save_borrowings(borrowings_df)

        books_df.at[book_index, "status"] = "available"
        Admin.save_books(books_df)

        return True, f"Book returned successfully. Fine amount: {fine_amount:.2f}"

    @staticmethod
    def get_user_active_borrowings(username):
        borrowings_df = Admin.load_borrowings()
        active = borrowings_df[
            (borrowings_df["username"].astype(str) == username)
            & (
                borrowings_df["actual_return_date"].isna()
                | (borrowings_df["actual_return_date"].astype(str) == "")
            )
        ]
        return active


# --------------------------------------------------
# GUI class
# --------------------------------------------------
class LibraryGUI:
    def __init__(self, root):
        self.root = root
        self.system = LibrarySystem()
        self.current_user = None

        self.root.title("Western Library Book Management System")
        self.root.geometry("900x600")
        self.root.configure(bg="#f4f6f8")

        self.main_frame = tk.Frame(self.root, bg="#f4f6f8")
        self.main_frame.pack(fill="both", expand=True)

        self.show_home()

    def clear_frame(self):
        for widget in self.main_frame.winfo_children():
            widget.destroy()

    def make_title(self, text):
        tk.Label(
            self.main_frame,
            text=text,
            font=("Arial", 20, "bold"),
            bg="#f4f6f8",
            fg="#1f2937",
        ).pack(pady=20)

    def create_entry(self, label_text, show=None):
        container = tk.Frame(self.main_frame, bg="#f4f6f8")
        container.pack(pady=6)
        tk.Label(container, text=label_text, font=("Arial", 11), bg="#f4f6f8").pack(anchor="w")
        entry = tk.Entry(container, width=35, show=show, font=("Arial", 11))
        entry.pack(ipady=4)
        return entry

    def show_home(self):
        self.clear_frame()
        self.make_title("Western Library Book Management System")

        tk.Label(
            self.main_frame,
            text="A simple GUI-based library system using Python, Tkinter, and Excel files.",
            font=("Arial", 11),
            bg="#f4f6f8",
        ).pack(pady=5)

        tk.Button(self.main_frame, text="Login", width=22, height=2, command=self.show_login).pack(pady=10)
        tk.Button(self.main_frame, text="Register", width=22, height=2, command=self.show_register).pack(pady=10)
        tk.Button(self.main_frame, text="Exit", width=22, height=2, command=self.root.destroy).pack(pady=10)

        tk.Label(
            self.main_frame,
            text="Default admin login: admin / admin123",
            font=("Arial", 10, "italic"),
            bg="#f4f6f8",
            fg="#6b7280",
        ).pack(pady=20)

    def show_login(self):
        self.clear_frame()
        self.make_title("Login")

        username_entry = self.create_entry("Username")
        password_entry = self.create_entry("Password", show="*")

        def do_login():
            user = User.login_gui(username_entry.get(), password_entry.get())
            if user is None:
                messagebox.showerror("Login Failed", "Invalid username or password.")
                return

            self.current_user = user
            messagebox.showinfo("Success", f"Welcome, {user.username}!")

            if isinstance(user, Admin):
                self.show_admin_dashboard()
            else:
                self.show_user_dashboard()

        tk.Button(self.main_frame, text="Login", width=18, command=do_login).pack(pady=10)
        tk.Button(self.main_frame, text="Back", width=18, command=self.show_home).pack(pady=5)

    def show_register(self):
        self.clear_frame()
        self.make_title("Register New User")

        username_entry = self.create_entry("Username")
        password_entry = self.create_entry("Password", show="*")
        email_entry = self.create_entry("Email")

        def do_register():
            success, message = User.register_gui(
                username_entry.get(), password_entry.get(), email_entry.get()
            )
            if success:
                messagebox.showinfo("Success", message)
                self.show_login()
            else:
                messagebox.showerror("Error", message)

        tk.Button(self.main_frame, text="Register", width=18, command=do_register).pack(pady=10)
        tk.Button(self.main_frame, text="Back", width=18, command=self.show_home).pack(pady=5)

    def show_admin_dashboard(self):
        self.clear_frame()
        self.make_title(f"Admin Dashboard - {self.current_user.username}")

        button_frame = tk.Frame(self.main_frame, bg="#f4f6f8")
        button_frame.pack(pady=10)

        buttons = [
            ("View All Books", self.show_all_books),
            ("View Borrowings", self.show_all_borrowings),
            ("Add Book", self.show_add_book_form),
            ("Remove Book", self.show_remove_book_form),
            ("Modify Book", self.show_modify_book_form),
            ("Logout", self.logout),
        ]

        for text, command in buttons:
            tk.Button(button_frame, text=text, width=20, height=2, command=command).pack(pady=6)

    def show_user_dashboard(self):
        self.clear_frame()
        self.make_title(f"User Dashboard - {self.current_user.username}")

        button_frame = tk.Frame(self.main_frame, bg="#f4f6f8")
        button_frame.pack(pady=10)

        buttons = [
            ("View Available Books", self.show_available_books),
            ("Borrow Book", self.show_borrow_book_form),
            ("Return Book", self.show_return_book_form),
            ("My Active Borrowings", self.show_user_borrowings),
            ("Logout", self.logout),
        ]

        for text, command in buttons:
            tk.Button(button_frame, text=text, width=22, height=2, command=command).pack(pady=6)

    def logout(self):
        self.current_user = None
        messagebox.showinfo("Logout", "You have been logged out.")
        self.show_home()

    def show_table_window(self, title, df):
        window = tk.Toplevel(self.root)
        window.title(title)
        window.geometry("900x450")

        frame = tk.Frame(window)
        frame.pack(fill="both", expand=True, padx=10, pady=10)

        if df.empty:
            tk.Label(frame, text="No records found.", font=("Arial", 12)).pack(pady=20)
            return

        tree = ttk.Treeview(frame)
        tree.pack(fill="both", expand=True, side="left")

        scrollbar_y = ttk.Scrollbar(frame, orient="vertical", command=tree.yview)
        scrollbar_y.pack(side="right", fill="y")
        tree.configure(yscrollcommand=scrollbar_y.set)

        tree["columns"] = list(df.columns)
        tree["show"] = "headings"

        for col in df.columns:
            tree.heading(col, text=col)
            tree.column(col, width=120, anchor="center")

        for _, row in df.iterrows():
            tree.insert("", "end", values=list(row))

    def show_all_books(self):
        self.show_table_window("All Books", self.system.get_all_books())

    def show_available_books(self):
        self.show_table_window("Available Books", self.system.get_available_books())

    def show_all_borrowings(self):
        self.show_table_window("All Borrowings", self.system.get_all_borrowings())

    def show_user_borrowings(self):
        df = self.system.get_user_active_borrowings(self.current_user.username)
        self.show_table_window("My Active Borrowings", df)

    def show_add_book_form(self):
        window = tk.Toplevel(self.root)
        window.title("Add Book")
        window.geometry("360x320")

        tk.Label(window, text="Add New Book", font=("Arial", 14, "bold")).pack(pady=10)

        tk.Label(window, text="Book ID").pack()
        book_id_entry = tk.Entry(window, width=30)
        book_id_entry.pack(pady=4)

        tk.Label(window, text="Book Name").pack()
        book_name_entry = tk.Entry(window, width=30)
        book_name_entry.pack(pady=4)

        tk.Label(window, text="Book Type").pack()
        type_combo = ttk.Combobox(window, values=["Fiction", "Non-Fiction"], width=27, state="readonly")
        type_combo.pack(pady=4)

        tk.Label(window, text="Daily Fine Rate").pack()
        fine_entry = tk.Entry(window, width=30)
        fine_entry.pack(pady=4)

        def save_book():
            success, message = self.current_user.add_book_gui(
                book_id_entry.get(),
                book_name_entry.get(),
                type_combo.get(),
                fine_entry.get(),
            )
            if success:
                messagebox.showinfo("Success", message)
                window.destroy()
            else:
                messagebox.showerror("Error", message)

        tk.Button(window, text="Save Book", width=20, command=save_book).pack(pady=15)

    def show_remove_book_form(self):
        window = tk.Toplevel(self.root)
        window.title("Remove Book")
        window.geometry("320x180")

        tk.Label(window, text="Remove Book", font=("Arial", 14, "bold")).pack(pady=10)
        tk.Label(window, text="Book ID").pack()
        book_id_entry = tk.Entry(window, width=30)
        book_id_entry.pack(pady=6)

        def remove_book():
            success, message = self.current_user.remove_book_gui(book_id_entry.get())
            if success:
                messagebox.showinfo("Success", message)
                window.destroy()
            else:
                messagebox.showerror("Error", message)

        tk.Button(window, text="Remove", width=18, command=remove_book).pack(pady=12)

    def show_modify_book_form(self):
        window = tk.Toplevel(self.root)
        window.title("Modify Book")
        window.geometry("360x260")

        tk.Label(window, text="Modify Book", font=("Arial", 14, "bold")).pack(pady=10)

        tk.Label(window, text="Book ID").pack()
        book_id_entry = tk.Entry(window, width=30)
        book_id_entry.pack(pady=4)

        tk.Label(window, text="New Book Type").pack()
        type_combo = ttk.Combobox(window, values=["Fiction", "Non-Fiction"], width=27, state="readonly")
        type_combo.pack(pady=4)

        tk.Label(window, text="New Daily Fine Rate").pack()
        fine_entry = tk.Entry(window, width=30)
        fine_entry.pack(pady=4)

        def modify_book():
            success, message = self.current_user.modify_book_gui(
                book_id_entry.get(), type_combo.get(), fine_entry.get()
            )
            if success:
                messagebox.showinfo("Success", message)
                window.destroy()
            else:
                messagebox.showerror("Error", message)

        tk.Button(window, text="Update Book", width=18, command=modify_book).pack(pady=12)

    def show_borrow_book_form(self):
        window = tk.Toplevel(self.root)
        window.title("Borrow Book")
        window.geometry("380x280")

        tk.Label(window, text="Borrow Book", font=("Arial", 14, "bold")).pack(pady=10)

        tk.Label(window, text="Book ID").pack()
        book_id_entry = tk.Entry(window, width=30)
        book_id_entry.pack(pady=4)

        tk.Label(window, text="Borrow Date (YYYY-MM-DD)").pack()
        borrow_date_entry = tk.Entry(window, width=30)
        borrow_date_entry.pack(pady=4)

        tk.Label(window, text="Return Date (YYYY-MM-DD)").pack()
        return_date_entry = tk.Entry(window, width=30)
        return_date_entry.pack(pady=4)

        def borrow_book():
            success, message = self.system.borrow_book_gui(
                self.current_user,
                book_id_entry.get(),
                borrow_date_entry.get(),
                return_date_entry.get(),
            )
            if success:
                messagebox.showinfo("Success", message)
                window.destroy()
            else:
                messagebox.showerror("Error", message)

        tk.Button(window, text="Borrow", width=18, command=borrow_book).pack(pady=12)

    def show_return_book_form(self):
        window = tk.Toplevel(self.root)
        window.title("Return Book")
        window.geometry("380x230")

        tk.Label(window, text="Return Book", font=("Arial", 14, "bold")).pack(pady=10)

        tk.Label(window, text="Book ID").pack()
        book_id_entry = tk.Entry(window, width=30)
        book_id_entry.pack(pady=4)

        tk.Label(window, text="Actual Return Date (YYYY-MM-DD)").pack()
        actual_date_entry = tk.Entry(window, width=30)
        actual_date_entry.pack(pady=4)

        def return_book():
            success, message = self.system.return_book_gui(
                self.current_user, book_id_entry.get(), actual_date_entry.get()
            )
            if success:
                messagebox.showinfo("Success", message)
                window.destroy()
            else:
                messagebox.showerror("Error", message)

        tk.Button(window, text="Return", width=18, command=return_book).pack(pady=12)


# --------------------------------------------------
# Run the application
# --------------------------------------------------
if __name__ == "__main__":
    root = tk.Tk()
    app = LibraryGUI(root)
    root.mainloop()
