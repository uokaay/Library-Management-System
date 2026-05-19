import pandas as pd 
import datetime
import tkinter as tk
from tkinter import ttk
from tkinter import messagebox
import re
import math
import hashlib

GENRE = {
    0: "Arts",
    1: "Animals",
    2: "Fiction",
    3: "Science & Mathematics",
    4: "Business & Finance",
    5: "Children's",
    6: "History",
    7: "Health & Wellness",
    8: "Biography",
    9: "Social Sciences",
    10: "Places",
    11: "Textbooks",
    12: "Books by Language"
}
MEMBERSHIP = {
    0: {
        "name": "basic",
        "price": 0,
        "borrow_limit": 3,
        "fine_per_day": 10000,
        "max_days": 14
    },
    1: {
        "name": "standard",
        "price": 100000,
        "borrow_limit": 5,
        "fine_per_day": 8000,
        "max_days": 21
    },
    2: {
        "name": "premium",
        "price": 300000,
        "borrow_limit": 10,
        "fine_per_day": 5000,
        "max_days": 30
    }
}



class BOOK:
    def __init__(self, book_id, title, author, year, genre, isbn, available):
        self.book_id=book_id
        self.title=title
        self.author=author
        self.year=year
        self.genre=genre
        self.isbn=isbn
        self.available=available

    def get_info(self):
        return [
            self.book_id,
            self.title,
            self.author,
            self.year,
            self.genre,
            self.isbn,
            self.available
        ]



class USER:
    def __init__(self, user_id, name, email, phone, password, role, membership):
        self.user_id=user_id
        self.name=name
        self.email=email
        self.phone=phone
        self.password=password
        self.role=role
        self.membership=membership

    def get_info(self):
        return [
            self.user_id,
            self.name,
            self.email,
            self.phone,
            self.password,
            self.role,
            self.membership
        ]



class TRANSACTION:
    def __init__(self, transaction_id, user_id, book_id, issue_date, due_date, return_date, fine):
        self.transaction_id=transaction_id
        self.user_id=user_id
        self.book_id=book_id
        self.issue_date=issue_date
        self.due_date=due_date
        self.return_date=return_date
        self.fine=fine

    def get_info(self):
        return [
            self.transaction_id,
            self.user_id,
            self.book_id,
            self.issue_date,
            self.due_date,
            self.return_date,
            self.fine
        ]



class PAYMENT:
    def __init__(self, payment_id, user_id, date, amount):
        self.payment_id=payment_id
        self.user_id=user_id
        self.date=date
        self.amount=amount

    def get_info(self):
        return [
            self.payment_id,
            self.user_id,
            self.date,
            self.amount
        ]



class LIBRARY:
    def __init__(self):
        self.books = {}
        self.users = {}
        self.transactions = {}
        self.payments = {}

    def load_data(self, books_file, users_file, transactions_file, payments_file):
        try:
            # Load date from books_file to books
            df1 = pd.read_excel(books_file, sheet_name = "Sheet1")
            df2 = pd.read_excel(books_file, sheet_name = "Sheet2")
            df3 = pd.read_excel(books_file, sheet_name = "Sheet3")
            for index, row in df1.iterrows():
                x = df2.loc[df2["book_id"] == row["book_id"]].iloc[0, 1:].dropna().tolist()
                y = df3.loc[df3["book_id"] == row["book_id"]].iloc[0, 1:].dropna().tolist()
                self.books[int(row["book_id"])] = BOOK(
                    int(row["book_id"]), 
                    str(row["title"]),
                    [str(i) for i in x],
                    int(row["year"]),
                    [int(i) for i in y],
                    str(row["isbn"]),
                    int(row["available"])) 
            # Load date from users_file to users
            df1 = pd.read_excel(users_file, sheet_name = "Sheet1")
            for index, row in df1.iterrows():
                self.users[int(row["user_id"])] = USER(
                    int(row["user_id"]), 
                    str(row["name"]),
                    str(row["email"]),
                    str(row["phone"]),
                    str(row["password"]),  
                    int(row["role"]),
                    int(row["membership"]))
            # Load date from transactions_file to transactions
            df1 = pd.read_excel(transactions_file, sheet_name = "Sheet1")
            for index, row in df1.iterrows():
                x = pd.to_datetime(row["return_date"], errors="coerce")
                if pd.isnull(x):
                    x = None
                self.transactions[int(row["transaction_id"])] = TRANSACTION(
                    int(row["transaction_id"]), 
                    int(row["user_id"]),
                    int(row["book_id"]),
                    pd.to_datetime(row["issue_date"]),
                    pd.to_datetime(row["due_date"]),
                    x,
                    int(row["fine"]))    
            # Load date from payments_file to payments
            df1 = pd.read_excel(payments_file, sheet_name = "Sheet1")
            for index, row in df1.iterrows():
                self.payments[int(row["payment_id"])] = PAYMENT(
                    int(row["payment_id"]), 
                    int(row["user_id"]),
                    pd.to_datetime(row["date"]),
                    int(row["amount"]))       
            return True, "Load data successfully"
        except:
            return False, "Error: load data"

    def save_data(self, books_file, users_file, transactions_file, payments_file):
        try:
            # Save date from books to books_file 
            x1 = []
            x2 = []
            x3 = []
            for i in self.books.values():
                x1.append([
                    i.book_id, 
                    i.title, 
                    i.year, 
                    i.isbn, 
                    i.available])
                x2.append([i.book_id] + i.author)
                x3.append([i.book_id] + i.genre)
            df1 = pd.DataFrame(x1, columns = [
                "book_id", 
                "title", 
                "year", 
                "isbn", 
                "available"])
            df2 = pd.DataFrame(x2)
            df3 = pd.DataFrame(x3)
            df2.columns = ['book_id'] + ['author'] * (df2.shape[1] - 1)
            df3.columns = ['book_id'] + ['genre'] * (df3.shape[1] - 1)
            with pd.ExcelWriter(books_file) as writer:
                df1.to_excel(writer, sheet_name='Sheet1', index=False)
                df2.to_excel(writer, sheet_name='Sheet2', index=False)
                df3.to_excel(writer, sheet_name='Sheet3', index=False)
            # Save date from users to users_file 
            x1 = []
            for i in self.users.values():
                x1.append([
                    i.user_id, 
                    i.name, 
                    i.email, 
                    i.phone, 
                    i.password,
                    i.role, 
                    i.membership])
            df1 = pd.DataFrame(x1, columns = [
                "user_id", 
                "name", 
                "email", 
                "phone",
                "password", 
                "role", 
                "membership"])
            df1.to_excel(users_file, sheet_name='Sheet1', index=False)
            # Save date from transactions to transactions_file 
            x1 = []
            for i in self.transactions.values():
                x1.append([
                    i.transaction_id, 
                    i.user_id, 
                    i.book_id, 
                    i.issue_date, 
                    i.due_date, 
                    i.return_date, 
                    i.fine])
            df1 = pd.DataFrame(x1, columns = [
                "transaction_id", 
                "user_id", 
                "book_id", 
                "issue_date", 
                "due_date", 
                "return_date",
                "fine"])
            df1.to_excel(transactions_file, sheet_name='Sheet1', index=False)
            # Save date from payments to payments_file 
            x1 = []
            for i in self.payments.values():
                x1.append([
                    i.payment_id, 
                    i.user_id, 
                    i.date, 
                    i.amount])
            df1 = pd.DataFrame(x1, columns = [
                "payment_id", 
                "user_id", 
                "date", 
                "amount"])
            df1.to_excel(payments_file, sheet_name='Sheet1', index=False)
            return True, "Save data successfully"
        except:
            return False, "Error: save data"

    def to_int(self, x):
        return int(str(x).strip())
    
    def isvalidphone(self, x):
        if not x.isdigit() or len(x) != 10:
            return False, "Error: phone number is invalid."
        return True, "Phone number is valid"

    def isvalidemail(self, x):
        pattern = r"^[A-Za-z0-9._%+-]+@[A-Za-z0-9.-]+\.[A-Za-z]{2,7}$"
        if not re.fullmatch(pattern, x):
            return False, "Error: email is invalid"
        return True, "Email is valid"

    def isvalidname(self, x):
        pattern = r'^[A-Za-z][A-Za-z\s\-]*$'
        if not re.fullmatch(pattern, x):
            return False, "Error: name is invalid"
        return True, "Name is valid"

    def isvalidisbn(self, x):
        x = x.replace("-", "").strip()
        if len(x) == 10:
            if not x[:9].isdigit():
                return False, "Error: ISBN is invalid"
            total = 0
            for i in range(9):
                total += int(x[i]) * (10 - i)
            if x[9].upper() == 'X':
                total += 10
            elif x[9].isdigit():
                total += int(x[9])
            else:
                return False, "Error: ISBN is invalid"
            if total % 11 == 0:
                return True, "ISBN is valid"
            return False, "Error: ISBN is invalid"
        elif len(x) == 13:
            if not x.isdigit():
                return False, "Error: ISBN is invalid"
            total = 0
            for i in range(12):
                if i % 2 == 0:
                    total += int(x[i])
                else:
                    total += int(x[i]) * 3
            check = (10 - (total % 10)) % 10
            if check == int(x[12]):
                return True, "ISBN is valid"
            return False, "Error: ISBN is invalid"
        return False, "Error: ISBN is invalid"

    def isvalidpassword(self, x):
        pattern = r"^(?=.*[a-z])(?=.*[A-Z])(?=.*\d)(?=.*[_@$!%*?&])[A-Za-z\d_@$!%*?&]{8,}$"
        if not re.fullmatch(pattern, x):
            return False, "Error: password is invalid"
        return True, "Password is valid"

    def calculate_fine(self, user_id, due_date, return_date):
        if return_date <= due_date:
            return 0, 0
        x = return_date - due_date
        days_late = math.ceil(x.total_seconds() / 86400)
        return days_late * MEMBERSHIP[self.users[user_id].membership]["fine_per_day"], days_late

    def get_fine(self, user_id):
        try:
            user_id = self.to_int(user_id)
        except:
            return False, "Error: input is invalid"
        if user_id not in self.users:
            return False, "Error: can not find user"
        result = 0
        for i in self.transactions.values():
            if i.user_id == user_id:
                result += i.fine
        for i in self.payments.values():
            if i.user_id == user_id:
                result -= i.amount
        return True, "Get fine successfully", result

    def get_borrowed_books(self, user_id):
        try:
            user_id = self.to_int(user_id)
        except:
            return False, "Error: input is invalid"
        if user_id not in self.users:
            return False, "Error: can not find user"
        result = []
        for i in self.transactions.values():
            if i.user_id == user_id and i.return_date == None:
                result.append(i.book_id)
        return True, "Get borrowed books successfully", result

    def get_transaction(self, user_id, book_id):
        try:
            user_id = self.to_int(user_id)
            book_id = self.to_int(book_id)
        except:
            return False, "Error: input is invalid"
        for i in self.transactions.values():
            if user_id == i.user_id and book_id == i.book_id and i.return_date == None:
                return True, "Find transaction successfully", i.transaction_id
        return False, "Error: transaction does not exist"

    def check_login(self, email, password):
        email = email.strip()
        password = password.strip()
        for i in self.users.values():
            if i.email == email and i.password == hashlib.sha256(password.encode()).hexdigest():
                return True, "Login successfully", i.user_id
        return False, "Error: email or password incorrect"

    def check_reverse(self, x):
        return x == "descending"

    def forget_password(self, user_id, email, phone, new_password):
        try:
            user_id = self.to_int(user_id)
        except:
            return False, "Error: user ID is invalid"
        email = email.strip()
        phone  = phone.strip()
        new_password = new_password.strip()
        if user_id not in self.users or self.users[user_id].email != email or self.users[user_id].phone != phone:
            return False, "Error: user does not exist"
        if not self.isvalidpassword(new_password)[0]:
            return False, "Error: new password invalid"
        self.users[user_id].password = hashlib.sha256(new_password.encode()).hexdigest()
        return True, "Change password successfully"

    def borrow_book(self, user_id, book_id):
        try:
            user_id = self.to_int(user_id)
            book_id = self.to_int(book_id)
        except:
            return False, "Error: input is invalid"
        if book_id not in self.books:
            return False, "Error: can not find book"
        if user_id not in self.users:
            return False, "Error: can not find user"
        if self.get_fine(user_id)[2] > 0:
            return False, "Error: user has fine"
        x = self.get_borrowed_books(user_id)[2]
        if len(x) >= MEMBERSHIP[self.users[user_id].membership]["borrow_limit"]:
            return False, "Error: user at max borrow limit"
        if self.books[book_id].available <= 0:
            return False, "Error: no copy available"
        if book_id in x:
            return False, "Error: user already borrowed this book"
        self.books[book_id].available -= 1
        x = max(self.transactions.keys(), default = 0) + 1
        a = datetime.datetime.now()
        b = a + datetime.timedelta(days = MEMBERSHIP[self.users[user_id].membership]["max_days"])
        self.transactions[x] = TRANSACTION(x, user_id, book_id, a, b, None, 0)
        return True, "Borrow successfully"

    def return_book(self, user_id, book_id, transaction_id):
        try:
            user_id = self.to_int(user_id)
            book_id = self.to_int(book_id)
            transaction_id = self.to_int(transaction_id)
        except:
            return False, "Error: input is invalid"
        if transaction_id not in self.transactions:
            return False, "Error: can not find transaction"
        t = self.transactions[transaction_id]
        if book_id not in self.books or t.book_id != book_id:
            return False, "Error: can not find book"
        if user_id not in self.users or t.user_id != user_id:
            return False, "Error: can not find user"
        if t.return_date != None:
            return False, "Error: book already return"
        self.books[book_id].available += 1
        x = datetime.datetime.now()
        t.return_date = x
        temp = self.calculate_fine(user_id, t.due_date, x)
        t.fine = temp[0]
        if temp[0] == 0:
            return True, "Return successfully"
        else:
            return True, f"Return successfully, you are late for {temp[1]} days, fine is {temp[0]}."

    def add_book(self, title, author, year, genre, isbn, available):
        try:
            title = title.strip()
            author = [i.strip() for i in author.split(",")]
            year = self.to_int(year)
            genre = [self.to_int(i) for i in genre.split(",")]
            isbn = isbn.strip()
            available = self.to_int(available)
        except:
            return False, "Error: input is invalid" 
        if title == "":
            return False, "Error: title is invalid"
        if not author or "" in author or len(author) != len(set(author)):
            return False, "Error: author is invalid"
        if year <= 0 or year > datetime.datetime.now().year:
            return False, "Error: year is invalid"
        if not genre or "" in genre or len(genre) != len(set(genre)):
            return False, "Error: genre is invalid"
        for i in genre:
            if i not in GENRE:
                return False, "Error: genre is invalid"
        if not self.isvalidisbn(isbn)[0]:
            return False, "Error: isbn is invalid"
        for i in self.books.values():
            if i.isbn == isbn:
                return False, "Error: book already existed"
        if available < 0:
            return False, "Error: copy available is invalid"
        x = max(self.books.keys(), default = 0) + 1
        self.books[x] = BOOK(x, title, author, year, genre, isbn, available)
        return True, "Add book successfully"

    def add_user(self, name, email, phone, password, membership = 0):
        name = name.strip()
        email = email.strip()
        phone = phone.strip()
        password = password.strip()
        try:
            membership = self.to_int(membership)
        except:
            return False, "Error: membership is invalid"
        if not self.isvalidname(name)[0]:
            return False, "Error: name is invalid"
        if not self.isvalidemail(email)[0]:
            return False, "Error: email is invalid"
        if not self.isvalidphone(phone)[0]:
            return False, "Error: phone is invalid"
        if not self.isvalidpassword(password)[0]:
            return False, "Error: password is invalid"
        if membership not in MEMBERSHIP:
            return False, "Error: membership is invalid"
        for i in self.users.values():
            if i.email == email:
                return False, "Error: email already existed"
            if i.phone == phone:
                return False, "Error: phone number already existed"
        x = max(self.users.keys(), default = 0) + 1
        temp = USER(x, name, email, phone, hashlib.sha256(password.encode()).hexdigest(), 1, membership)
        self.users[x] = temp
        return True, "Add user successfully"

    def delete_book(self, book_id):
        try:
            book_id = self.to_int(book_id)
        except:
            return False, "Error: input is invalid"
        if book_id not in self.books:
            return False, "Error: book does not exist" 
        for i in self.transactions.values():
            if i.book_id == book_id and i.return_date == None:
                return False, "Error: book is still borrowed"
        del self.books[book_id]
        return True, "Delete book successfully"

    def delete_user(self, user_id):
        try:
            user_id = self.to_int(user_id)
        except:
            return False, "Error: input is invalid"
        if user_id not in self.users:
            return False, "Error: user not found"
        if self.users[user_id].role == 0:
            return False, "Error: cannot delete admin"
        if self.get_borrowed_books(user_id)[2] != []:
            return False, "Error: user still borrowing books"
        if self.get_fine(user_id)[2] > 0:
            return False, "Error: user has unpaid fines"
        del self.users[user_id]
        return True, "Delete user successfully"

    def update_book(self, book_id, title, author, year, genre, isbn, available):
        try:
            book_id = self.to_int(book_id)
        except:
            return False, "Error: input is invalid"
        if book_id not in self.books:
            return False, "Error: book does not exist" 
        x = self.books[book_id]
        if title != "":
            title = title.strip()
            if title == "":
                return False, "Error: title is invalid"
            x.title = title
        if author:
            author = [i.strip() for i in author.split(",")]
            if author == [] or "" in author or len(author) != len(set(author)):
                return False, "Error: author is invalid"
            x.author = author
        if year != "":
            try:
                year = self.to_int(year)
                if year <= 0 or year > datetime.datetime.now().year:
                    return False, "Error: year is invalid"
                x.year = year
            except:
                return False, "Error: year is invalid"
        if genre:
            try:
                genre = [self.to_int(i) for i in genre.split(",")]
                if not genre or "" in genre or len(genre) != len(set(genre)):
                    return False, "Error: genre is invalid"
                for i in genre:
                    if i not in GENRE:
                        return False, "Error: genre is invalid"
                x.genre = genre
            except:
                return False, "Error: genre is invalid"
        if isbn != "":
            isbn = isbn.strip()
            if not self.isvalidisbn(isbn)[0]:
                return False, "Error: isbn is invalid"
            for i in self.books.values():
                if i.book_id != book_id and i.isbn == isbn:
                    return False, "Error: book already existed"
            x.isbn = isbn
        if available != "":
            try:
                available = self.to_int(available)
                if available < 0:
                    return False, "Error: available is invalid"
                x.available = available
            except:
                return False, "Error: available is invalid"
        return True, "Update book successfully"
        
    def update_user(self, user_id, name, email, phone):
        try:
            user_id = self.to_int(user_id)
        except:
            return False, "Error: input is invalid"
        if user_id not in self.users:
            return False, "Error: user does not exist" 
        x = self.users[user_id]
        if name != "":
            name = name.strip()
            if not self.isvalidname(name)[0]:
                return False, "Error: name is invalid"
            x.name = name
        if email != "":
            email = email.strip()
            if not self.isvalidemail(email)[0]:
                return False, "Error: email is invalid"
            for i in self.users.values():
                if i.user_id != user_id and i.email == email:
                    return False, "Error: email already existed"
            x.email = email
        if phone != "":
            phone = phone.strip()
            if not self.isvalidphone(phone)[0]:
                return False, "Error: phone is invalid"
            for i in self.users.values():
                if i.user_id != user_id and i.phone == phone:
                    return False, "Error: phone number already existed"
            x.phone = phone
        return True, "Update user successfully"
    
    def pay_fine(self, user_id, amount):
        try:
            user_id = self.to_int(user_id)
            amount = self.to_int(amount)
        except:
            return False, "Error: input is invalid"
        if user_id not in self.users:
            return False, "Error: user does not exist" 
        x = self.get_fine(user_id)[2]
        if amount <= 0 or x < amount or amount % 1000 != 0:
            return False, "Error: amount is invalid"
        x = max(self.payments.keys(), default = 0) + 1
        self.payments[x] = PAYMENT(x, user_id, datetime.datetime.now(), amount)
        return True, "Pay fine successfully"

    def pay_membership(self, user_id, membership):
        try:
            user_id = self.to_int(user_id)
        except:
            return False, "Error: input is invalid"
        if user_id not in self.users:
            return False, "Error: user does not exist" 
        if membership == "":
            return False, "Error: membership is invalid" 
        for i, j in MEMBERSHIP.items():
            if membership == j["name"]:
                membership = i
                break
        if membership <= self.users[user_id].membership:
            return False, "Error: already same or lower membership" 
        self.users[user_id].membership = membership
        x = max(self.payments.keys(), default = 0) + 1
        self.payments[x] = PAYMENT(x, user_id, datetime.datetime.now(), MEMBERSHIP[membership]["price"])
        return True, "Pay membership successfully"
        
    def search_books(self, x):
        x = x.strip().lower()
        result = []
        for i in self.books.values():
            if (
                x in str(i.book_id).lower()
                or x in i.title.lower()
                or any(x in author.lower() for author in i.author)
                or x in i.isbn.lower()
            ):
                result.append(i.book_id)
        return True, "Search books successfully", result

    def search_users(self, x):
        x = x.strip().lower()
        result = []
        for i in self.users.values():
            a = self.get_borrowed_books(i.user_id)[2]
            a = [self.books[i].title for i in a]
            if (
                x in str(i.user_id).lower()
                or x in i.name.lower()
                or x in i.email.lower()
                or x in i.phone.lower()
                or any(x in b for b in a)
            ):
                result.append(i.user_id)
        return True, "Search users successfully", result

    def search_transactions(self, x):
        x = x.strip().lower()
        result = []
        for i in self.transactions.values():
            if (
                x in str(i.transaction_id).lower()
                or x in str(i.user_id).lower()
                or x in str(i.book_id).lower()
            ):
                result.append(i.transaction_id)
        return True, "Search transactions successfully", result

    def search_payments(self, x):
        x = x.strip().lower()
        result = []
        for i in self.payments.values():
            if (
                x in str(i.payment_id).lower()
                or x in str(i.user_id).lower()
            ):
                result.append(i.payment_id)
        return True, "Search payments successfully", result

    def filter_book(self, arr, genre, available):
        x = []
        for i in genre:
            for a, b in GENRE.items():
                if b == i:
                    x.append(a)
                    break
        genre = [self.to_int(i) for i in x]
        if available != "":
            try:
                available = self.to_int(available)
                if available < 0:
                    return False, "Error: available is invalid"
            except:
                return False, "Error: available is invalid"
        result = []
        for i in arr:
            x = self.books[i]
            if genre != [] and not any(g in x.genre for g in genre):
                continue
            if available != "" and x.available < available:
                continue
            result.append(i)
        return True, "Filter books successfully", result

    def filter_user(self, arr, membership, role, fine):
        if membership != "":
            for i, j in MEMBERSHIP.items():
                if j["name"] == membership:
                    membership = i
        if role != "":
            if role == "user":
                role = 1
            else:
                role = 0
        if fine != "":
            try:
                fine = self.to_int(fine)
                if fine < 0:
                    return False, "Error: fine is invalid"
            except:
                return False, "Error: fine is invalid"
        result = []
        for i in arr:
            x = self.users[i]
            if membership != "" and membership != x.membership:
                continue
            if role != "" and role != x.role:
                continue
            if fine != "" and self.get_fine(i)[2] < fine:
                continue
            result.append(i)
        return True, "Filter users successfully", result
  
    def filter_transaction(self, arr, returned, fine):
        if returned != "":
            if returned == "yes":
                returned = 1
            else:
                returned = 0
        if fine != "":
            try:
                fine = self.to_int(fine)
                if fine < 0:
                    return False, "Error: fine is invalid"
            except:
                return False, "Error: fine is invalid"
        result = []
        for i in arr:
            x = self.transactions[i]
            if returned != "" and ((x.return_date != None and returned == 0) or (x.return_date == None and returned == 1)):
                continue
            if fine != "" and self.get_fine(x.user_id)[2] < fine:
                continue
            result.append(i)
        return True, "Filter transactions successfully", result




class UI:
    def __init__(self, root, library):
        self.root = root
        self.library = library
        self.current = None

    def clear_screen(self):
        for widget in self.root.winfo_children():
            widget.destroy()

    def login(self):
        self.clear_screen()
        frame = ttk.Frame(self.root)
        frame.grid(row = 0, column = 0, sticky = 'nwse')
        ttk.Label(frame, text = "HELLO!").grid(row = 0, column = 0, columnspan = 3, padx = 10, pady = 10)
        ttk.Label(frame, text = "Email").grid(row = 1, column = 0, sticky = 'w', padx = 10, pady = 10)
        ttk.Label(frame, text = "Password").grid(row = 2, column = 0, sticky = 'w', padx = 10, pady = 10)
        email = ttk.Entry(frame)
        email.grid(row = 1, column = 1, columnspan = 2, padx = 10, pady = 10)
        password = ttk.Entry(frame)
        password.grid(row = 2, column = 1, columnspan = 2, padx = 10, pady = 10)
        def temp():
            x = self.library.check_login(email.get(), password.get())
            if x[0]:
                self.current = x[2]
                messagebox.showinfo("Success", x[1])
                if self.library.users[self.current].role == 0:
                    self.book_admin()  
                else:
                    self.book_user() 
            else:
                messagebox.showerror("Error", x[1])
        ttk.Button(frame, text = "Login", command = temp).grid(row = 3, column = 0, padx = 10, pady = 10)
        ttk.Button(frame, text = "Forget password", command = self.forget_password).grid(row = 3, column = 1, padx = 10, pady = 10)
        ttk.Button(frame, text = "Sign up", command = self.sign_up).grid(row = 3, column = 2, sticky = 'se', padx = 10, pady = 10)
    
    def forget_password(self):
        self.clear_screen()
        frame = ttk.Frame(self.root)
        frame.grid(row = 0, column = 0, sticky = 'nwse')
        ttk.Label(frame, text = "FORGET PASSWORD!").grid(row = 0, column = 0, columnspan = 3, padx = 10, pady = 10)
        field = ["user_id", "email", "phone", "new_password"]
        for i, j in enumerate(field):
            ttk.Label(frame, text = j).grid(row = i + 1, column = 0, sticky = 'w', padx = 10, pady = 10)
        user_id = ttk.Entry(frame)
        user_id.grid(row = 1, column = 1, columnspan = 2, padx = 10, pady = 10)
        email = ttk.Entry(frame)
        email.grid(row = 2, column = 1, columnspan = 2, padx = 10, pady = 10)
        phone = ttk.Entry(frame)
        phone.grid(row = 3, column = 1, columnspan = 2, padx = 10, pady = 10)
        new_password = ttk.Entry(frame)
        new_password.grid(row = 4, column = 1, columnspan = 2, padx = 10, pady = 10)
        def temp():
            x = self.library.forget_password(user_id.get(), email.get(), phone.get(), new_password.get())
            if x[0]:
                messagebox.showinfo("Success", x[1])
                self.login()
            else:
                messagebox.showerror("Error", x[1])
        ttk.Button(frame, text = "Login", command = self.login).grid(row = 5, column = 0, padx = 10, pady = 10)
        ttk.Button(frame, text = "Forget password", command = temp).grid(row = 5, column = 1, padx = 10, pady = 10)
        ttk.Button(frame, text = "Sign up", command = self.sign_up).grid(row = 5, column = 2, sticky = 'se', padx = 10, pady = 10)

    def sign_up(self):
        self.clear_screen()
        frame = ttk.Frame(self.root)
        frame.grid(row = 0, column = 0, sticky = 'nwse')
        ttk.Label(frame, text = "SIGN UP!").grid(row = 0, column = 0, columnspan = 3, padx = 10, pady = 10)
        fields = ["Name", "Email", "Phone", "Password"]
        for i, field in enumerate(fields):
            ttk.Label(frame, text = field).grid(row = i + 1, column = 0, sticky = 'w', padx = 10, pady = 10)
        name = ttk.Entry(frame)
        name.grid(row = 1, column = 1, columnspan = 2, padx = 10, pady = 10)
        email = ttk.Entry(frame)
        email.grid(row = 2, column = 1, columnspan = 2, padx = 10, pady = 10)
        phone = ttk.Entry(frame)
        phone.grid(row = 3, column = 1, columnspan = 2, padx = 10, pady = 10)
        password = ttk.Entry(frame)
        password.grid(row = 4, column = 1, columnspan = 2, padx = 10, pady = 10)
        def temp():
            x = self.library.add_user(name.get(), email.get(), phone.get(), password.get())
            if x[0]:
                messagebox.showinfo("Success", x[1])
                self.login()
            else:
                messagebox.showerror("Error", x[1])
        ttk.Button(frame, text = "Login", command = self.login).grid(row = 5, column = 0, padx = 10, pady = 10)
        ttk.Button(frame, text = "Forget password", command = self.forget_password).grid(row = 5, column = 1, padx = 10, pady = 10)
        ttk.Button(frame, text = "Sign up", command = temp).grid(row = 5, column = 2, sticky = 'se', padx = 10, pady = 10)

    def save_date(self):
        x = messagebox.askyesnocancel("Exit", "Do you want to save before closing?")
        if x is True:
            self.library.save_data("books.xlsx", "users.xlsx", "transactions.xlsx", "payments.xlsx")
            self.root.destroy()
        elif x is False:
            self.root.destroy()

    def bar_user(self):
        self.clear_screen()
        frame = ttk.Frame(self.root)
        frame.grid(row = 0, column = 0, sticky = 'nwse')
        buttons = [
            ("BOOKS", self.book_user),
            ("RETURN", self.return_book),
            ("INFO", self.info),
            ("TRANSACTIONS HISTORY", self.history_transactions),
            ("PAYMENTS HISTORY", self.history_payments),
            ("UPDATE INFO", self.update_info),
            ("LOG OUT", self.login)
        ]
        for i, (a, b) in enumerate(buttons): 
            ttk.Button(frame, text=a, command=b).grid(row=0, column=i, sticky='w', padx=10, pady=10)

    def book_user(self):
        genre_var = []
        self.bar_user()
        frame = ttk.Frame(self.root)
        frame_search = ttk.Frame(self.root)
        frame_sort = ttk.Frame(self.root)
        frame_search.grid(row = 1, column = 0, sticky = 'nwse')
        frame_sort.grid(row = 2, column = 0, sticky = 'nwse')
        frame.grid(row = 3, column = 0, sticky = 'nwse')
        # BORROW BOOK
        def temp(event):
            selected = table.selection()
            if not selected:
                return  
            book_id = table.item(selected[0])['values'][0]
            confirm = messagebox.askyesno("Confirm Borrow", "Are you sure you want to borrow this book?")
            if not confirm:
                return
            x = self.library.borrow_book(self.current, book_id)
            if x[0]:
                messagebox.showinfo("Success", x[1])
                self.book_user()
            else:
                messagebox.showerror("Error", x[1])
        # SEARCH AND FILTER
        def abc():
            x = [self.library.books[i] for i in self.library.filter_book(self.library.search_books(search.get())[2], 
                                                                        genre_var, 
                                                                        available.get())[2]]
            table.delete(*table.get_children())
            for i in x: 
                a = " | ".join(i.author)
                b = " | ".join([(GENRE[j]) for j in i.genre])
                c = [i.book_id, i.title, a, i.year, b, i.isbn, i.available]
                table.insert(parent = '', index = 'end', values = c)
        # SEARCH 
        search = ttk.Entry(frame_search)
        search.grid(row = 0, column = 0, columnspan = 2, padx = 10, pady = 10)
        ttk.Button(frame_search, text = "Search", command = abc).grid(row = 0, column = 2, padx = (10, 100), pady = 10)
        # AVAILABLE
        available = ttk.Entry(frame_search)
        available.grid(row = 0, column = 3, padx = 10, pady = 10)
        ttk.Button(frame_search, text = "Available", command = abc).grid(row = 0, column = 4, padx = (10, 100), pady = 10)
        # GENRE
        def open_popup():
            popup = tk.Toplevel(frame_search)
            popup.rowconfigure(0, weight=1)
            popup.columnconfigure(0, weight=1)
            frame2 = tk.Frame(popup)
            frame2.grid(row=0, column=0, sticky="nsew")
            frame2.rowconfigure(0, weight=1)
            frame2.columnconfigure(0, weight=1)
            listbox = tk.Listbox(frame2, selectmode=tk.MULTIPLE)
            for i in GENRE.values():
                listbox.insert(tk.END, i)
            listbox.grid(row=0, column=0, sticky="nsew", padx=10, pady=10)
            def get_selected():
                nonlocal genre_var
                genre_var.clear()
                genre_var.extend([listbox.get(i) for i in listbox.curselection()])
                popup.destroy()
                abc()
            tk.Button(frame2, text="Get Selected", command=get_selected).grid(row=1, column=0, sticky="ew", padx=10, pady=10)
        ttk.Button(frame_search, text = "Genre", command = open_popup).grid(row = 0, column = 5, padx = 10, pady = 10)
        # TABLE
        table = ttk.Treeview(frame, 
            columns = ('book_id', 'title', 'author', 'year', 'genre', 'isbn', 'available'), 
            show='headings')
        table.bind("<Double-1>", temp)
        table.heading('book_id', text = 'BOOK ID')
        table.heading('title', text = 'TITLE')
        table.heading('author', text = 'AUTHOR')
        table.heading('year', text = 'YEAR')
        table.heading('genre', text = 'GENRE')
        table.heading('isbn', text = 'ISBN')
        table.heading('available', text = 'AVAILABLE')
        table.pack(fill="both", expand=True)
        for i in self.library.books.values(): 
            a = " | ".join(i.author)
            b = " | ".join([(GENRE[j]) for j in i.genre])
            c = [i.book_id, i.title, a, i.year, b, i.isbn, i.available]
            table.insert(parent = '', index = 'end', values = c)

    def return_book(self):
        self.bar_user()
        frame = ttk.Frame(self.root)
        frame.grid(row = 1, column = 0, sticky = 'nwse')
        table = ttk.Treeview(frame, 
                            columns = ('book_id', 'title', 'author', 'year', 'genre', 'isbn', 'available'), 
                            show='headings')
        def temp(event):
            selected = table.selection()
            if not selected:
                return  
            book_id = table.item(selected[0])['values'][0]
            x = self.library.get_transaction(self.current, book_id)
            if not x[0]:
                messagebox.showerror("Error", x[1])
                return 
            transaction_id = x[2]
            x = self.library.return_book(self.current, book_id, transaction_id)
            if x[0]:
                messagebox.showinfo("Success", x[1])
                self.return_book()
            else:
                messagebox.showerror("Error", x[1])
        table.bind("<Double-1>", temp)
        table.heading('book_id', text = 'BOOK ID')
        table.heading('title', text = 'TITLE')
        table.heading('author', text = 'AUTHOR')
        table.heading('year', text = 'YEAR')
        table.heading('genre', text = 'CATEGORY')
        table.heading('isbn', text = 'ISBN')
        table.heading('available', text = 'COPY AVAILABLE')
        table.pack(fill="both", expand=True)
        for i in self.library.transactions.values():
            if i.user_id == self.current and i.return_date == None:
                x = self.library.books[i.book_id]
                a = " | ".join(x.author)
                b = " | ".join([(GENRE[j]) for j in x.genre])
                c = [x.book_id, x.title, a, x.year, b, x.isbn, x.available]
                table.insert(parent = '', index = 'end', values = c)
 
    def info(self):
        self.bar_user()
        frame = ttk.Frame(self.root)
        frame.grid(row = 1, column = 0, sticky = 'nwse')
        user = self.library.users[self.current]
        x = [
            ("USER ID", user.user_id),
            ("NAME", user.name),
            ("EMAIL", user.email),
            ("PHONE", user.phone),
            ("ROLE", "Admin" if user.role == 0 else "User"),
            ("MEMBERSHIP", MEMBERSHIP[user.membership]["name"]),
            ("FINE", self.library.get_fine(self.current)[2])]
        for i, (a, b) in enumerate(x):
            ttk.Label(frame, text=a).grid(row=i, column=0, sticky='w', padx=10, pady=10)
            ttk.Label(frame, text=b).grid(row=i, column=1, sticky='w', padx=10, pady=10)

    def history_transactions(self):
        self.bar_user()
        frame = ttk.Frame(self.root)
        frame.grid(row = 1, column = 0, sticky = 'nwse')
        table = ttk.Treeview(frame, 
                            columns = ('transaction_id', 'user_id', 'book_id', 'issue_date', 'due_date', 'return_date', 'fine'), 
                            show='headings')
        table.heading('transaction_id', text = 'TRANSACTION ID')
        table.heading('user_id', text = 'USER ID')
        table.heading('book_id', text = 'BOOK ID')
        table.heading('issue_date', text = 'ISSUE DATE')
        table.heading('due_date', text = 'DUE DATE')
        table.heading('return_date', text = 'RETURN DATE')
        table.heading('fine', text = 'FINE')
        table.pack(fill="both", expand=True)
        for i in self.library.transactions.values(): 
            if i.user_id == self.current:
                table.insert(parent = '', index = 'end', values = i.get_info())

    def history_payments(self):
        self.bar_user()
        frame = ttk.Frame(self.root)
        frame.grid(row = 1, column = 0, sticky = 'nwse')
        table = ttk.Treeview(frame, 
                            columns = ('payment_id', 'user_id', 'date', 'amount'), 
                            show='headings')
        table.heading('payment_id', text = 'PAYMENT ID')
        table.heading('user_id', text = 'USER ID')
        table.heading('date', text = 'DATE')
        table.heading('amount', text = 'AMOUNT')
        table.pack(fill="both", expand=True)
        for i in self.library.payments.values(): 
            if i.user_id == self.current:
                table.insert(parent = '', index = 'end', values = i.get_info())

    def update_info(self):
        self.bar_user()
        frame = ttk.Frame(self.root)
        frame.grid(row = 1, column = 0, sticky = 'nwse')
        fields = ["Name", "Email", "Phone"]
        for i, field in enumerate(fields):
            ttk.Label(frame, text = field).grid(row = i, column = 0, sticky = 'w', padx = 10, pady = 10)
        name = ttk.Entry(frame)
        name.grid(row = 0, column = 1, columnspan = 2, padx = 10, pady = 10)
        email = ttk.Entry(frame)
        email.grid(row = 1, column = 1, columnspan = 2, padx = 10, pady = 10)
        phone = ttk.Entry(frame)
        phone.grid(row = 2, column = 1, columnspan = 2, padx = 10, pady = 10)
        def temp():
            x = self.library.update_user(self.current, name.get(), email.get(), phone.get())
            if x[0]:
                messagebox.showinfo("Success", x[1])
                self.update_info()
            else:
                messagebox.showerror("Error", x[1])
        ttk.Button(frame, text = "Update", command = temp).grid(row = 4, column = 2, sticky = 'se', padx = 10, pady = 10)
    
    def bar_admin(self):
        self.clear_screen()
        frame = ttk.Frame(self.root)
        frame.grid(row=0, column=0, sticky='nwse')
        buttons = [
            ("BOOKS", self.book_admin),
            ("USERS", self.users),
            ("TRANSACTIONS", self.transactions),
            ("PAYMENTS", self.payments),
            ("ADD BOOK", self.add_book),
            ("ADD USER", self.add_user),
            ("UPDATE BOOK", self.update_book),
            ("UPDATE USER", self.update_user),
            ("PAY FINE", self.pay_fine),
            ("PAY MEMBERSHIP", self.pay_membership),
            ("LOG OUT", self.login)
        ]
        for i, (t, c) in enumerate(buttons):
            ttk.Button(frame, text=t, command=c).grid(row=0, column=i, padx=10, pady=10, sticky='w')
        
    def book_admin(self):
        genre_var = []
        self.bar_admin()
        frame = ttk.Frame(self.root)
        frame_search = ttk.Frame(self.root)
        frame_search.grid(row = 1, column = 0, sticky = 'nwse')
        frame.grid(row = 2, column = 0, sticky = 'nwse')
        # DELETE BOOK
        def temp(event):
            selected = table.selection()
            if not selected:
                return  
            book_id = table.item(selected[0])['values'][0]
            confirm = messagebox.askyesno("Confirm Delete", "Are you sure you want to delete this book?")
            if not confirm:
                return
            x = self.library.delete_book(book_id)
            if x[0]:
                messagebox.showinfo("Success", x[1])
                self.book_admin()
            else:
                messagebox.showerror("Error", x[1])
        # SEARCH AND FILTER
        def abc():
            x = [self.library.books[i] for i in self.library.filter_book(self.library.search_books(search.get())[2], 
                                                                        genre_var, 
                                                                        available.get())[2]]
            table.delete(*table.get_children())
            for i in x: 
                a = " | ".join(i.author)
                b = " | ".join([(GENRE[j]) for j in i.genre])
                c = [i.book_id, i.title, a, i.year, b, i.isbn, i.available]
                table.insert(parent = '', index = 'end', values = c)
        # SEARCH 
        search = ttk.Entry(frame_search)
        search.grid(row = 0, column = 0, columnspan = 2, padx = 10, pady = 10)
        ttk.Button(frame_search, text = "Search", command = abc).grid(row = 0, column = 2, padx = (10, 100), pady = 10)
        # AVAILABLE
        available = ttk.Entry(frame_search)
        available.grid(row = 0, column = 3, padx = 10, pady = 10)
        ttk.Button(frame_search, text = "Available", command = abc).grid(row = 0, column = 4, padx = (10, 100), pady = 10)
        # GENRE
        def open_popup():
            popup = tk.Toplevel(frame_search)
            popup.rowconfigure(0, weight=1)
            popup.columnconfigure(0, weight=1)
            frame2 = tk.Frame(popup)
            frame2.grid(row=0, column=0, sticky="nsew")
            frame2.rowconfigure(0, weight=1)
            frame2.columnconfigure(0, weight=1)
            listbox = tk.Listbox(frame2, selectmode=tk.MULTIPLE)
            for i in GENRE.values():
                listbox.insert(tk.END, i)
            listbox.grid(row=0, column=0, sticky="nsew", padx=10, pady=10)
            def get_selected():
                nonlocal genre_var
                genre_var.clear()
                genre_var.extend([listbox.get(i) for i in listbox.curselection()])
                popup.destroy()
                abc()
            tk.Button(frame2, text="Get Selected", command=get_selected).grid(row=1, column=0, sticky="ew", padx=10, pady=10)
        ttk.Button(frame_search, text = "Genre", command = open_popup).grid(row = 0, column = 5, padx = 10, pady = 10)
        # TABLE
        table = ttk.Treeview(frame, 
            columns = ('book_id', 'title', 'author', 'year', 'genre', 'isbn', 'available'), 
            show='headings')
        table.bind("<Double-1>", temp)
        table.heading('book_id', text = 'BOOK ID')
        table.heading('title', text = 'TITLE')
        table.heading('author', text = 'AUTHOR')
        table.heading('year', text = 'YEAR')
        table.heading('genre', text = 'GENRE')
        table.heading('isbn', text = 'ISBN')
        table.heading('available', text = 'AVAILABLE')
        table.pack(fill="both", expand=True)
        for i in self.library.books.values(): 
            a = " | ".join(i.author)
            b = " | ".join([(GENRE[j]) for j in i.genre])
            c = [i.book_id, i.title, a, i.year, b, i.isbn, i.available]
            table.insert(parent = '', index = 'end', values = c)
                
    def users(self):
        self.bar_admin()
        frame = ttk.Frame(self.root)
        frame_search = ttk.Frame(self.root)
        frame_search.grid(row = 1, column = 0, sticky = 'nwse')
        frame.grid(row = 2, column = 0, sticky = 'nwse')
        # DELETE USER
        def temp(event):
            selected = table.selection()
            if not selected:
                return  
            user_id = table.item(selected[0])['values'][0]
            confirm = messagebox.askyesno("Confirm Delete", "Are you sure you want to delete this user?")
            if not confirm:
                return
            x = self.library.delete_user(user_id)
            if x[0]:
                messagebox.showinfo("Success", x[1])
                self.users()
            else:
                messagebox.showerror("Error", x[1])
        # SEARCH AND FILTER
        def abc():
            x = [self.library.users[i] for i in self.library.filter_user(self.library.search_users(search.get())[2], 
                                                                        membership.get(),
                                                                        role.get(), 
                                                                        fine.get())[2]]
            table.delete(*table.get_children())
            for i in x: 
                a = " | ".join(map(str, self.library.get_borrowed_books(i.user_id)[2]))
                b = self.library.get_fine(i.user_id)[2]
                c = "Admin" if i.role == 0 else "User"
                d = [i.user_id, i.name, i.email, i.phone, c, i.membership, a, b]
                table.insert(parent = '', index = 'end', values = d) 
        # SEARCH   
        search = ttk.Entry(frame_search)
        search.grid(row = 0, column = 0, columnspan = 2, padx = 10, pady = 10)
        ttk.Button(frame_search, text = "Search", command = abc).grid(row = 0, column = 2, padx = (10, 100), pady = 10)
        # FINE
        fine = ttk.Entry(frame_search)
        fine.grid(row = 0, column = 3, padx = 10, pady = 10)
        ttk.Button(frame_search, text = "Fine", command = abc).grid(row = 0, column = 4, padx = (10, 100), pady = 10)
        # MEMBERSHIP
        membership = ttk.Combobox(frame_search, values=[MEMBERSHIP[i]["name"] for i in MEMBERSHIP], state="readonly")
        membership.grid(row=0, column=5, padx = 10, pady=10)
        a = None
        def on_select(event):
            nonlocal a
            current = membership.get()
            if current == a:
                membership.set("")
                a = None
            else:
                a = current
        membership.bind("<<ComboboxSelected>>", on_select)
        ttk.Button(frame_search, text = "Membership", command = abc).grid(row = 0, column = 6, padx = (10, 100), pady = 10)
        # ROLE
        role = ttk.Combobox(frame_search, values=["admin", "user"], state="readonly")
        role.grid(row=0, column=7, padx = 10, pady=10)
        b = None
        def on_select(event):
            nonlocal b
            current = role.get()
            if current == b:
                role.set("")
                b = None
            else:
                b = current
        role.bind("<<ComboboxSelected>>", on_select)
        ttk.Button(frame_search, text = "Role", command = abc).grid(row = 0, column = 8, padx = (10, 100), pady = 10)
        # TABLE
        table = ttk.Treeview(frame, 
                            columns = ('user_id', 'name', 'email', 'phone', 'role', 'membership', 'borrowed_books', 'fine'), 
                            show='headings')
        table.bind("<Double-1>", temp)
        table.heading('user_id', text = 'USER ID')
        table.heading('name', text = 'NAME')
        table.heading('email', text = 'EMAIL')
        table.heading('phone', text = 'PHONE')
        table.heading('role', text = 'ROLE')
        table.heading('membership', text = 'MEMBERSHIP')
        table.heading('borrowed_books', text = 'BORROWED BOOKS')
        table.heading('fine', text = 'FINE')
        table.pack(fill="both", expand=True)
        for i in self.library.users.values(): 
            a = " | ".join(map(str, self.library.get_borrowed_books(i.user_id)[2]))
            b = self.library.get_fine(i.user_id)[2]
            c = "Admin" if i.role == 0 else "User"
            d = MEMBERSHIP[i.membership]["name"]
            e = [i.user_id, i.name, i.email, i.phone, c, d, a, b]
            table.insert(parent = '', index = 'end', values = e) 

    def transactions(self):
        self.bar_admin()
        frame = ttk.Frame(self.root)
        frame_search = ttk.Frame(self.root)
        frame_search.grid(row = 1, column = 0, sticky = 'nwse')
        frame.grid(row = 2, column = 0, sticky = 'nwse')
        # SEARCH AND FILTER
        def abc():
            x = [self.library.transactions[i] for i in self.library.filter_transaction(self.library.search_transactions(search.get())[2], 
                                                                        returned.get(), 
                                                                        fine.get())[2]]
            table.delete(*table.get_children())
            for i in x: 
                x = i.get_info()
                if x[5] is None:
                    x[5] = ""
                table.insert(parent = '', index = 'end', values = x)
        # SEARCH
        search = ttk.Entry(frame_search)
        search.grid(row = 0, column = 0, columnspan = 2, padx = 10, pady = 10)
        ttk.Button(frame_search, text = "Search", command = abc).grid(row = 0, column = 2, padx = (10, 100), pady = 10)
        # RETURNED
        returned = ttk.Combobox(frame_search, values=["yes", "no"], state="readonly")
        returned.grid(row=0, column=3, padx = 10, pady=10)
        b = None
        def on_select(event):
            nonlocal b
            current = returned.get()
            if current == b:
                returned.set("")
                b = None
            else:
                b = current
        returned.bind("<<ComboboxSelected>>", on_select)
        ttk.Button(frame_search, text = "Returned", command = abc).grid(row = 0, column = 4, padx = (10, 100), pady = 10)
        # FINE
        fine = ttk.Entry(frame_search)
        fine.grid(row = 0, column = 5, padx = 10, pady = 10)
        ttk.Button(frame_search, text = "Fine", command = abc).grid(row = 0, column = 6, padx = (10, 100), pady = 10)
        # TABLE
        table = ttk.Treeview(frame, 
                            columns = ('transaction_id', 'user_id', 'book_id', 'issue_date', 'due_date', 'return_date', 'fine'), 
                            show='headings')
        table.heading('transaction_id', text = 'TRANSACTION ID')
        table.heading('user_id', text = 'USER ID')
        table.heading('book_id', text = 'BOOK ID')
        table.heading('issue_date', text = 'ISSUE DATE')
        table.heading('due_date', text = 'DUE DATE')
        table.heading('return_date', text = 'RETURN DATE')
        table.heading('fine', text = 'FINE')
        table.pack(fill="both", expand=True)
        for i in self.library.transactions.values(): 
            x = i.get_info()
            if x[5] is None:
                x[5] = ""
            table.insert(parent = '', index = 'end', values = x)

    def payments(self):
        self.bar_admin()
        frame = ttk.Frame(self.root)
        frame_search = ttk.Frame(self.root)
        frame_search.grid(row = 1, column = 0, sticky = 'nwse')
        frame.grid(row = 2, column = 0, sticky = 'nwse')
        table = ttk.Treeview(frame, 
                            columns = ('payment_id', 'user_id', 'date', 'amount'),
                            show='headings')
        def abc(x):
            temp1 = [self.library.payments[i] for i in self.library.search_payments(x)[2]]
            table.delete(*table.get_children())
            for i in temp1: 
                table.insert(parent = '', index = 'end', values = i.get_info())
        search = ttk.Entry(frame_search)
        search.grid(row = 0, column = 0, columnspan = 2, padx = 10, pady = 10)
        ttk.Button(frame_search, text = "Search", command = lambda: abc(search.get())).grid(row = 0, column = 2, padx = 10, pady = 10)
        table.heading('payment_id', text = 'PAYMENT ID')
        table.heading('user_id', text = 'USER ID')
        table.heading('date', text = 'DATE')
        table.heading('amount', text = 'AMOUNT')
        table.pack(fill="both", expand=True)
        for i in self.library.payments.values(): 
            table.insert(parent = '', index = 'end', values = i.get_info())

    def add_book(self):
        self.bar_admin()
        frame = ttk.Frame(self.root)
        frame.grid(row = 1, column = 0, sticky = 'nwse')
        labels=["Title","Author","Year","Genre","ISBN","Available"]
        entries=[]
        for i,l in enumerate(labels):
            ttk.Label(frame,text=l).grid(row=i,column=0,sticky='w',padx=10,pady=5)
            e=ttk.Entry(frame)
            e.grid(row=i,column=1,padx=10,pady=5)
            entries.append(e)
        def submit():
            x=self.library.add_book(
                entries[0].get(),
                entries[1].get(),
                entries[2].get(),
                entries[3].get(),
                entries[4].get(),
                entries[5].get()
            )
            if x[0]:
                messagebox.showinfo("Success",x[1])
                self.book_admin()
            else:
                messagebox.showerror("Error",x[1])
        ttk.Button(frame,text="ADD",command=submit).grid(row=len(labels),column=1,sticky='e',padx=10,pady=10)
        
    def add_user(self):
        self.bar_admin()
        frame=ttk.Frame(self.root)
        frame.grid(row=1,column=0,sticky='nwse')
        labels=["Name","Email","Phone","Password"]
        entries=[]
        for i,l in enumerate(labels):
            ttk.Label(frame,text=l).grid(row=i,column=0,sticky='w',padx=10,pady=10)
            e=ttk.Entry(frame)
            e.grid(row=i,column=1,padx=10,pady=5)
            entries.append(e)
        def submit():
            x=self.library.add_user(
                entries[0].get(),
                entries[1].get(),
                entries[2].get(),
                entries[3].get()
            )
            if x[0]:
                messagebox.showinfo("Success",x[1])
                self.users()
            else:
                messagebox.showerror("Error",x[1])
        ttk.Button(frame,text="ADD",command=submit).grid(row=len(labels),column=1,sticky='e',padx=10,pady=10)
        
    def update_book(self):
        self.bar_admin()
        frame=ttk.Frame(self.root)
        frame.grid(row=1,column=0,sticky='nwse')
        labels=["Book ID","Title","Author","Year","Genre","ISBN","Available"]
        entries=[]
        for i,l in enumerate(labels):
            ttk.Label(frame,text=l).grid(row=i,column=0,sticky='w',padx=10,pady=5)
            e=ttk.Entry(frame)
            e.grid(row=i,column=1,padx=10,pady=5)
            entries.append(e)
        def submit():
            x=self.library.update_book(
                entries[0].get(),
                entries[1].get(),
                entries[2].get(),
                entries[3].get(),
                entries[4].get(),
                entries[5].get(),
                entries[6].get()
            )
            if x[0]:
                messagebox.showinfo("Success",x[1])
                self.book_admin()
            else:
                messagebox.showerror("Error",x[1])
        ttk.Button(frame,text="UPDATE",command=submit).grid(row=len(labels),column=1,sticky='e',padx=10,pady=10)

    def update_user(self):
        self.bar_admin()
        frame=ttk.Frame(self.root)
        frame.grid(row=1,column=0,sticky='nwse')
        labels=["User ID","Name","Email","Phone"]
        entries=[]
        for i,l in enumerate(labels):
            ttk.Label(frame,text=l).grid(row=i,column=0,sticky='w',padx=10,pady=5)
            e=ttk.Entry(frame)
            e.grid(row=i,column=1,padx=10,pady=5)
            entries.append(e)
        def submit():
            x=self.library.update_user(
                entries[0].get(),
                entries[1].get(),
                entries[2].get(),
                entries[3].get())
            if x[0]:
                messagebox.showinfo("Success",x[1])
                self.users()
            else:
                messagebox.showerror("Error",x[1])
        ttk.Button(frame,text="UPDATE",command=submit).grid(row=len(labels),column=1,sticky='e',padx=10,pady=10)

    def pay_fine(self):
        self.bar_admin()
        frame=ttk.Frame(self.root)
        frame.grid(row=1,column=0,sticky='nwse')
        ttk.Label(frame,text="User ID").grid(row=0,column=0,sticky='w',padx=10,pady=5)
        ttk.Label(frame,text="Amount").grid(row=1,column=0,sticky='w',padx=10,pady=5)
        user_id = ttk.Entry(frame)
        amount = ttk.Entry(frame)
        user_id.grid(row=0,column=1, columnspan = 2,padx=10,pady=10)
        amount.grid(row=1,column=1, columnspan = 2, padx=10,pady=10)
        def abc():
            x = self.library.pay_fine(user_id.get(), amount.get())
            if x[0]:
                messagebox.showinfo("Success",x[1])
                self.pay_fine()
            else:
                messagebox.showerror("Error",x[1])
        ttk.Button(frame,text="PAY",command = abc).grid(row=2,column=1,sticky='e',padx=10,pady=10)

    def pay_membership(self):
        self.bar_admin()
        frame=ttk.Frame(self.root)
        frame.grid(row=1,column=0,sticky='nwse')
        ttk.Label(frame,text="User ID").grid(row=0,column=0,sticky='w',padx=10,pady=5)
        user_id = ttk.Entry(frame)
        user_id.grid(row=0,column=1, columnspan = 2,padx=10,pady=10)
        ttk.Label(frame,text="Membership").grid(row=1,column=0,sticky='w',padx=10,pady=5)
        membership = ttk.Combobox(frame, values=[MEMBERSHIP[i]["name"] for i in MEMBERSHIP], state="readonly")
        membership.grid(row=1, column=1, padx = 10, pady=10)
        def abc():
            x = self.library.pay_membership(user_id.get(), membership.get())
            if x[0]:
                messagebox.showinfo("Success",x[1])
                self.pay_membership()
            else:
                messagebox.showerror("Error",x[1])
        ttk.Button(frame,text="PAY",command = abc).grid(row=2,column=1,sticky='e',padx=10,pady=10)


root = tk.Tk()
root.title("LIBRARY MANAGEMENT SYSTEM")
root.rowconfigure(2, weight=1)
root.columnconfigure(0, weight=1)

x = LIBRARY()
print(x.load_data("books.xlsx", "users.xlsx", "transactions.xlsx", "payments.xlsx"))
y = UI(root, x)
y.login()
root.protocol("WM_DELETE_WINDOW", y.save_date)
root.mainloop()