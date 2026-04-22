import mysql.connector
import colorama
import datetime
import wx
import wx.grid
import wx.xrc
from openpyxl import Workbook






# درست کردن دیتا بیس
class Mydatabase():
    def __init__(self):
        self.con5 = mysql.connector.connect(
            host='localhost',
            user='root',
            password='P@ssw0rd'
        )
        
        self.con5.database = 'myData5'  # اگر این کد را نزاریم  دیتابیس رو پیدا نمیکند
        self.cursor = self.con5.cursor()

        



    def myExecute(self):
        return self.cursor.execute('CREATE DATABASE IF NOT EXISTS myData5'), self.con5.commit()




    # def mySelect(self):
    #     return self.cursor.execute('USE myData5'), self.con5.commit(), print(' this is database')




    def myClose(self):
        return self.cursor.close(), self.con5.close()










#book table
class Mybooks(Mydatabase):
    def __init__(self):
        super().__init__()
        #self.tabel_name = books_Table
       



    def createTabelBook(self):
        self.cursor = self.con5.cursor()
        self.cursor.execute('''CREATE TABLE IF NOT EXISTS books_table (id INT AUTO_INCREMENT PRIMARY KEY,
                             title VARCHAR(50), publisher VARCHAR(50), mojoodi INT(100), genre VARCHAR(100))''')
        self.con5.commit()
        print(' creating table')




    
    def insertBooks(self, bname, pname, mojod, genre):
        self.cursor = self.con5.cursor()
        self.bookname = bname
        self.pubname = pname
        self.stock = mojod
        self.genre = genre
        self.sql = "INSERT INTO books_table(title, publisher, mojoodi, genre) VALUES (%s, %s, %s, %s)"
        self.values = (self.bookname, self.pubname, self.stock, self.genre)
        self.cursor.execute(self.sql, self.values)
        self.con5.commit()  # اگر این کد نباشه  اطلاعات وارد جدول نمیشه




    def sentBooks(self, bname, pname, mojod, genre):
        self.cursor = self.con5.cursor()
        sql = 'SELECT * FROM books_table WHERE title= %s AND publisher= %s AND mojoodi= %s AND genre= %s'
        values = (bname, pname, mojod, genre)
        self.cursor.execute(sql, values)
        self.result2 = self.cursor.fetchone()
        self.con5.commit()
        return self.result2







    

#memmbers table


class Members(Mydatabase):
    def __init__(self):
        super().__init__()


    def createMembersTable(self):
        self.cursor = self.con5.cursor()
        self.cursor.execute('''CREATE TABLE IF NOT EXISTS members_table(id INT AUTO_INCREMENT PRIMARY KEY,
                             name VARCHAR(50), lastname VARCHAR(50), time_join VARCHAR(300))''')
      
        self.con5.commit()
        print('creating members ')





    def insertMembers(self, mname, mlastname, mship):
        self.cursor = self.con5.cursor()
        self.name = mname
        self.lastname = mlastname
        self.dur = mship
        self.sql = "INSERT INTO members_table(name, lastname, time_join) VALUES (%s, %s, %s)"
        self.values = (self.name, self.lastname, self.dur)
        self.cursor.execute(self.sql, self.values)
        self.con5.commit()




    def sendDatatoExcel(self):
        self.cursor = self.con5.cursor()
        Member_s1 = Workbook()
        Member_s2 = Member_s1.active
        self.sql = 'SELECT * FROM members_table'
        self.cursor.execute(self.sql)
        data = self.cursor.fetchall()
        self.con5.commit()
        for row_index, row_data in enumerate(data, start=1):
            for col_index, cell_data in enumerate(row_data, start= 1):
                Member_s2.cell(row= row_index, column= col_index, value= cell_data)
        Member_s1.save('members.xlxs')









    # # تابعی اطلاعات رو از دیتا میگیرد وارد جدول گرافیگی میکند
    #
    #
    # def sentInformation(self, mname, mlastname, mship):
    #     self.cursor = self.con5.cursor()
    #     sql = 'SELECT * FROM members_table WHERE name= %s AND lastname= %s AND time_join= %s'
    #     values = (mname, mlastname, mship)
    #     self.cursor.execute(sql, values)
    #     self.result = self.cursor.fetchone()
    #     self.con5.commit()
    #     return self.result
    #
    #

    #
    # def MtoGrid(self):
    #     self.cursor = self.con5.cursor()
    #     self.cursor.execute('SELECT name, lastname, time_join FROM members_table ORDER BY id')
    #     self.result = self.cursor.fetchall()
    #     self.con5.commit()
    #     return self.result
    


    
    


    

    








#GRAPHIC FRAMES
#################################################################################################
#################################################################################################
#################################################################################################





class Memberregisterform(wx.Frame):
    def __init__(self):
        super().__init__(None, title=' join the library', size=(300, 700))

        p1 = wx.Panel(self)
        p1.SetBackgroundColour('#FF8F8F')       #form

        bsizer1 = wx.BoxSizer(wx.VERTICAL)      #layout


        self.name = wx.TextCtrl(p1, style=wx.EXPAND)
        self.name.SetHint(' name')
        bsizer1.Add(self.name, 0,  wx.ALIGN_CENTRE | wx.ALL, 7)


        self.lastname = wx.TextCtrl(p1, style=wx.EXPAND)
        self.lastname.SetHint(' lastname')
        bsizer1.Add(self.lastname, 0,  wx.ALIGN_CENTRE | wx.ALL, 7)




        membership_label = wx.StaticText(p1, label=' start membership')
        bsizer1.Add(membership_label, 0, wx.ALIGN_CENTER | wx.ALL, 9)



        self.year = wx.TextCtrl(p1, style=wx.EXPAND)
        self.year.SetHint(' year ')
        bsizer1.Add(self.year, 0, wx.ALIGN_CENTER | wx.ALL, 7)


        self.month = wx.TextCtrl(p1, style=wx.EXPAND)
        self.month.SetHint(' month ')
        bsizer1.Add(self.month, 0, wx.ALIGN_CENTER | wx.ALL, 7)



        self.day = wx.TextCtrl(p1, style=wx.EXPAND)
        self.day.SetHint(' day ')
        bsizer1.Add(self.day, 0, wx.ALIGN_CENTER | wx.ALL, 7)





        info_btn = wx.Button(p1, label=' OK')
        info_btn.Bind(wx.EVT_BUTTON, self.keepInfo)
        bsizer1.Add(info_btn, 0, wx.ALIGN_CENTER | wx.ALL, 10)
        

        back_btn1 = wx.Button(p1, label=' back')
        back_btn1.Bind(wx.EVT_BUTTON, self.backButton1)
        bsizer1.Add(back_btn1, 0, wx.ALIGN_CENTER | wx.ALL, 10)



        p1.SetSizer(bsizer1)
        p1.Layout()
        p1.Centre(wx.BOTH)



    def keepInfo(self, event):
        name = str(self.name.GetValue())
        lastname = str(self.lastname.GetValue())
        start_year = str(self.year.GetValue())
        start_month = str(self.month.GetValue())
        start_day = str(self.day.GetValue())
        #the_start_membership = f'{ start_year} - {start_month} - {start_day}'


        y = int(start_year)
        m = int(start_month)
        d = int(start_day)
        date1 = datetime.datetime(y, m, d)
        date2 = datetime.datetime.now()
        duration_membership = (date2 - date1).days


        m2 = Members()
        m2.insertMembers(name, lastname, duration_membership)


        wx.MessageBox('welcome', 'good', wx.OK | wx.ICON_INFORMATION)




    def backButton1(self, event):
        sub3 = LoginForm()
        sub3.Show()
        self.Hide()
        w = wx.App(False)
        w.MainLoop()






class AddBooks(wx.Frame):
    def __init__(self):
        super().__init__(None, title=' Add new book', size=(500, 600))

        self.p2 = wx.Panel(self)
        self.p2.SetBackgroundColour('#DEE791')

        self.bsizer2 = wx.BoxSizer(wx.VERTICAL)  # layout

        bookName_label = wx.StaticText(self.p2, label=' title')
        self.bsizer2.Add(bookName_label, 0, wx.ALIGN_CENTER | wx.ALL, 9)

        self.bookname = wx.TextCtrl(self.p2, style=wx.EXPAND)
        self.bsizer2.Add(self.bookname, 0, wx.ALIGN_CENTER | wx.ALL, 7)



        publisher_label = wx.StaticText(self.p2, label=' publisher')
        self.bsizer2.Add(publisher_label, 0, wx.ALIGN_CENTER | wx.ALL, 9)

        self.pub = wx.TextCtrl(self.p2, style=wx.EXPAND)
        self.bsizer2.Add(self.pub, 0, wx.ALIGN_CENTER | wx.ALL, 7)



        genre_label = wx.StaticText(self.p2, label=' genre')
        self.bsizer2.Add(genre_label, 0, wx.ALIGN_CENTER | wx.ALL, 9)

        self.ge = wx.TextCtrl(self.p2, style=wx.EXPAND)
        self.bsizer2.Add(self.ge, 0, wx.ALIGN_CENTER | wx.ALL, 7)



        supply_label = wx.StaticText(self.p2, label=' supply')
        self.bsizer2.Add(supply_label, 0, wx.ALIGN_CENTER | wx.ALL, 9)

        self.stock = wx.TextCtrl(self.p2, style=wx.EXPAND)
        self.bsizer2.Add(self.stock, 0, wx.ALIGN_CENTER | wx.ALL, 7)


        book_btn = wx.Button(self.p2, label=' enlist')
        book_btn.Bind(wx.EVT_BUTTON, self.keepBook)
        self.bsizer2.Add(book_btn, 0, wx.ALIGN_CENTER | wx.ALL, 10)



        back_btn2 = wx.Button(self.p2, label=' back')
        back_btn2.Bind(wx.EVT_BUTTON, self.backButton2)
        self.bsizer2.Add(back_btn2, 0, wx.ALIGN_CENTER | wx.ALL, 10)


        self.p2.SetSizer(self.bsizer2)
        self.p2.Layout()
        self.p2.Centre()






    # فرم گرافیکی که اطلاعات مای اس کیو ال را میگیرد
    def keepBook(self, event):
        name = str(self.bookname.GetValue())
        publisher = str(self.pub.GetValue())
        genre = str(self.ge.GetValue())
        stock = str(self.stock.GetValue())

        b1 = Mybooks()
        b1.insertBooks(name, publisher, stock, genre)
        wx.MessageBox('add book', 'done', wx.OK | wx.ICON_EXCLAMATION)




    def backButton2(self, event):
        sub2 = LoginForm()
        sub2.Show()
        self.Hide()
        w = wx.App(False)
        w.MainLoop()





class ListForm(wx.Frame):
    def __init__(self):
        super().__init__(None, title="List", size=(500, 300))
        p3 = wx.Panel(self)
        p3.SetBackgroundColour("#C2E2FA")       #form

        bsizer3 = wx.GridSizer( 10, 3, 1, 1 )      #layout

        name_label = wx.StaticText(p3, label='name')
        bsizer3.Add(name_label, 0, wx.ALIGN_CENTER | wx.ALL, 9)


        lastname_label = wx.StaticText(p3, label='lastname')
        bsizer3.Add(lastname_label, 0, wx.ALIGN_CENTER | wx.ALL, 9)


        membership_label = wx.StaticText(p3, label='membership')
        bsizer3.Add(membership_label, 0, wx.ALIGN_CENTER | wx.ALL, 9)


        for i in range(5):
            self.name_cell = wx.TextCtrl(p3)
            #self.name_cell.GetValue(Memberregisterform.)
            bsizer3.Add(self.name_cell, 0, wx.ALIGN_CENTER | wx.ALL, 7)


            self.lastname_cell = wx.TextCtrl(p3)
            bsizer3.Add(self.lastname_cell, 0, wx.ALIGN_CENTER| wx.ALL, 7)


            self.membership_cell = wx.TextCtrl(p3)
            bsizer3.Add(self.membership_cell, 0, wx.ALIGN_CENTER| wx.ALL, 7)



        back_btn3 = wx.Button(p3, label=' back')
        back_btn3.Bind(wx.EVT_BUTTON, self.backButton3)
        bsizer3.Add(back_btn3, 0, wx.ALIGN_CENTER | wx.ALL, 10)


        p3.SetSizer(bsizer3)
        p3.Layout()
        p3.Centre()






    def backButton3(self, event):
        sub3 = LoginForm()
        sub3.Show()
        self.Hide()
        w = wx.App(False)
        w.MainLoop()








class LoginForm(wx.Frame):
    def __init__(self):
        super().__init__(None, title="Login", size=(300, 500))

        self.p5 = wx.Panel(self)
        self.p5.SetBackgroundColour('#FFF1CB')       #form

        self.bsizer5 = wx.BoxSizer(wx.VERTICAL)      #layout

        username_label = wx.StaticText(self.p5, label='username')
        self.bsizer5.Add(username_label, 0, wx.ALIGN_CENTER | wx.ALL, 9)



        self.username = wx.TextCtrl(self.p5, style=wx.EXPAND)
        self.bsizer5.Add(self.username, 0, wx.ALIGN_CENTER | wx.ALL, 7)


        password_label = wx.StaticText(self.p5, label='password')
        self.bsizer5.Add(password_label, 0, wx.ALIGN_CENTER | wx.ALL, 9)


        self.passw = wx.TextCtrl(self.p5, style=wx.EXPAND)
        self.bsizer5.Add(self.passw, 0, wx.ALIGN_CENTER | wx.ALL, 7)



        check_btn = wx.Button(self.p5, label=' login')
        check_btn.Bind(wx.EVT_BUTTON, self.checkType)
        self.bsizer5.Add(check_btn, 0, wx.ALIGN_CENTER | wx.ALL, 10)



        self.result = wx.TextCtrl(self.p5, style=wx.EXPAND)
        self.bsizer5.Add(self.result, 0, wx.ALIGN_CENTER | wx.ALL, 9)




        self.p5.SetSizer(self.bsizer5)
        self.p5.Layout()
        self.p5.Centre()




    
    def go_to_list(self, event):
        sub1 = ListForm()
        sub1.Show()
        self.Hide()
        w = wx.App()
        w.MainLoop()



    def go_to_list_of_members(self, event):
        sub2 = Memberregisterform()
        sub2.Show()
        self.Hide()
        w = wx.App()
        w.MainLoop()



    def go_to_books(self, event):
        sub3 = AddBooks()
        sub3.Show()
        self.Hide()
        w = wx.App()
        w.MainLoop()



    def go_to_Excell(self, event):
        Members.sendDatatoExcel()
        self.Show()
        self.Hide()
        w = wx.App()
        w.MainLoop()





    def checkType(self, event):
        username = self.username.GetValue()
        passw = self.passw.GetValue()
        if (username == 'admin') and (passw == '123'):
            self.result.SetLabel(' admin ')
            
            
            gotolists_btn = wx.Button(self.p5, label=' List')
            gotolists_btn.SetBackgroundColour('#B7A3E3')
            gotolists_btn.Bind(wx.EVT_BUTTON, self.go_to_list)
            self.bsizer5.Add(gotolists_btn, 0, wx.ALIGN_CENTER | wx.ALL, 10)



            addBook_btn = wx.Button(self.p5, label=' list of books')
            addBook_btn.SetBackgroundColour('#56DFCF')
            addBook_btn.Bind(wx.EVT_BUTTON, self.go_to_books)
            self.bsizer5.Add(addBook_btn, 0, wx.ALIGN_CENTER | wx.ALL, 10)



            


            excelInfo_btn = wx.Button(self.p5, label=' show in excel sheet')
            excelInfo_btn.SetBackgroundColour('#C4A484')
            excelInfo_btn.Bind(wx.EVT_BUTTON, self.go_to_Excell)
            self.bsizer5.Add(excelInfo_btn, 0, wx.ALIGN_CENTER | wx.ALL, 10)



                
            self.p5.SetSizer(self.bsizer5)
            self.p5.Layout()
            self.p5.Centre()






            

        else:
            self.result.SetLabel(' limit ')

            gotolistsMEMBERS_btn = wx.Button(self.p5, label=' register')
            gotolistsMEMBERS_btn.SetBackgroundColour('#F87B1B')
            gotolistsMEMBERS_btn.Bind(wx.EVT_BUTTON, self.go_to_list_of_members)
            self.bsizer5.Add(gotolistsMEMBERS_btn, 0, wx.ALIGN_CENTER | wx.ALIGN_CENTER_HORIZONTAL | wx.ALL, 10)
                
            self.p5.SetSizer(self.bsizer5)
            self.p5.Layout()
            self.p5.Centre()











if __name__ == "__main__":

    my_conn1 = Mydatabase()
    my_conn1.myExecute()
    #my_conn1.mySelect()



    my_book1 = Mybooks()
    my_book1.createTabelBook()


    m1 = Members()
    m1.createMembersTable()


    app = wx.App(False)
    frame = LoginForm()
    frame.Show()
    app.MainLoop()


    # print(colorama.Fore.LIGHTRED_EX)
    # # name_is = input(' name : ')
    # # lastname_is = input(' lastname : ')



    # print(' members table done')
    # print(colorama.Fore.RESET)



    # #m1.insertMembers(name_is, lastname_is, duritation_membership)
    # print(duritation_membership)



