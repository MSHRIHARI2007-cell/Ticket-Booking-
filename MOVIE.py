# Movie ticket counter
from cfonts import render
import openpyxl
from openpyxl import Workbook

#import style using the render function for title 
output = render("MOVIE TIME !", font="block")
print(output)

#import data from cinima_details
from Cinema_detatils import date
from Cinema_detatils import Movies
from Cinema_detatils import show_timings
from Cinema_detatils import Screen_No
from Cinema_detatils import Payment


# TICKET book
Ticket = int(input("Enter the no of persons for the show: "))

# to add the data use the empty
sold = []

# ticket,cinema,show timing,Movies Details
for i in range(Ticket):

        #Ticket
        print("\n---Ticket---")
        Seat_no = int(input("Enter the seats numbers: "))
        #SCREEN
        print("\n--- Screens ---")
        for j in Screen_No:
                print(j)

        Screen = int(input("Enter screen number: "))
        if Screen not in Screen_No:
                print("Invalid Screen No!")
                continue
        screen_movies = Movies
        #Show time
        print("\n---Show Time---")
        for j, t in enumerate(show_timings, start=1):
                print(j, t)
        #timing and checking
        c = int(input("Enter the show timing: "))

        if 1 <= c <= len(show_timings):
                Show_Timings = show_timings[c - 1]
        else:
                print("Invalid show timing!")
                continue
        #Movie 
        print("\n---Movies---")
        for j, m in enumerate(screen_movies, start=1):
                print(j, m)
        #choice
        Movie_choice = int(input("Enter the movie number: "))

        if 1 <= Movie_choice <= len(screen_movies):
                select = screen_movies[Movie_choice - 1]
        else:
                print("Invalid movie number!")
                continue
        cost = Payment[f"Screen {Screen}"]

        print(f"Go to Screen {Screen} and the Movie is {select} !!!!")

        #upload it
        sold.append([Seat_no, Screen, Show_Timings, select, cost])

# to check wheteher the ticket is sold or not
if len(sold) == 0:
        print("No tickets booked!")
        exit()

# create excel workbook for the cinema
wb = Workbook()
ws = wb.active

#title of the workbook
ws.title = "LETS GO TO MOVIE !!!"

# Total
total = 0

for n in sold:
    total += n[4]

ws.append(["Total Amount :", total])

#Append the data to the excel sheet which has been creted
ws.append(["Date : ", date])
ws.append(["Movie : ", select])
ws.append(["Screen : ", Screen])
ws.append(["Show Timing : ", Show_Timings])
ws.append(["Number of Tickets : ", len(sold)])
ws.append([])
ws.append(
        [
            "Ticket No.",
            "Seat No.",
            "Screen",
            "Movie",
            "Show Timing",
            "Price"
        ]
)

#ticket details
for i, n in enumerate(sold, start=1):
        ws.append(
                [
                   i, 
                   n[0], 
                   n[1],
                   n[3], 
                   n[2], 
                   n[4]
                ]
        )

#save it 
wb.save("cinema_out.xlsx")

#final ticket
for i, n in enumerate(sold, start=1):
        print("\nTicket No.: ", i)
        print("Seat No.: ", n[0])
        print("Screen : ", n[1])
        print("Show Timing : ", n[2])
        print("Movie : ", n[3])
        print("Price : Rs.", n[4])

print("\nExcel file created successfully!")
