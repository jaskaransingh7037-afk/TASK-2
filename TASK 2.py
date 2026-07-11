import pandas as pd
import win32com.client

def speak(text, rate=0, volume=100, voice_index=0):
    """
    Speaks the given text using Windows SAPI.

    Parameters:
        text (str): Text to speak.
        rate (int): Speech speed (-10 to 10). Default = 0.
        volume (int): Volume (0 to 100). Default = 100.
        voice_index (int): Index of the installed voice.
    """
    speaker = win32com.client.Dispatch("SAPI.SpVoice")

    # Set speech rate and volume
    speaker.Rate = rate
    speaker.Volume = volume

    # Select voice (if available)
    voices = speaker.GetVoices()
    if 0 <= voice_index < voices.Count:
        speaker.Voice = voices.Item(voice_index)

    speaker.Speak(text)

text = """
Hello everyone! In this project, I created a simple **Stock Investment Tracker** using Python and Pandas. Let me explain how the code works step by step.

First, I import the **Pandas** library because it helps organize data into tables and allows me to save the results as a CSV file.

Next, I create two empty lists called **stocks** and **quantities**. These lists will store the stock names entered by the user and the quantity of each stock they want to purchase.

After that, I define two more lists. One contains the names of the available stocks, and the other contains their corresponding prices.

To connect each stock with its price, I use Python's `zip()` function along with `dict()`. This creates a dictionary where every stock name is linked to its price. I then display this dictionary so the user knows which stocks are available and their prices.

The program then asks the user to enter stock names. If the user types **"nil"**, the input process stops.

Before accepting a stock, the program checks whether it exists in the list of available stocks. If the stock name is invalid, an error message is displayed and the user is asked to enter another stock.

If the stock is valid, the program asks for the quantity and stores both the stock name and its quantity in their respective lists.

Once all the data has been entered, I create a **Pandas DataFrame** using the two lists. This organizes the data into rows and columns.

Next, I calculate the total value of each investment. I use the `map()` function to replace each stock name with its corresponding price from the dictionary. Then I multiply that price by the quantity purchased to get the investment value for each stock.

A new column called **PRICE** is created to store these calculated values.

To find the user's total investment, I simply add all the values in the PRICE column using the `sum()` function and display the result.

Finally, I save the DataFrame as a CSV file using the `to_csv()` function. Setting `index=False` ensures that the row numbers are not included in the saved file.

This project helped me practice several important Python concepts, including lists, dictionaries, loops, conditional statements, input validation, the `zip()` and `map()` functions, working with Pandas DataFrames, performing calculations, and exporting data to a CSV file.

Thank you for listening!

"""

speak(text, rate=-1)



stocks=[]
quantities=[]

stocks_avalaible=["TATA","TESLA","GOLD","RELIANCE","NEWGEN"]
stock_price=[150,300,220,500,400]

info=dict(zip(stocks_avalaible,stock_price))
print("HERE IS INFO ABOUT STOCKS AND PRICES")
print(info)

print("Enter nil during stocks filling to stop\n")
while True:
    stock=input("ENTER STOCKS:-")

    if(stock=="nil"):
        break

    if(stock not in stocks_avalaible):
        print("invalid")
        continue

    quantity=int(input("ENTER QUANTITY OF GIVEN STOKE:-"))
    
    stocks.append(stock)
    quantities.append(quantity)

df=pd.DataFrame({"STOCKS":stocks,
                 "QUANTITY":quantities})

df["PRICE"] = df["STOCKS"].map(info) * df["QUANTITY"]

print(f"TOTAL INVESTMENT IS {df['PRICE'].sum()}")

df.to_csv(r"C:\Users\J-ano\Downloads\INTERNSHIP\TASK-2nd\TASK-2",index=False)









