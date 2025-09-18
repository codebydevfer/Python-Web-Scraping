#Web Scraping Crypto Prices
#select the currency *
#format the outputs *
#add a quit option to quit the loop *
#ask user to input how many crypto they have to calculate total value *
#more crypto coins (20 most famous) *

import requests
import time
from openpyxl import Workbook


def coin_price(symbol, convert):

    #API to get latest prices in real time
    url = 'https://pro-api.coinmarketcap.com/v1/cryptocurrency/quotes/latest'

    #API Key (to have access to the website API data) - get your own key from the website
    
    api_key = ''

    #symbol = crypto coin, convert = getting the price in determined currency
    parameters = {"symbol": symbol,
                "convert": convert}

    #to get the server response in json format (which is the standard for API's) (if the wrong key is placed here, the server rejects my access request and outputs an error)
    headers = {"Accepts": "application/json", 'X-CMC_PRO_API_KEY': api_key}

    response = requests.get(url, headers=headers, params=parameters)

    #status code 200 means that the request to access the API was successful, so the code runs and gives the live price of currency
    if response.status_code == 200:
        #the response will be in json format, so we have to convert it to python
        data = response.json()
        #if the status code is 200 (approved), try:
        try:
            #data = where the main data is stored
            #symbol = gets the data for the specific symbol that the used inputs
            #quote = quote field, contain the different prices for different currencies/crypto
            #convert = what currency will the crypto be converted to (depends on the user input)
            #price = returns the actual price at the moment
            price = data["data"][symbol]["quote"][convert]["price"]
            return price
        except KeyError as e:
            print(e)
            return None
    #if status code != 200, will return this error
    else:
        print(f"Error. Output number: {response.status_code}")
        return None
    
#setting up excel file to add values later inside the loop
#headers = will be in the first row and different columns of the excel sheet
headers = ["Coin", "Currency", "Unit Price", "Amount", "Total Price"]
#name of the file
file = 'CryptoCur.xlsx'
#loading
wb = Workbook()
page = wb.active
#excel page title
page.title = 'Crypto Cur Prices'
#adding the headers to to excel file
page.append(headers)

while True:
        #lists with crypto currencies names and acronyms
        crypto_name = ["Bitcoin", "Ethereum", "XRP", "Tether", "Solana", "BNB", "Dogecoin", "Cardano", "USDC", "TRON", "Avalanche", "Toncoin", "Shiba Inu", "Polkadot", "Chainlink", "Stellar", "Bitcoin Cash", "Hedera", "Sui", "Uniswap"]
        coin_list = ["BTC", "ETH", "XRP", "USDT", "SOL", "BNB", "DOGE", "ADA", "USDC", "TRX", "AVAX", "TON", "SHIB", "DOT", "LINK", "XLM", "BCH", "HBAR", "SUI", "UNI"] 
        
        #loop to print both lists beside each other
        for i in range(len(coin_list)):
            print(f"{coin_list[i]} = \t {crypto_name[i]}")

        user_coin = input("(To quit, type 'x')\nPlease, select a coin from the list above(Short form): ")
        #removing blank spaces before, after and in between the user input (also making it uppercase)
        validated_coin_choice = user_coin.replace(" ","").upper().strip()

        #if user type letter x, the program stop
        if validated_coin_choice == "X":
             print("Leaving the program...")
             break

        #lists with currencies names and acronyms
        currency_name = ["US Dollar", "Euro", "Japanese Yen", "Pound Sterling", "Australian Dollar", "Canadian Dollar", "Swiss Franc", "Chinese Renminbi", "Hong Kong Dollar", "New Zealand Dollar"]
        currency_list = ["USD", "EUR", "JPY", "GBP", "AUD", "CAD", "CHF", "CNH", "HKD", "NZD"]     

        #loop to print both lists beside each other
        for j in range(len(currency_list)):
            print(f"{currency_list[j]} = \t {currency_name[j]}")

        user_currency = input("Please, select a currency from the list above(Short form): ")
        #removing blank spaces before, after and in between the user input (also making it uppercase)
        validated_cur_choice = user_currency.replace(" ","").upper().strip()
        
        #if user type letter x, the program stop
        if validated_cur_choice == "X":
             print("Leaving the program...")
             break
        
        #after imputing both currencies and crypto cur, user is asked if he want to check the price according to his balance amount
        #if user input no, skip this process and runs the next if statement
        skip = input("Do you want to check your balance? [yes/no]: ").replace(" ","").lower().strip()
        if skip == 'no':

            #if user type yes, will run the if statement and save the values into the excel file, otherwise, will just skip this step
            print_excel = input("Do you want to save these values into an excel sheet? [yes/no]: ").replace(" ","").lower().strip()
            if print_excel == 'yes':
                value = coin_price(validated_coin_choice, validated_cur_choice)
                if value is not None:
                    #values according to the headers variable 
                    data = [[validated_coin_choice, validated_cur_choice, value, 1, value]]
                    for k in data:
                        page.append(k)
                    wb.save(filename = file)
                else:
                    print("Error. Try again.")
            else:
                print(f"Crypto currency: {validated_coin_choice}. Converted to {validated_cur_choice} = ", end="")
                print(f"${value:.2f}")

            #if the user input is found in the lists run this statement, if not, run the else statement printing an error
            if validated_coin_choice in coin_list and validated_cur_choice in currency_list: #this checks only the values that are in the coin_list will be passed to the function
                print("Searching for price in the selected currency!")
                time.sleep(2)

                print(f"Crypto currency: {validated_coin_choice}. Converted to {validated_cur_choice} = ", end="")
                value = coin_price(validated_coin_choice, validated_cur_choice) #when calling this function, the values inside the coin_list go to the function
                print(f"${value:.2f}")
                
            else:
                print(f"Error. Verify if you entered the right value and try again. Your inputs are: {validated_coin_choice}, {validated_cur_choice}")
                time.sleep(1.5)
            
        else:
            #after imputing both currencies and crypto cur, user is asked if he want to check the price according to his balance amount
            #if user type yes, run the next statement
            try:
                user_balance = float(input("Enter the amount of coins you have of the one you chose: "))
            #if input is not a float value, run a ValueError
            except ValueError as e:
                print(f"Invalid balance value: Error {e}")
                continue
            
            #repeats the steps from the code blocks above
            if validated_coin_choice in coin_list and validated_cur_choice in currency_list:
                print("Searching for price in the selected currency!")
                time.sleep(2)

                value = coin_price(validated_coin_choice, validated_cur_choice)

                total_bal = value * user_balance
                print(f"Your total balance ({user_balance}) of {validated_coin_choice} in {validated_cur_choice} is equal to ${total_bal:.2f}")
            else:
                print(f"Error. Verify if you entered the right value and try again. Your inputs are: {validated_coin_choice}, {validated_cur_choice}")
                time.sleep(1.5)

            print_excel = input("Do you want to save these values into an excel sheet? [yes/no]: ").replace(" ","").lower().strip()
            #if user type yes, will run the if statement and save the values into the excel file, otherwise, will just skip this step + will also save the balance amount and total price
            if print_excel == 'yes':
                value = coin_price(validated_coin_choice, validated_cur_choice)
                if value is not None:
                    data = [[validated_coin_choice, validated_cur_choice, value, user_balance, value*user_balance]]
                    for k in data:
                        page.append(k)
                    wb.save(filename = file)
                else:
                    print("Error. Try again.")
            else:
                print(f"Crypto currency: {validated_coin_choice}. Converted to {validated_cur_choice} = ", end="")
                print(f"${value:.2f}")

#This code will always create a new excel file every time user ends the loop and runs it again. If we want to always load the same excel file, we can use the load workbook func