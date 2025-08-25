import windowGui
from datetime import date


def main():
    print("Start Window!")
    # Returns the current local date
    today = date.today()
    print("Today date is: ", today)

if __name__=="__main__":  
        main()
        wGui = windowGui.WindowGui()