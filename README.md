# Classic Cars Web Scraper

This project is a Python script that scrapes data for classic cars from `classiccars.com`. It provides a command-line interface to retrieve, visualize, and save the scraped data.

## Features

*   **Retrieve Data:** Scrapes and displays the title and price of classic cars from the website.
*   **Create Graph:** Generates a horizontal bar chart to visualize the prices of the scraped cars.
*   **Display Matrix:** Shows the car titles and their corresponding prices in a matrix format.
*   **Save to Excel:** Exports the scraped data (car titles and prices) to an Excel file named `Excel.xlsx`.

## Requirements

The script requires the following Python libraries:

*   `requests`
*   `beautifulsoup4`
*   `matplotlib`
*   `numpy`
*   `xlsxwriter`

You can install these dependencies using pip:

```bash
pip install requests beautifulsoup4 matplotlib numpy xlsxwriter
```

## How to Run

1.  Make sure you have Python and the required libraries installed.
2.  Run the script from your terminal:

    ```bash
    python "Web Scraper.py"
    ```

3.  You will be prompted with a menu. Enter the letter corresponding to the option you want to choose.
