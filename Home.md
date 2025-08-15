Of course\! Here is a wiki page for the `ExcelDataProcessor` class in both English and Persian, tailored for users who want to process files, especially those from Iran's **Codal** system.

-----

## **ExcelDataProcessor Class Wiki (English)**

### Overview

The `ExcelDataProcessor` is a Python class designed to automate the process of extracting specific data points from multiple Excel files located in a directory. It is particularly useful for processing financial reports downloaded from systems like **Codal**, which often have inconsistent formats (including HTML-based Excel files) and use Persian (Jalali) calendar dates in their headers.

The main purpose of this class is to read all Excel files from a specified folder (e.g., `data`), extract a value from a specific cell (defined by row and column index) in each file, and compile the results into a single, clean, and chronologically sorted Pandas DataFrame.

### Prerequisites

Before using the class, ensure you have the required Python libraries installed. You can install them all with pip:

```bash
pip install pandas openpyxl xlrd lxml
```

### How to Use

#### Step 1: Prepare Your Directory

Create a folder named `data` (or any other name you prefer) in your project's root directory. Place all the Excel files you want to process—for example, your downloaded Codal reports—inside this folder.

#### Step 2: Initialize the Processor

Create an instance of the `ExcelDataProcessor` class, passing the name of your data directory to the constructor.

```python
# Create an instance of the processor
processor = ExcelDataProcessor(data_directory='data')
```

#### Step 3: Read the Excel Files

Call the `read_excel_files()` method. This method will iterate through your data directory, read each Excel file, and store its content. It automatically handles both standard `.xls`/`.xlsx` formats and HTML-based Excel files.

```python
# Read all Excel files from the directory
if processor.read_excel_files():
    print("Files read successfully!")
    # ... proceed to the next step
```

#### Step 4: Extract Cell Values

Use the `get_cell_values(row_idx, col_idx)` method to extract the data. You need to provide the **row index** and **column index** of the cell you are interested in. For example, to get the value from the 2nd row (index 1) and 14th column (index 13) of every file:

```python
# Get values from row index 1, column index 13 from all files
result_df = processor.get_cell_values(1, 13)
```

#### Step 5: View the Result

The method returns a Pandas DataFrame containing the extracted data, sorted by the Persian date found in the column headers. Files where a date could not be identified are placed at the end.

```python
# Print the final, sorted DataFrame
print(result_df)
```

### Output DataFrame Structure

The resulting DataFrame will have the following columns:

  * **Filename**: The name of the source Excel file.
  * **Value**: The numeric value extracted from the specified cell (converted to `float`).
  * **Date**: The formatted Persian (Jalali) date (e.g., `1401/12/29`) extracted from the column header. It will be "Unknown" if no date is found.
  * **Column\_Detail**: If the column header is a multi-level tuple (common in financial reports), this will contain the second part of the header. Otherwise, it will be "Unknown".

-----

## **راهنمای کلاس ExcelDataProcessor (فارسی)**

### معرفی کلی

کلاس `ExcelDataProcessor` یک ابزار پایتون است که برای خودکارسازی فرآیند استخراج داده از چندین فایل اکسل طراحی شده است. این کلاس به ویژه برای پردازش گزارش‌های مالی دریافت شده از **سامانه کدال** بسیار مناسب است، زیرا این گزارش‌ها اغلب فرمت‌های متفاوتی دارند (مانند فایل‌های اکسل مبتنی بر HTML) و از تاریخ‌های تقویم شمسی (جلالی) در هدر ستون‌ها استفاده می‌کنند.

هدف اصلی این کلاس، خواندن تمام فایل‌های اکسل از یک پوشه مشخص (مثلاً پوشه `data`)، استخراج یک مقدار مشخص از یک سلول (بر اساس شماره ردیف و ستون) در هر فایل، و گردآوری نتایج در یک دیتافریم (DataFrame) تمیز و مرتب شده بر اساس تاریخ است.

### پیش‌نیازها

قبل از استفاده از این کلاس، اطمینان حاصل کنید که کتابخانه‌های مورد نیاز پایتون نصب شده باشند. می‌توانید همه آن‌ها را با دستور `pip` نصب کنید:

```bash
pip install pandas openpyxl xlrd lxml
```

### نحوه استفاده

#### مرحله ۱: آماده‌سازی پوشه

یک پوشه به نام `data` (یا هر نام دلخواه دیگر) در ریشه پروژه خود ایجاد کنید. تمام فایل‌های اکسلی را که می‌خواهید پردازش شوند (مانند گزارش‌های دانلود شده از کدال) داخل این پوشه قرار دهید.

#### مرحله ۲: ساخت نمونه از کلاس

یک نمونه از کلاس `ExcelDataProcessor` بسازید و نام پوشه اطلاعات خود را به آن بدهید.

```python
# ساخت یک نمونه از کلاس پردازشگر
processor = ExcelDataProcessor(data_directory='data')
```

#### مرحله ۳: خواندن فایل‌های اکسل

متد `read_excel_files()` را فراخوانی کنید. این متد تمام فایل‌های موجود در پوشه شما را می‌خواند و محتوای آن‌ها را ذخیره می‌کند. این کلاس به طور خودکار هر دو فرمت استاندارد `.xls` / `.xlsx` و فایل‌های اکسل مبتنی بر HTML را مدیریت می‌کند.

```python
# خواندن تمام فایل‌های اکسل از پوشه
if processor.read_excel_files():
    print("فایل‌ها با موفقیت خوانده شدند!")
    # ... به مرحله بعد بروید
```

#### مرحله ۴: استخراج مقادیر سلول

از متد `get_cell_values(row_idx, col_idx)` برای استخراج داده‌ها استفاده کنید. شما باید **شماره ردیف (row index)** و **شماره ستون (column index)** سلول مورد نظر خود را مشخص کنید. برای مثال، برای دریافت مقدار از ردیف دوم (اندیس ۱) و ستون چهاردهم (اندیس ۱۳) از تمام فایل‌ها:

```python
# دریافت مقادیر از ردیف با اندیس 1 و ستون با اندیس 13 از تمام فایل‌ها
result_df = processor.get_cell_values(1, 13)
```

#### مرحله ۵: مشاهده نتیجه

این متد یک دیتافریم پانداز (Pandas DataFrame) برمی‌گرداند که شامل داده‌های استخراج شده و بر اساس تاریخ شمسی مرتب شده است. فایل‌هایی که تاریخ آن‌ها قابل تشخیص نبوده، در انتهای لیست قرار می‌گیرند.

```python
# چاپ دیتافریم نهایی و مرتب‌شده
print(result_df)
```

### ساختار دیتافریم خروجی

دیتافریم نهایی شامل ستون‌های زیر خواهد بود:

  * **Filename**: نام فایل اکسل منبع.
  * **Value**: مقدار عددی استخراج شده از سلول مورد نظر (که به نوع `float` تبدیل شده است).
  * **Date**: تاریخ شمسی فرمت‌بندی شده (مانند `1401/12/29`) که از هدر ستون استخراج شده است. اگر تاریخی پیدا نشود، مقدار آن "Unknown" خواهد بود.
  * **Column\_Detail**: اگر هدر ستون چندسطحی باشد (که در گزارش‌های مالی رایج است)، این ستون شامل بخش دوم هدر خواهد بود. در غیر این صورت، مقدار آن "Unknown" است.
