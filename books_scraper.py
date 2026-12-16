from bs4 import BeautifulSoup
import requests, openpyxl

url = "https://books.toscrape.com/catalogue/page-%s.html"
base_url = "https://books.toscrape.com/catalogue/"

wb = openpyxl.Workbook()
sheet = wb.active
sheet.title = "Books"
sheet.append(["Name","Description","UPC","Product Type","Price (excl. tax)","Price (incl. tax)","Tax","Availability","Number of reviews"])

def scrapeBook(book_link):
  response=requests.get(book_link)
  response.encoding="utf-8"
  soup=BeautifulSoup(response.text,'html.parser')
  description=soup.find('div',id='product_description').find_next_sibling('p').text
  table=soup.find('table',class_='table-striped')
  values=[]
  for row in table.find_all('tr'):
    values.append(row.td.text)
  return [description]+values

for i in range(1,51):
  print(i,url % i)
  page_url=requests.get(url % i)
  soup=BeautifulSoup(page_url.text,'html.parser')
  books=soup.find_all('li',{'class':'col-xs-6 col-sm-4 col-md-3 col-lg-3'})
  for book in books:
    book_name=book.find('img').get('alt')
    book_url=book.find('a').get('href')
    details=scrapeBook(base_url+book_url)
    sheet.append([book_name]+details)
    print(book_name)
  print('Total Books:',len(books))
  break

wb.save("books.xlsx")
print("Saved books.xlsx")
