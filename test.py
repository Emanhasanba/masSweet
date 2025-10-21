from bs4 import BeautifulSoup
import pandas as pd

# قراءة الصفحة
with open("index.html", "r", encoding="utf-8") as f:
    soup = BeautifulSoup(f, "html.parser")

# -----------------------------
# 🔹 1. المنتجات
# -----------------------------
products = soup.find_all("div", class_="product")
product_data = []
for prod in products:
    name = prod.find("h2", class_="product-title").text.strip()
    desc = prod.find("p").text.strip()
    old_price = prod.select_one(".product-price span:nth-of-type(2)").text.strip()
    new_price = prod.select_one(".product-price > span").text.strip()
    views = prod.select_one(".product-info span").text.strip()
    stars = len(prod.select(".reviews .fa-star"))
    product_data.append([name, desc, old_price, new_price, views, stars])

# إنشاء DataFrame للمنتجات باستخدام pandas
df_products = pd.DataFrame(product_data, columns=["اسم المنتج", "الوصف", "السعر القديم", "السعر الجديد", "عدد المشاهدات", "عدد النجوم"])

# حفظ البيانات في ملف Excel بدون استخدام encoding
df_products.to_excel("products.xlsx", index=False)

# -----------------------------
# 🔹 2. آراء العملاء
# -----------------------------
testimonials = soup.find_all("div", class_="testimonial")
testimonial_data = []
for t in testimonials:
    name = t.find("h3").text.strip()
    job = t.find("p", class_="title-testimonial").text.strip()
    stars = len(t.select(".stars .fa-solid.fa-star"))
    review = t.find("p", class_="reviewws").text.strip()
    testimonial_data.append([name, job, stars, review])

# إنشاء DataFrame لآراء العملاء باستخدام pandas
df_testimonials = pd.DataFrame(testimonial_data, columns=["الاسم", "الوظيفة", "عدد النجوم", "الرأي"])

# حفظ البيانات في ملف Excel
df_testimonials.to_excel("testimonials.xlsx", index=False)

# -----------------------------
# 🔹 3. فريق العمل
# -----------------------------
team_boxes = soup.find_all("div", class_="team-box")
team_data = []
for member in team_boxes:
    name = member.find("h3").text.strip()
    role = member.find("p").text.strip()
    team_data.append([name, role])

# إنشاء DataFrame لفريق العمل باستخدام pandas
df_team = pd.DataFrame(team_data, columns=["الاسم", "الوظيفة"])

# حفظ البيانات في ملف Excel
df_team.to_excel("team.xlsx", index=False)

print("✅ تم حفظ البيانات في ملفات Excel: المنتجات، الآراء، والفريق.")
