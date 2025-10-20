
import pandas as pd
import plotly.express as px
from pptx import Presentation
from pptx.util import Inches

# ------------------------------
# Загружаем датасет
# ------------------------------
df = pd.read_csv("data_science_salaries_2023.csv")

# Обработка данных
df['salary_in_usd'] = df['salary_in_usd'].fillna(df['salary_in_usd'].median())
df = df.dropna(subset=['job_title','experience_level','employment_type'])

# ------------------------------
# 1. Топ-10 должностей по медианной зарплате
# ------------------------------
top_jobs = df.groupby('job_title')['salary_in_usd'].median().sort_values(ascending=False).head(10)
fig_jobs = px.bar(top_jobs[::-1], x=top_jobs.values[::-1], y=top_jobs.index[::-1], orientation='h',
             labels={'x':'Медианная зарплата, $', 'y':'Должность'}, color=top_jobs.values[::-1], color_continuous_scale='Blues')
fig_jobs.write_image("top_jobs.png")

# ------------------------------
# 2. Влияние опыта
# ------------------------------
fig_exp = px.box(df, x='experience_level', y='salary_in_usd', color='experience_level',
             labels={'experience_level':'Уровень опыта','salary_in_usd':'Зарплата в USD'})
fig_exp.write_image("experience_level.png")

# ------------------------------
# 3. Влияние удаленной работы
# ------------------------------
fig_remote = px.box(df, x='remote_ratio', y='salary_in_usd', color='remote_ratio',
             labels={'remote_ratio':'Удаленная работа','salary_in_usd':'Зарплата в USD'})
fig_remote.write_image("remote_ratio.png")

# ------------------------------
# 4. Влияние размера компании
# ------------------------------
fig_size = px.box(df, x='company_size', y='salary_in_usd', color='company_size',
             labels={'company_size':'Размер компании','salary_in_usd':'Зарплата в USD'})
fig_size.write_image("company_size.png")

# ------------------------------
# 5. Топ стран по количеству вакансий
# ------------------------------
top_countries_vac = df['employee_residence'].value_counts().head(10)
fig_countries_vac = px.bar(top_countries_vac[::-1], x=top_countries_vac.values[::-1], y=top_countries_vac.index[::-1], orientation='h',
             labels={'x':'Количество вакансий','y':'Страна'}, color=top_countries_vac.values[::-1], color_continuous_scale='Greens')
fig_countries_vac.write_image("top_countries_vac.png")

# ------------------------------
# 6. Топ стран по средней зарплате
# ------------------------------
top_countries_salary = df.groupby('employee_residence')['salary_in_usd'].mean().sort_values(ascending=False).head(10)
fig_countries_salary = px.bar(top_countries_salary[::-1], x=top_countries_salary.values[::-1], y=top_countries_salary.index[::-1], orientation='h',
             labels={'x':'Средняя зарплата, $','y':'Страна'}, color=top_countries_salary.values[::-1], color_continuous_scale='Oranges')
fig_countries_salary.write_image("top_countries_salary.png")

# ------------------------------
# 7. Портрет самого успешного сотрудника
# ------------------------------
best_employee = df.loc[df['salary_in_usd'].idxmax()]

# ------------------------------
# 8. Рост медианных зарплат 2020-2023
# ------------------------------
salary_by_year = df.groupby(['work_year','job_title'])['salary_in_usd'].median().unstack()
salary_growth = salary_by_year.loc[2023] - salary_by_year.loc[2020]
top_growth = salary_growth.sort_values(ascending=False).head(10)
fig_growth = px.bar(top_growth[::-1], x=top_growth.values[::-1], y=top_growth.index[::-1], orientation='h',
             labels={'x':'Рост медианной зарплаты, $','y':'Должность'}, color=top_growth.values[::-1], color_continuous_scale='Purples')
fig_growth.write_image("growth.png")

# ------------------------------
# Создание презентации PowerPoint
# ------------------------------
prs = Presentation()
slide_layout = prs.slide_layouts[5]

# Титульный слайд
slide = prs.slides.add_slide(prs.slide_layouts[0])
slide.shapes.title.text = "Анализ зарплат специалистов Data Science (2023)"
slide.placeholders[1].text = "Автор: Аристова Екатерина\nEmail: goldenrouze@mail.ru"


# Топ-10 должностей
slide = prs.slides.add_slide(slide_layout)
slide.shapes.add_textbox(Inches(0.5), Inches(0.2), Inches(9), Inches(0.5)).text = "Топ-10 должностей по медианной зарплате"
slide.shapes.add_picture("top_jobs.png", Inches(1), Inches(1), width=Inches(8), height=Inches(4.5))

# Влияние опыта
slide = prs.slides.add_slide(slide_layout)
slide.shapes.add_textbox(Inches(0.5), Inches(0.2), Inches(9), Inches(0.5)).text = "Влияние уровня опыта на зарплату"
slide.shapes.add_picture("experience_level.png", Inches(1), Inches(1), width=Inches(8), height=Inches(4.5))

# Влияние удаленной работы
slide = prs.slides.add_slide(slide_layout)
slide.shapes.add_textbox(Inches(0.5), Inches(0.2), Inches(9), Inches(0.5)).text = "Влияние удаленной работы"
slide.shapes.add_picture("remote_ratio.png", Inches(1), Inches(1), width=Inches(8), height=Inches(4.5))

# Влияние размера компании
slide = prs.slides.add_slide(slide_layout)
slide.shapes.add_textbox(Inches(0.5), Inches(0.2), Inches(9), Inches(0.5)).text = "Влияние размера компании"
slide.shapes.add_picture("company_size.png", Inches(1), Inches(1), width=Inches(8), height=Inches(4.5))

# Топ стран по количеству вакансий
slide = prs.slides.add_slide(slide_layout)
slide.shapes.add_textbox(Inches(0.5), Inches(0.2), Inches(9), Inches(0.5)).text = "Топ стран по количеству вакансий"
slide.shapes.add_picture("top_countries_vac.png", Inches(1), Inches(1), width=Inches(8), height=Inches(4.5))

# Топ стран по средней зарплате
slide = prs.slides.add_slide(slide_layout)
slide.shapes.add_textbox(Inches(0.5), Inches(0.2), Inches(9), Inches(0.5)).text = "Топ стран по средней зарплате"
slide.shapes.add_picture("top_countries_salary.png", Inches(1), Inches(1), width=Inches(8), height=Inches(4.5))

# Портрет самого успешного сотрудника
slide = prs.slides.add_slide(slide_layout)
slide.shapes.add_textbox(Inches(0.5), Inches(0.2), Inches(9), Inches(0.5)).text = "Портрет самого успешного сотрудника"
txBox = slide.shapes.add_textbox(Inches(1), Inches(1), Inches(8), Inches(4))
tf = txBox.text_frame
tf.text = f"Должность: {best_employee['job_title']}\n"           f"Зарплата: ${best_employee['salary_in_usd']}\n"           f"Страна проживания: {best_employee['employee_residence']}\n"           f"Удаленная работа: {best_employee['remote_ratio']}\n"           f"Размер компании: {best_employee['company_size']}\n"           f"Опыт: {best_employee['experience_level']}"

# Рост зарплат 2020-2023
slide = prs.slides.add_slide(slide_layout)
slide.shapes.add_textbox(Inches(0.5), Inches(0.2), Inches(9), Inches(0.5)).text = "Рост медианных зарплат с 2020 по 2023"
slide.shapes.add_picture("growth.png", Inches(1), Inches(1), width=Inches(8), height=Inches(4.5))

# Сохраняем презентацию
prs.save("DS_Salaries_Analysis_Plotly.pptx")
print("Презентация DS_Salaries_Analysis_Plotly.pptx успешно создана!")
