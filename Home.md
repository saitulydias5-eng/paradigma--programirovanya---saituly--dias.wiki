Welcome to the paradigma--programirovanya---saituly--dias wiki!
from pathlib import Path
from docx import Document
from docx.shared import Inches
import shutil

repo = Path("/mnt/data/Laboratornaya_rabota_1_Paradigmy_Variant_10")
report = repo / "Laboratornaya_rabota_1_Variant_10.docx"

# Shorten control-question answers in the existing report.
doc = Document(str(report))
paras = doc.paragraphs
start = next(i for i,p in enumerate(paras) if p.text.strip() == "9. Ответы на контрольные вопросы")
end = next(i for i,p in enumerate(paras) if p.text.strip() == "10. Вывод")

short_answers = [
("1. Что называется парадигмой программирования?", "Стиль организации программы."),
("2. Где в императивной программе изменяется состояние?", "В переменной total и списках."),
("3. В чём заключается процедурная декомпозиция?", "В разделении программы на функции."),
("4. Что является объектом в ООП-реализации?", "Объект NumberCollection."),
("5. В чём проявляется инкапсуляция?", "Данные и методы объединены в классе."),
("6. Чем filter() отличается от map()?", "filter() отбирает, map() преобразует."),
("7. Почему генераторное выражение относится к функциональному стилю?", "Оно выполняет преобразование без явного цикла."),
("8. Что называется побочным эффектом?", "Изменение внешнего состояния программы."),
("9. Какую роль выполняет обработчик события?", "Запускает действие при событии."),
("10. Можно ли сочетать несколько парадигм в одной программе?", "Да, можно."),
("11. Какой вариант проще тестировать и почему?", "Процедурный, функции легко проверять отдельно."),
("12. Какую парадигму вы выбрали бы для обработки коллекций?", "Функциональную, она компактна.")
]

# Remove old answers.
for p in paras[start+1:end]:
    p._element.getparent().remove(p._element)

# Insert short answers before conclusion.
target = next(p for p in doc.paragraphs if p.text.strip() == "10. Вывод")
from docx.oxml import OxmlElement
from docx.text.paragraph import Paragraph

for q, a in reversed(short_answers):
    p1 = OxmlElement("w:p")
    target._p.addprevious(p1)
    Paragraph(p1, target._parent).add_run(q)
    p2 = OxmlElement("w:p")
    target._p.addprevious(p2)
    Paragraph(p2, target._parent).add_run(a)

doc.save(report)

# Ensure the ZIP contains only the final submission files (including screenshots).
zip_path = shutil.make_archive(str(repo), "zip", root_dir=repo)
print(f"ГОТОВО.\nZIP для GitHub: {zip_path}\nWord-отчёт: {report}")
