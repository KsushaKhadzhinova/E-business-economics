"""После сохранения в Word: автор и даты в свойствах файла."""
import datetime
import pathlib
import docx

path = next((pathlib.Path(__file__).resolve().parents[2] / "работы" / "Работа_09_Курсовая_Бизнес-план").glob("Курсовая_*.docx"))
d = docx.Document(path)
p = d.core_properties
p.author = p.last_modified_by = "К. А. Хаджинова"
p.created = p.modified = datetime.datetime.now(datetime.timezone.utc).replace(microsecond=0)
p.revision = 1
d.save(path)
print("свойства:", p.author, "/", p.last_modified_by)
