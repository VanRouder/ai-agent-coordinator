import win32com.client
import pythoncom
import re
import logging
from pathlib import Path
from typing import List, Dict, Optional
import chardet
import sys
import tkinter as tk
import langchain_gigachat
from tkinter import filedialog
from langchain_gigachat import GigaChat
from langchain_core.messages import HumanMessage, SystemMessage
from secret_data import token

# Настройка логирования
logging.basicConfig(
    filename='task_processor.log',
    level=logging.INFO,
    format='%(asctime)s - %(levelname)s - %(message)s',
    encoding='utf-8'
)

class GigaChatAnalyzer:
    """Класс для анализа текста с помощью GigaChat"""
    def __init__(self, token: str):
        self.model = GigaChat(
            credentials=token,
            auth_url="https://sm-auth-sd.prom-88-89-apps.ocp-geo.ocp.sigma.sbrf.ru/api/v2/oauth",
            verify_ssl_certs=False,
            scope='GIGACHAT_API_B2B',
            model='GigaChat-2',
            profanity_check=False
        )
    
    def analyze_text(self, text: str) -> Dict[str, str]:
        """Анализ текста и выделение ключевых моментов"""
        try:
            system_prompt = """Ты - ассистент-координатор для анализа текстов поручений. Твоя задача:
1. Определить точную дату встречи (укажи в формате ДД.ММ.ГГГГ).
2. Определить список ответственных лиц.
3. Найти в файле все поручения и перенести их оттуда в точности, добавить к ним личные инициативы и задачи с озвученным сроком выполнения:
   - Если указан дедлайн: добавить "(дедлайн: срок)"
   - Если дедлайн не указан: не добавлять ничего про дедлайн
4. Сформировать резюме (2-3 предложения).

Формат вывода:
Дата встречи: ДД.ММ.ГГГГ

Ответственные:
- ФИО:
  • Поручение с дедлайном (дедлайн: срок)
  • Поручение без дедлайна

Резюме: Ключевые тезисы встречи"""
            
            response = self.model([SystemMessage(content=system_prompt),
                                 HumanMessage(content=text)])
            
            return self._parse_gigachat_response(response.content)
        except Exception as e:
            logging.error(f"GigaChat analysis error: {str(e)}")
            return {
                "meeting_date": "дата не определена",
                "assignments": "Ошибка анализа",
                "summary": "Не удалось сформировать резюме из-за ошибки анализа"
            }
    
    def _parse_gigachat_response(self, response: str) -> Dict[str, str]:
        """Парсинг ответа от GigaChat"""
        result = {
            "meeting_date": "дата не определена",
            "assignments": "",
            "summary": ""
        }
        
        # Извлечение даты встречи
        date_match = re.search(r'Дата встречи:\s*(\d{2}\.\d{2}\.\d{4})', response)
        if date_match:
            result["meeting_date"] = date_match.group(1).strip()
        
        # Извлечение ответственных и поручений
        assignments_section = re.search(r'Ответственные:(.+?)(?:Резюме:|$)', response, re.DOTALL)
        if assignments_section:
            assignments_text = assignments_section.group(1).strip()
            formatted_assignments = []
            
            # Обработка каждого ответственного
            for block in re.split(r'(?=\n-\s*\w)', assignments_text):
                if not block.strip():
                    continue
                    
                # Извлечение имени ответственного
                name_match = re.match(r'-?\s*(.+?):', block)
                if name_match:
                    name = name_match.group(1).strip()
                    formatted_assignments.append(f"<strong>{name}:</strong><br>")
                    
                    # Извлечение всех поручений
                    tasks = re.findall(r'•\s*(.+?)(?:\(дедлайн:(.+?)\)|$)', block, re.DOTALL)
                    for task, deadline in tasks:
                        task = task.strip()
                        if deadline:  # Если есть дедлайн
                            formatted_assignments.append(
                                f"• {task} (<strong>дедлайн: {deadline.strip()}</strong>)<br>"
                            )
                        else:  # Если дедлайна нет
                            formatted_assignments.append(
                                f"• {task}<br>"
                            )
            
            result["assignments"] = "".join(formatted_assignments)
        
        # Извлечение резюме
        summary_match = re.search(r'Резюме:\s*(.+?)(?:$)', response, re.DOTALL)
        if summary_match:
            result["summary"] = summary_match.group(1).strip()
        
        return result

class OutlookSender:
    """Класс для работы с Outlook"""
    def __init__(self):
        self.initialized = False
    
    def initialize(self):
        try:
            pythoncom.CoInitialize()
            self.outlook = win32com.client.Dispatch("Outlook.Application")
            self.initialized = True
            return True
        except Exception as e:
            logging.error(f"Outlook init error: {str(e)}")
            return False

    def send_combined_email(self, to_emails: List[str], subject: str, body: str) -> bool:
        """Отправка одного письма всем получателям с HTML-форматированием"""
        if not self.initialized and not self.initialize():
            return False
            
        try:
            mail = self.outlook.CreateItem(0)
            mail.To = "; ".join(to_emails)
            mail.Subject = subject
            mail.HTMLBody = body
            mail.Display(True)
            print(f"Письмо для {len(to_emails)} получателей открыто в Outlook.")
            return True
        except Exception as e:
            logging.error(f"Send email error: {str(e)}")
            return False

class TaskProcessor:
    def __init__(self, gigachat_token: Optional[str] = None):
        self.email_db = {
            
            "Иван Иванов": "pochta@pochta.ru"  
        }
        self.outlook_sender = OutlookSender()
        self.gigachat_analyzer = GigaChatAnalyzer(gigachat_token) if gigachat_token else None

    def load_file(self, file_path: str) -> str:
        try:
            path = Path(file_path)
            if not path.exists():
                raise FileNotFoundError(f"Файл {file_path} не найден")
            
            with open(path, 'rb') as f:
                encoding = chardet.detect(f.read(10000))['encoding']
            
            return path.read_text(encoding=encoding or 'cp1251', errors='replace')
        except Exception as e:
            logging.error(f"File load error: {str(e)}")
            raise

    def get_all_emails(self) -> List[str]:
        """Получаем список всех email из справочника"""
        return list(self.email_db.values())

    def _get_meeting_date(self, analysis: Dict[str, str], text: str) -> str:
        """Получаем дату встречи из анализа или текста"""
        meeting_date = analysis.get('meeting_date', 'дата не определена')
        if meeting_date.lower() in ['дата не определена', 'нет информации']:
            date_matches = re.findall(r'\b\d{2}\.\d{2}\.\d{4}\b', text)
            if date_matches:
                meeting_date = date_matches[0]
        return meeting_date if meeting_date not in ['дата не определена', 'нет информации'] else 'дата не указана'

    def generate_combined_email_content(self, task_text: str, 
                                     analysis: Optional[Dict[str, str]] = None) -> str:
        """Генерация письма на основе анализа GigaChat"""
        if not analysis:
            return """<html>
<body>
<p>Уважаемые коллеги!</p>
<p>Произошла ошибка при анализе поручений.</p>
</body>
</html>"""
        
        meeting_date = self._get_meeting_date(analysis, task_text)
        
        return f"""<html>
<body>
<p>Уважаемые коллеги!</p>

<p>По итогам встречи, от {meeting_date}, были зафиксированы следующие поручения:</p>

<h3>Ответственные и поручения:</h3>
{analysis['assignments']}

<h3>Резюме встречи:</h3>
<p>{analysis['summary']}</p>

<p><i>С уважением,</i><br>
<strong>AI-Агент-Координатор по формированию поручений</strong></p>
</body>
</html>"""

    def select_file(self) -> Optional[str]:
        """Открывает диалоговое окно выбора файла"""
        root = tk.Tk()
        root.withdraw()  # Скрываем основное окно
        
        file_path = filedialog.askopenfilename(
            title="Выберите файл с поручениями",
            filetypes=(("Текстовые файлы", "*.txt"), ("Все файлы", "*.*"))
        )
        
        return file_path if file_path else None

    def process_tasks(self, file_path: Optional[str] = None):
        try:
            if not file_path:
                print("\nВыберите файл с поручениями...")
                file_path = self.select_file()
                if not file_path:
                    print("Файл не выбран. Операция отменена.")
                    return
            
            print(f"\n=== Обработка файла: {file_path} ===")
            text = self.load_file(file_path)
            print("Содержимое файла:\n---\n" + text[:5000] + "\n---")
            
            # Анализ текста с помощью GigaChat
            analysis = None
            if self.gigachat_analyzer:
                print("\nАнализ текста с помощью GigaChat...")
                analysis = self.gigachat_analyzer.analyze_text(text)
                print("\nРезультаты анализа:")
                print(f"Дата встречи: {analysis['meeting_date']}")
                print("Ответственные и поручения:")
                print(analysis['assignments'].replace('<br>', '\n'))
                print("\nРезюме:")
                print(analysis['summary'])
            
            emails = self.get_all_emails()
            if not emails:
                print("\nВ справочнике нет email адресов для отправки")
                return
            
            print("\nПодготовка письма для всех сотрудников из справочника:")
            for email in emails:
                print(f"- {email}")
            
            meeting_date = self._get_meeting_date(analysis or {}, text)
            subject = f"Итоги встречи от {meeting_date}"
            body = self.generate_combined_email_content(text, analysis)
            
            if self.outlook_sender.send_combined_email(emails, subject, body):
                print("\n? Письмо с поручениями подготовлено в Outlook")
            else:
                print("\n? Ошибка при создании письма")
            
        except Exception as e:
            logging.critical(f"Processing error: {str(e)}")
            print(f"\n? Ошибка: {str(e)}")
        finally:
            input("\nНажмите Enter для выхода...")

if __name__ == "__main__":
    print("=== AI-Агент-Координатор по формированию поручений ===")

    gigachat_token = token
    
    processor = TaskProcessor(gigachat_token)
    
    # Если есть аргумент командной строки - используем его как путь к файлу
    if len(sys.argv) > 1:
        input_file = sys.argv[1]
        if Path(input_file).exists():
            processor.process_tasks(input_file)
        else:
            print(f"\nУказанный файл '{input_file}' не найден!")
            processor.process_tasks()
    else:
        processor.process_tasks()