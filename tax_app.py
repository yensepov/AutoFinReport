import streamlit as st
import pandas as pd
from openai import OpenAI
import io
import json
import zipfile
import pdfplumber
from openpyxl import load_workbook
import logging
from datetime import datetime
import warnings
import re
from typing import Dict, List, Tuple

warnings.filterwarnings('ignore')

# --- ЛОГИРОВАНИЕ ---
logging.basicConfig(
    level=logging.INFO,
    format='%(asctime)s - %(name)s - %(levelname)s - %(message)s'
)
logger = logging.getLogger(__name__)


# --- ДОПОЛНИТЕЛЬНЫЕ ФУНКЦИИ ДЛЯ ОТЛАДКИ ---
def debug_ai_response(response_content: str, batch_num: int) -> bool:
    """Функция для отладки ответов AI"""
    logger.info(f"=== Ответ AI Батч {batch_num} ===")
    logger.info(f"Длина ответа: {len(response_content)} символов")
    logger.info(f"Первые 300 символов: {response_content[:300]}")
    logger.info(f"Последние 300 символов: {response_content[-300:]}")

    # Проверяем баланс скобок
    open_braces = response_content.count('{')
    close_braces = response_content.count('}')
    open_brackets = response_content.count('[')
    close_brackets = response_content.count(']')

    logger.info(f"Баланс фигурных скобок: {{={open_braces}, }}={close_braces}")
    logger.info(f"Баланс квадратных скобок: [={open_brackets}, ]={close_brackets}")

    # Проверяем структуру JSON
    if 'results' in response_content:
        logger.info("Найден ключ 'results' в ответе")

    return open_braces == close_braces and open_brackets == close_brackets


def repair_json_response(json_str: str) -> str:
    """Ремонт неполного JSON ответа от AI"""
    if not json_str:
        return json_str

    result = json_str.strip()

    # 1. Убираем возможные markdown блоки
    if result.startswith('```json'):
        result = result[7:]
    if result.startswith('```'):
        result = result[3:]
    if result.endswith('```'):
        result = result[:-3]

    # 2. Находим начало и конец JSON структуры
    first_brace = result.find('{')
    if first_brace == -1:
        return result

    # 3. Ищем закрывающие скобки с конца
    last_brace = result.rfind('}')
    last_bracket = result.rfind(']')

    # Если есть незакрытые структуры
    if last_brace == -1 or last_bracket == -1:
        # Проверяем, начинается ли с "results": [
        results_match = re.search(r'"results"\s*:\s*\[', result)
        if results_match:
            start_idx = results_match.start()
            # Ищем все объекты внутри массива
            objects = []
            pattern = r'\{\s*"temp_id"\s*:\s*\d+[^}]*\}'
            matches = re.finditer(pattern, result[start_idx:], re.DOTALL)

            for match in matches:
                obj_str = match.group(0)
                # Проверяем, что объект имеет все необходимые поля
                if '"temp_id"' in obj_str and '"Category_DDS"' in obj_str:
                    # Завершаем объект если нужно
                    if not obj_str.strip().endswith('}'):
                        obj_str = obj_str.rstrip() + '}'
                    objects.append(obj_str)

            if objects:
                # Собираем полный JSON
                repaired = '{"results": [' + ', '.join(objects) + ']}'
                return repaired

    # 4. Простая проверка баланса скобок
    open_braces = result.count('{')
    close_braces = result.count('}')
    open_brackets = result.count('[')
    close_brackets = result.count(']')

    # Добавляем недостающие закрывающие скобки
    if open_braces > close_braces:
        result += '}' * (open_braces - close_braces)

    if open_brackets > close_brackets:
        result += ']' * (open_brackets - close_brackets)

    # 5. Если все еще проблемы, ищем последний валидный объект
    if '[' in result and ']' not in result:
        # Находим последний завершенный объект
        last_complete_obj = result.rfind('},')
        if last_complete_obj != -1:
            # Отрезаем все после последнего завершенного объекта
            result = result[:last_complete_obj + 1] + ']]}'
        else:
            # Добавляем закрывающие скобки в конце
            result = result.rstrip()
            if result.endswith(','):
                result = result[:-1]
            result += ']}'

    return result


def parse_ai_response_with_repair(response_content: str, batch_num: int):
    """Парсинг ответа AI с автоматическим ремонтом JSON"""
    original_content = response_content

    # Метод 1: Пытаемся распарсить как есть
    try:
        data = json.loads(response_content)
        logger.info(f"Батч {batch_num}: JSON успешно распарсен без ремонта")
        return data
    except json.JSONDecodeError as e:
        logger.warning(f"Батч {batch_num}: JSONDecodeError: {e}")

    # Метод 2: Ремонтируем и пробуем снова
    try:
        repaired = repair_json_response(response_content)
        if repaired != original_content:
            logger.info(f"Батч {batch_num}: JSON отремонтирован (длина: {len(original_content)} -> {len(repaired)})")

        data = json.loads(repaired)
        logger.info(f"Батч {batch_num}: Отремонтированный JSON успешно распарсен")
        return data
    except json.JSONDecodeError as e:
        logger.warning(f"Батч {batch_num}: Не удалось распарсить даже после ремонта: {e}")

    # Метод 3: Извлекаем объекты напрямую с помощью regex
    try:
        # Ищем все объекты с temp_id
        pattern = r'\{\s*"temp_id"\s*:\s*(\d+)[^}]*"Category_DDS"[^}]*"Category_OPiU"[^}]*"AI_Comment"[^}]*\}'
        matches = re.findall(pattern, response_content, re.DOTALL)

        if matches:
            # Находим полные объекты
            objects = []
            obj_pattern = r'\{\s*"temp_id"\s*:\s*\d+.*?\}'
            obj_matches = re.finditer(obj_pattern, response_content, re.DOTALL)

            for match in obj_matches:
                obj_str = match.group(0)
                # Убедимся, что объект завершен
                if obj_str.count('{') == obj_str.count('}'):
                    try:
                        obj = json.loads(obj_str)
                        objects.append(obj)
                    except:
                        continue

            if objects:
                logger.info(f"Батч {batch_num}: Извлечено {len(objects)} объектов с помощью regex")
                return {"results": objects}
    except Exception as e:
        logger.error(f"Батч {batch_num}: Ошибка при извлечении regex: {e}")

    # Метод 4: Попробуем найти и исправить вручную
    try:
        # Ищем начало массива results
        start_idx = response_content.find('"results": [')
        if start_idx == -1:
            start_idx = response_content.find('"results":[')

        if start_idx != -1:
            # Находим начало массива
            array_start = response_content.find('[', start_idx)

            # Собираем все объекты до конца
            brace_count = 0
            bracket_count = 1  # уже нашли одну [
            i = array_start + 1
            objects_text = []
            current_obj = []

            while i < len(response_content):
                char = response_content[i]

                if char == '{':
                    brace_count += 1
                    current_obj.append(char)
                elif char == '}':
                    brace_count -= 1
                    current_obj.append(char)

                    if brace_count == 0:
                        # Объект завершен
                        obj_text = ''.join(current_obj)
                        objects_text.append(obj_text)
                        current_obj = []
                elif char == '[':
                    bracket_count += 1
                    if current_obj:
                        current_obj.append(char)
                elif char == ']':
                    bracket_count -= 1
                    if bracket_count == 0:
                        break
                    elif current_obj:
                        current_obj.append(char)
                elif current_obj:
                    current_obj.append(char)

                i += 1

            # Пытаемся распарсить собранные объекты
            valid_objects = []
            for obj_text in objects_text:
                try:
                    obj = json.loads(obj_text)
                    if 'temp_id' in obj:
                        valid_objects.append(obj)
                except:
                    continue

            if valid_objects:
                logger.info(f"Батч {batch_num}: Извлечено {len(valid_objects)} объектов ручным парсингом")
                return {"results": valid_objects}
    except Exception as e:
        logger.error(f"Батч {batch_num}: Ошибка ручного парсинга: {e}")

    return None


# --- КОНСТАНТЫ И СПРАВОЧНИКИ ---
MODEL_PRICES = {
    "gpt-4o": {"input": 2.50, "output": 10.00},
    "gpt-4o-mini": {"input": 0.15, "output": 0.60},
}

MODEL_CONTEXTS = {
    "gpt-4o": "Стабильная модель для сложного анализа",
    "gpt-4o-mini": "Экономичная и быстрая модель для стандартных задач",
}

KEYWORDS = {
    'desc': [
        'назначение', 'описание', 'комментарий', 'назначение платежа',
        'операции', 'основание', 'төлемен', 'тағайындалуы', 'төлем',
        'сипаттама', 'анықтама', 'description', 'comment', 'purpose', 'details', 'notes'
    ],
    'debit': [
        'дебет', 'расход', 'выплата', 'списание', 'снятие', 'оплата',
        'выбытие', 'уплата', 'платеж', 'шығыс', 'дебет', 'төлем',
        'ақша шығысы', 'debit', 'withdrawal', 'payment', 'charge', 'outgoing'
    ],
    'credit': [
        'кредит', 'приход', 'поступление', 'зачисление', 'внесение',
        'доход', 'пополнение', 'кіріс', 'кредит', 'табыс', 'ақша кірісі',
        'credit', 'deposit', 'incoming', 'receipt', 'income'
    ],
    'date': [
        'дата', 'время', 'датавремя', 'дата операции', 'датаоперации',
        'дата и время', 'дата/время', 'күні', 'уақыты', 'күні/уақыты',
        'күні/дата', 'күні дата', 'мерзімі', 'date', 'datetime', 'timestamp', 'time', 'date/time'
    ],
    'amount': [
        'сумма', 'суммаоперации', 'сумма операции', 'суммаввалюте',
        'сумма в валюте', 'суммаопер', 'средства', 'сома', 'сомасы',
        'сома операция', 'сомасы операция', 'ақша сомасы', 'бағасы',
        'amount', 'sum', 'total', 'value', 'money'
    ]
}

DDS_LIST = [
    "I. ДДС от операционной деятельности. 1. Поступление: реализация товаров и услуг",
    "I. ДДС от операционной деятельности. 1. Поступление: прочая выручка",
    "I. ДДС от операционной деятельности. 1. Поступление: авансы, полученные от покупателей",
    "I. ДДС от операционной деятельности. 1. Поступление: поступления по договорам страхования",
    "I. ДДС от операционной деятельности. 1. Поступление: полученные вознаграждения",
    "I. ДДС от операционной деятельности. 1. Поступление: прочие поступления",
    "I. ДДС от операционной деятельности. 2. Выбытие: платежи поставщикам за товары и услуги",
    "I. ДДС от операционной деятельности. 2. Выбытие: авансы, выданные поставщикам",
    "I. ДДС от операционной деятельности. 2. Выбытие: выплаты по оплате труда",
    "I. ДДС от операционной деятельности. 2. Выбытие: выплата вознаграждения",
    "I. ДДС от операционной деятельности. 2. Выбытие: выплаты по договорам страхования",
    "I. ДДС от операционной деятельности. 2. Выбытие: подоходный налог и другие платежи в бюджет",
    "I. ДДС от операционной деятельности. 2. Выбытие: прочие выплаты",
    "II. ДДС от инвестиционной деятельности. 1. Поступление: реализация основных средств",
    "II. ДДС от инвестиционной деятельности. 1. Поступление: реализация нематериальных активов",
    "II. ДДС от инвестиционной деятельности. 1. Поступление: реализация других долгосрочных активов",
    "II. ДДС от инвестиционной деятельности. 1. Поступление: реализация долевых инструментов и долей участия",
    "II. ДДС от инвестиционной деятельности. 1. Поступление: реализация долговых инструментов других организаций",
    "II. ДДС от инвестиционной деятельности. 1. Поступление: возмещение при потере контроля над дочерними организациями",
    "II. ДДС от инвестиционной деятельности. 1. Поступление: изъятие денежных вкладов / реализация финансовых активов",
    "II. ДДС от инвестиционной деятельности. 1. Поступление: фьючерсные/форвардные контракты, опционы и свопы",
    "II. ДДС от инвестиционной деятельности. 1. Поступление: полученные дивиденды и вознаграждения",
    "II. ДДС от инвестиционной деятельности. 1. Поступление: прочие поступления",
    "II. ДДС от инвестиционной деятельности. 2. Выбытие: приобретение основных средств и нематериальных активов",
    "II. ДДС от инвестиционной деятельности. 2. Выбытие: приобретение других долгосрочных активов",
    "II. ДДС от инвестиционной деятельности. 2. Выбытие: приобретение долевых инструментов и долей участия",
    "II. ДДС от инвестиционной деятельности. 2. Выбытие: приобретение долговых инструментов других организаций",
    "II. ДДС от инвестиционной деятельности. 2. Выбытие: приобретение контроля над дочерними организациями",
    "II. ДДС от инвестиционной деятельности. 2. Выбытие: размещение денежных вкладов / выплата вознаграждения",
    "II. ДДС от инвестиционной деятельности. 2. Выбытие: приобретение прочих финансовых активов",
    "II. ДДС от инвестиционной деятельности. 2. Выбытие: предоставление займов",
    "II. ДДС от инвестиционной деятельности. 2. Выбытие: фьючерсные/форвардные контракты, опционы и свопы",
    "II. ДДС от инвестиционной деятельности. 2. Выбытие: инвестиции в ассоциированные и дочерние организации",
    "II. ДДС от инвестиционной деятельности. 2. Выбытие: прочие выплаты",
    "III. ДДС от финансовой деятельности. 1. Поступление: эмиссия акций и других инструментов",
    "III. ДДС от финансовой деятельности. 1. Поступление: получение займов",
    "III. ДДС от финансовой деятельности. 1. Поступление: полученные вознаграждения",
    "III. ДДС от финансовой деятельности. 1. Поступление: прочие поступления",
    "III. ДДС от финансовой деятельности. 2. Выбытие: погашение займов",
    "III. ДДС от финансовой деятельности. 2. Выбытие: выплата вознаграждения",
    "III. ДДС от финансовой деятельности. 2. Выбытие: выплата дивидендов",
    "III. ДДС от финансовой деятельности. 2. Выбытие: выплаты собственникам по акциям организации",
    "III. ДДС от финансовой деятельности. 2. Выбытие: прочие выбытия",
    "Не учитывается"
]

OPIU_LIST = [
    "Выручка от реализации товаров, работ и услуг",
    "Себестоимость реализованных товаров, работ и услуг",
    "Расходы по реализации",
    "Административные расходы",
    "Финансовые доходы",
    "Финансовые расходы",
    "Доля в прибыли/убытке ассоциированных организаций и совместной деятельности",
    "Прочие доходы",
    "Прочие расходы",
    "Расходы по подоходному налогу (КПН)",
    "Прибыль (убыток) от прекращенной деятельности",
    "Переоценка долговых финансовых инструментов",
    "Курсовая разница по инвестициям в зарубежные организации",
    "Переоценка основных средств и нематериальных активов",
    "Прочие компоненты прочего совокупного дохода",
    "Не учитывается"
]



# --- КЛАСС ДЛЯ УПРАВЛЕНИЯ СОСТОЯНИЕМ ---
class AnalysisState:
    def __init__(self):
        self.reset()

    def reset(self):
        self.final_df = None
        self.date_col = None
        self.column_mapping = {}
        self.analysis_stats = {}
        self.api_cost_estimate = 0.0
        self.analysis_duration = 0
        self.clarifying_questions = []
        self.user_answers = {}

    def update_stats(self, df):
        """Обновление статистики анализа"""
        if df is not None:
            self.analysis_stats = {
                'total_transactions': len(df),
                'classified_dds': df['Category_DDS'].notna().sum() if 'Category_DDS' in df.columns else 0,
                'classified_opiu': df['Category_OPiU'].notna().sum() if 'Category_OPiU' in df.columns else 0,
                'unique_dds_categories': df['Category_DDS'].nunique() if 'Category_DDS' in df.columns else 0,
                'unique_opiu_categories': df['Category_OPiU'].nunique() if 'Category_OPiU' in df.columns else 0,
                'total_amount': df['Amount_Calculated'].sum() if 'Amount_Calculated' in df.columns else 0,
                'avg_transaction': df['Amount_Calculated'].mean() if 'Amount_Calculated' in df.columns else 0,
                'classification_rate': self.get_classification_rate()
            }

    def get_classification_rate(self):
        """Получить процент классификации"""
        if self.analysis_stats and self.analysis_stats['total_transactions'] > 0:
            return (self.analysis_stats['classified_dds'] / self.analysis_stats['total_transactions']) * 100
        return 0


# --- ФУНКЦИИ ---
def get_clarifying_questions(client, model, biz_context, ops_context, transactions_sample):
    """Получение уточняющих вопросов от AI"""
    prompt = f"""Ты профессиональный финансовый аналитик. Тебе предоставлен список транзакций и контекст бизнеса.
Твоя задача — проанализировать данные и задать 3-5 ВАЖНЫХ уточняющих вопросов, которые помогут точнее классифицировать операции для налоговой отчетности (форма 910).

КОНТЕКСТ: {biz_context}
НЮАНСЫ: {ops_context}
ВЫБОРКА ТРАНЗАКЦИЙ: {transactions_sample}

Вопросы могут касаться:
1. Характера регулярных поступлений от определенных контрагентов.
2. Являются ли определенные расходы личными или деловыми.
3. Отражения специфических переводов.

Верни ответ в формате JSON:
{{
  "questions": [
    {{"id": 1, "question": "Текст вопроса"}},
    ...
  ]
}}"""
    try:
        response = client.chat.completions.create(
            model=model,
            messages=[{"role": "user", "content": prompt}],
            response_format={"type": "json_object"}
        )
        return json.loads(response.choices[0].message.content).get('questions', [])
    except Exception as e:
        logger.error(f"Ошибка получения вопросов: {e}")
        return []

def detect_bank_statement_format(df):
    """Определение формата банковской выписки"""
    cols_lower = [str(col).lower() for col in df.columns]

    formats = {
        'kaspi': any('қаспи' in col or 'kaspi' in col for col in cols_lower),
        'halyk': any('халқ' in col or 'halyk' in col for col in cols_lower),
        'forte': any('форте' in col or 'forte' in col for col in cols_lower),
        'jusan': any('жүсан' in col or 'jusan' in col for col in cols_lower),
        'kzi': any('кз' in col and 'иик' in col for col in cols_lower),
        'standard': any('назначение платежа' in col or 'төлемен тағайындалуы' in col for col in cols_lower)
    }

    detected_format = next((fmt for fmt, detected in formats.items() if detected), 'unknown')
    return detected_format


def normalize_bank_statement(df, format_type='standard'):
    """Нормализация банковской выписки в стандартный формат"""
    df_norm = df.copy()

    if format_type == 'standard':
        return df_norm

    rename_map = {}
    for col in df_norm.columns:
        col_lower = str(col).lower()

        if 'дата' in col_lower or 'күні' in col_lower or 'date' in col_lower:
            rename_map[col] = 'Дата'
        elif 'назначение' in col_lower or 'төлем' in col_lower or 'description' in col_lower:
            rename_map[col] = 'Назначение'
        elif 'дебет' in col_lower or 'debit' in col_lower or 'расход' in col_lower:
            rename_map[col] = 'Дебет'
        elif 'кредит' in col_lower or 'credit' in col_lower or 'приход' in col_lower:
            rename_map[col] = 'Кредит'
        elif 'сумма' in col_lower or 'amount' in col_lower or 'сома' in col_lower:
            rename_map[col] = 'Сумма'

    if rename_map:
        df_norm = df_norm.rename(columns=rename_map)

    return df_norm


def clean_numeric_columns(df):
    """Очистка числовых колонок от посторонних символов"""
    df_clean = df.copy()

    for col in df_clean.columns:
        if df_clean[col].dtype == 'object':
            try:
                cleaned = df_clean[col].astype(str).str.replace(' ', '').replace(',', '.')
                numeric = pd.to_numeric(cleaned, errors='coerce')
                if numeric.notna().mean() > 0.5:
                    df_clean[col] = numeric
            except:
                pass

    return df_clean


def extract_data_from_pdf(pdf_file):
    """Извлечение табличных данных из PDF выписки"""
    all_data = []
    try:
        with pdfplumber.open(pdf_file) as pdf:
            for page in pdf.pages:
                tables = page.extract_tables()
                for table in tables:
                    if table:
                        # Очистка пустых строк и столбцов
                        df_table = pd.DataFrame(table)
                        df_table = df_table.dropna(how='all').dropna(axis=1, how='all')
                        if not df_table.empty:
                            all_data.append(df_table)

        if not all_data:
            # Попытка извлечь текст если таблицы не найдены
            text_content = ""
            with pdfplumber.open(pdf_file) as pdf:
                for page in pdf.pages:
                    text_content += page.extract_text() or ""

            if text_content:
                logger.info("Таблицы не найдены, извлечен текст. Требуется AI парсинг.")
                # Здесь можно добавить логику AI парсинга текста
                return text_content
            return None

        # Объединение всех найденных таблиц
        # Обычно первая строка первой таблицы - заголовки
        if all_data:
            # Пытаемся умно объединить таблицы, предполагая что у них схожая структура
            main_df = all_data[0]
            # Если в первой строке есть названия колонок
            if main_df.iloc[0].astype(str).str.contains('дата|күні|date|наименование|төлем', case=False, na=False).any():
                main_df.columns = main_df.iloc[0]
                main_df = main_df[1:]

            for next_df in all_data[1:]:
                # Если колонки совпадают по количеству, объединяем
                if len(next_df.columns) == len(main_df.columns):
                    next_df.columns = main_df.columns
                    main_df = pd.concat([main_df, next_df], ignore_index=True)

            return main_df
    except Exception as e:
        logger.error(f"Ошибка парсинга PDF: {e}")
        return None

def preprocess_dataframe(df):
    """Предобработка DataFrame перед анализом"""
    if isinstance(df, str): # Если это текст из PDF
        return df

    df_processed = df.copy()

    df_processed.columns = [str(col).strip() for col in df_processed.columns]

    df_processed = clean_numeric_columns(df_processed)

    df_processed = df_processed.dropna(axis=1, how='all')
    df_processed = df_processed.dropna(how='all')

    date_cols = [col for col in df_processed.columns if
                 any(word in str(col).lower() for word in ['дата', 'date', 'күні', 'время', 'time'])]

    for date_col in date_cols:
        try:
            for fmt in ['%d.%m.%Y %H:%M:%S', '%d.%m.%Y', '%Y-%m-%d %H:%M:%S', '%d/%m/%Y', '%m/%d/%Y']:
                try:
                    df_processed[date_col] = pd.to_datetime(df_processed[date_col], format=fmt, errors='coerce')
                    if df_processed[date_col].notna().any():
                        break
                except:
                    continue
        except:
            pass

    return df_processed


def validate_dataframe(df: pd.DataFrame) -> Tuple[bool, str]:
    """Валидация DataFrame"""
    if df.empty:
        return False, "DataFrame пустой"

    if len(df) == 0:
        return False, "Нет данных для анализа"

    required_cols = []
    for col in df.columns:
        col_lower = str(col).lower()
        if any(keyword in col_lower for keyword in ['назначение', 'төлем', 'description', 'комментарий']):
            required_cols.append(col)
        elif any(keyword in col_lower for keyword in ['дата', 'date', 'күні']):
            required_cols.append(col)
        elif any(keyword in col_lower for keyword in ['дебет', 'debit', 'расход']):
            required_cols.append(col)
        elif any(keyword in col_lower for keyword in ['кредит', 'credit', 'приход']):
            required_cols.append(col)

    if len(required_cols) < 2:
        return False, "Не найдены необходимые колонки (описание, дата, дебет/кредит)"

    return True, "OK"


def find_columns(df):
    """Улучшенное определение колонок для казахстанских банковских выписок"""
    cols = df.columns.tolist()
    found = {'desc': None, 'debit': None, 'credit': None, 'date': None, 'amount': None}

    logger.info(f"Колонки в файле: {cols}")

    cols_lower = [str(col).lower().strip() for col in cols]

    for col_name, col_lower in zip(cols, cols_lower):
        clean_col = col_lower.replace('/', '').replace('\\', '').strip()

        if found['desc'] is None:
            desc_patterns = ['төлем', 'назначение', 'description', 'comment', 'описание', 'комментарий']
            if any(pattern in clean_col for pattern in desc_patterns):
                found['desc'] = col_name
                logger.info(f"Найдена колонка описания: {col_name}")

        if found['debit'] is None:
            if 'дебет' in clean_col or 'debit' in clean_col:
                found['debit'] = col_name
            elif any(word in clean_col for word in ['расход', 'выплата', 'платеж', 'списание']):
                if 'кредит' not in clean_col and 'credit' not in clean_col:
                    found['debit'] = col_name

        if found['credit'] is None:
            if 'кредит' in clean_col or 'credit' in clean_col:
                found['credit'] = col_name
            elif any(word in clean_col for word in ['приход', 'поступление', 'зачисление']):
                if 'дебет' not in clean_col and 'debit' not in clean_col:
                    found['credit'] = col_name

        if found['date'] is None:
            date_patterns = ['дата', 'date', 'күні', 'время', 'time']
            if any(pattern in clean_col for pattern in date_patterns):
                found['date'] = col_name

        if found['amount'] is None:
            amount_patterns = ['сумма', 'сома', 'amount', 'баға']
            if any(pattern in clean_col for pattern in amount_patterns):
                found['amount'] = col_name

    if found['debit'] is None or found['credit'] is None:
        numeric_cols = []
        for col in cols:
            try:
                sample = df[col].head(10).dropna()
                if len(sample) > 0:
                    numeric_vals = pd.to_numeric(sample, errors='coerce')
                    if numeric_vals.notna().any():
                        numeric_cols.append(col)
            except:
                pass

        if len(numeric_cols) >= 2:
            if found['debit'] is None:
                found['debit'] = numeric_cols[0]
            if found['credit'] is None:
                found['credit'] = numeric_cols[1]
        elif len(numeric_cols) == 1:
            if found['debit'] is None:
                found['debit'] = numeric_cols[0]
            if found['credit'] is None:
                found['credit'] = numeric_cols[0]

    if found['amount'] is None:
        found['amount'] = 'Amount_Calculated'

    if found['desc'] is None:
        text_cols = []
        for col in cols:
            try:
                sample = str(df[col].head(5).astype(str).str.cat(sep=' '))
                if len(sample) > 50:
                    text_cols.append((col, len(sample)))
            except:
                pass

        if text_cols:
            text_cols.sort(key=lambda x: x[1], reverse=True)
            found['desc'] = text_cols[0][0]
            logger.info(f"Выбрана колонка описания по длине текста: {found['desc']}")

    logger.info(f"Результат поиска колонок: {found}")
    return found


def get_year_range(df: pd.DataFrame, date_col: str) -> str:
    """Определение диапазона годов"""
    try:
        if date_col and date_col in df.columns:
            date_formats = ['%d.%m.%Y %H:%M:%S', '%d.%m.%Y', '%Y-%m-%d %H:%M:%S', '%d/%m/%Y', '%m/%d/%Y']

            for fmt in date_formats:
                try:
                    temp_dates = pd.to_datetime(df[date_col], format=fmt, errors='coerce')
                    if temp_dates.notna().sum() > 0:
                        years = sorted(temp_dates.dropna().dt.year.unique().astype(int))
                        if years:
                            if len(years) == 1:
                                return str(years[0])
                            else:
                                return f"{years[0]}-{years[-1]}"
                except:
                    continue

            temp_dates = pd.to_datetime(df[date_col], dayfirst=True, errors='coerce')
            years = sorted(temp_dates.dropna().dt.year.unique().astype(int))
            if years:
                if len(years) == 1:
                    return str(years[0])
                else:
                    return f"{years[0]}-{years[-1]}"
    except Exception as e:
        logger.error(f"Ошибка определения года: {e}")

    return str(datetime.now().year)


def enhance_transaction_data(df: pd.DataFrame, date_col: str, debit_col: str, credit_col: str) -> pd.DataFrame:
    """Дополнительное обогащение данных транзакций"""
    df_enhanced = df.copy()

    df_enhanced['Transaction_Type'] = 'Неизвестно'

    if debit_col and debit_col in df.columns:
        try:
            debit_vals = pd.to_numeric(df[debit_col], errors='coerce')
            debit_mask = debit_vals > 0
            df_enhanced.loc[debit_mask, 'Transaction_Type'] = 'Расход'
        except:
            pass

    if credit_col and credit_col in df.columns:
        try:
            credit_vals = pd.to_numeric(df[credit_col], errors='coerce')
            credit_mask = credit_vals > 0
            df_enhanced.loc[credit_mask, 'Transaction_Type'] = 'Доход'
        except:
            pass

    if date_col and date_col in df.columns:
        try:
            dates = pd.to_datetime(df[date_col], dayfirst=True, errors='coerce')
            df_enhanced['Month'] = dates.dt.month
            df_enhanced['Quarter'] = dates.dt.quarter
            df_enhanced['Weekday'] = dates.dt.day_name()
            df_enhanced['Is_Weekend'] = dates.dt.weekday >= 5
        except:
            pass

    df_enhanced['Amount_Calculated'] = 0.0

    if debit_col and debit_col in df.columns:
        try:
            df_enhanced['Amount_Calculated'] += pd.to_numeric(df[debit_col], errors='coerce').fillna(0).abs()
        except:
            pass

    if credit_col and credit_col in df.columns:
        try:
            df_enhanced['Amount_Calculated'] += pd.to_numeric(df[credit_col], errors='coerce').fillna(0).abs()
        except:
            pass

    if df_enhanced['Amount_Calculated'].sum() == 0:
        for col in df.columns:
            if any(word in str(col).lower() for word in ['сумма', 'amount', 'сома', 'баға']):
                try:
                    df_enhanced['Amount_Calculated'] = pd.to_numeric(df[col], errors='coerce').fillna(0).abs()
                    break
                except:
                    continue

    return df_enhanced


def calculate_api_cost(model_name: str, prompt_tokens: int, completion_tokens: int) -> float:
    """Расчет стоимости API запросов"""
    if model_name in MODEL_PRICES:
        prices = MODEL_PRICES[model_name]
        cost = (prompt_tokens * prices["input"] / 1_000_000 +
                completion_tokens * prices["output"] / 1_000_000)
        return round(cost, 4)
    return 0.0


def validate_ai_categories(df: pd.DataFrame) -> pd.DataFrame:
    """Валидация категорий от AI"""
    df_validated = df.copy()

    valid_dds = set(DDS_LIST)
    if 'Category_DDS' in df_validated.columns:
        invalid_dds_mask = ~df_validated['Category_DDS'].isin(valid_dds) & df_validated['Category_DDS'].notna()
        if invalid_dds_mask.any():
            logger.warning(f"Найдено {invalid_dds_mask.sum()} некорректных категорий ДДС")
            df_validated.loc[invalid_dds_mask, 'Category_DDS'] = 'Не учитывается'
            if 'AI_Comment' in df_validated.columns:
                df_validated.loc[invalid_dds_mask, 'AI_Comment'] = df_validated.loc[
                                                                       invalid_dds_mask, 'AI_Comment'].astype(
                    str) + ' [Категория исправлена]'

    valid_opiu = set(OPIU_LIST)
    if 'Category_OPiU' in df_validated.columns:
        invalid_opiu_mask = ~df_validated['Category_OPiU'].isin(valid_opiu) & df_validated['Category_OPiU'].notna()
        if invalid_opiu_mask.any():
            logger.warning(f"Найдено {invalid_opiu_mask.sum()} некорректных категорий ОПиУ")
            df_validated.loc[invalid_opiu_mask, 'Category_OPiU'] = 'Не учитывается'
            if 'AI_Comment' in df_validated.columns:
                df_validated.loc[invalid_opiu_mask, 'AI_Comment'] = df_validated.loc[
                                                                        invalid_opiu_mask, 'AI_Comment'].astype(
                    str) + ' [Категория исправлена]'

    return df_validated


def safe_dataframe(df: pd.DataFrame, **kwargs) -> None:
    """Безопасный вывод dataframe в Streamlit даже при смешанных типах."""
    try:
        df_safe = df.copy()
        for col in df_safe.columns:
            if df_safe[col].dtype == object:
                df_safe[col] = df_safe[col].astype(str)
        st.dataframe(df_safe, **kwargs)
    except Exception as e:
        logger.warning(f"Ошибка отображения таблицы, показываем как текст: {e}")
        st.dataframe(df.astype(str), **kwargs)




@st.cache_data(show_spinner=False)
def load_excel_template(template_path: str):
    """Загрузка шаблона Excel с кешированием"""
    try:
        return load_workbook(template_path)
    except Exception as e:
        logger.error(f"Ошибка загрузки шаблона {template_path}: {e}")
        raise


def fill_excel_template(template_path: str, data_df: pd.DataFrame, cat_col: str,
                        amt_col: str, start_row: int, year_cell: str, year_val: str) -> bytes:
    """Заполнение Excel шаблона"""
    try:
        summary = data_df.groupby(cat_col)[amt_col].sum().round(2)

        wb = load_excel_template(template_path)
        ws = wb.active

        if year_cell:
            ws[year_cell] = year_val

        rows_filled = 0
        for row in range(start_row, ws.max_row + 1):
            article_name = ws.cell(row=row, column=1).value
            if article_name:
                clean_name = str(article_name).strip()
                if clean_name in summary.index:
                    amount_value = float(summary[clean_name])
                    ws.cell(row=row, column=4).value = amount_value
                    rows_filled += 1

        logger.info(f"Заполнено {rows_filled} строк в шаблоне {template_path}")

        out_buffer = io.BytesIO()
        wb.save(out_buffer)
        return out_buffer.getvalue()

    except Exception as e:
        logger.error(f"Ошибка заполнения шаблона: {e}")
        raise


def generate_analysis_report(df: pd.DataFrame, year: str, stats: Dict) -> str:
    """Генерация текстового отчета"""
    report = f"""# Финансовый анализ банковских операций
## Период: {year}

### Общая статистика
- Всего операций: {stats.get('total_transactions', 0):,}
- Общий оборот: {stats.get('total_amount', 0):,.2f} ₸
- Средняя сумма операции: {stats.get('avg_transaction', 0):,.2f} ₸
- Процент классификации: {stats.get('classification_rate', 0):.1f}%

### Распределение по типам операций
"""

    if 'Transaction_Type' in df.columns:
        type_dist = df['Transaction_Type'].value_counts()
        for type_name, count in type_dist.items():
            report += f"- {type_name}: {count} операций\n"

    report += "\n### Топ-5 категорий ДДС\n"
    if 'Category_DDS' in df.columns:
        top_dds = df['Category_DDS'].value_counts().head(5)
        for category, count in top_dds.items():
            if category != 'Не учитывается':
                report += f"- {category}: {count} операций\n"

    report += "\n### Топ-5 категорий ОПиУ\n"
    if 'Category_OPiU' in df.columns:
        top_opiu = df['Category_OPiU'].value_counts().head(5)
        for category, count in top_opiu.items():
            if category != 'Не учитывается':
                report += f"- {category}: {count} операций\n"

    return report


# --- ИНИЦИАЛИЗАЦИЯ SESSION STATE ---
if 'state' not in st.session_state:
    st.session_state.state = AnalysisState()

# --- НАСТРОЙКА СТРАНИЦЫ ---
st.set_page_config(
    page_title="AI Фин-Аналитик Pro + Налоги 910",
    page_icon="🏦",
    layout="wide",
    initial_sidebar_state="expanded"
)

# --- КАСТОМНЫЙ CSS ---
st.markdown("""
<style>
    .main-header {
        font-size: 2.8rem;
        color: #1E3A8A;
        font-weight: 700;
        margin-bottom: 1rem;
        text-align: center;
        background: linear-gradient(90deg, #1E3A8A, #3B82F6);
        -webkit-background-clip: text;
        -webkit-text-fill-color: transparent;
    }
    .sub-header {
        color: #4B5563;
        font-size: 1.2rem;
        margin-bottom: 2rem;
        text-align: center;
    }
    .stButton>button {
        background: linear-gradient(135deg, #667eea 0%, #764ba2 100%);
        color: white;
        border: none;
        padding: 0.75rem 2rem;
        font-weight: 600;
        border-radius: 10px;
        transition: all 0.3s ease;
    }
    .stButton>button:hover {
        transform: translateY(-2px);
        box-shadow: 0 10px 20px rgba(0,0,0,0.2);
    }
    .metric-card {
        background: linear-gradient(135deg, #f6d365 0%, #fda085 100%);
        padding: 1rem;
        border-radius: 10px;
        color: white;
        margin-bottom: 1rem;
    }
    .info-box {
        background-color: #f0f9ff;
        border-left: 4px solid #3B82F6;
        padding: 1rem;
        margin: 1rem 0;
        border-radius: 0 8px 8px 0;
    }
    .success-box {
        background-color: #d1fae5;
        border-left: 4px solid #10B981;
        padding: 1rem;
        margin: 1rem 0;
        border-radius: 0 8px 8px 0;
    }
    .warning-box {
        background-color: #fef3c7;
        border-left: 4px solid #F59E0B;
        padding: 1rem;
        margin: 1rem 0;
        border-radius: 0 8px 8px 0;
    }
    .stTabs [data-baseweb="tab-list"] {
        gap: 8px;
    }
    .stTabs [data-baseweb="tab"] {
        height: 50px;
        white-space: pre-wrap;
        background-color: #F3F4F6;
        border-radius: 8px 8px 0 0;
        gap: 1px;
        padding: 10px 16px;
    }
    .stTabs [aria-selected="true"] {
        background-color: #3B82F6;
        color: white;
    }
</style>
""", unsafe_allow_html=True)

# --- ЗАГОЛОВОК ---
st.markdown('<h1 class="main-header">🏦 AI Фин-Аналитик Pro</h1>', unsafe_allow_html=True)
st.markdown('<p class="sub-header">Профессиональный анализ банковских операций для Казахстана</p>',
            unsafe_allow_html=True)

# --- САЙДБАР ---
with st.sidebar:
    st.markdown("### Настройки")

    with st.expander("ℹ️ О моделях", expanded=True):
        sorted_models = sorted(
            MODEL_PRICES.keys(),
            key=lambda m: (MODEL_PRICES[m]["input"] + MODEL_PRICES[m]["output"], MODEL_PRICES[m]["input"])
        )
        selected_model = st.selectbox(
            "Выберите модель AI",
            sorted_models,
            index=0,
            format_func=lambda
                x: f"{x} (${MODEL_PRICES[x]['input']:.2f}/1M вход | ${MODEL_PRICES[x]['output']:.2f}/1M выход)"
        )
        st.caption(MODEL_CONTEXTS.get(selected_model, ""))

    api_key = st.text_input("🔑 OpenAI API Key", type="password",
                            help="Введите ваш API ключ от OpenAI")

    with st.expander("📘 Расширенные инструкции", expanded=False):
        st.markdown("""
**Что умеет программа**
- Загружает банковские выписки (Excel/CSV), объединяет несколько файлов в один анализ.
- Автоматически определяет формат выписки и находит ключевые колонки.
- Рассчитывает сумму операции и тип (доход/расход).
- Классифицирует операции по ДДС и ОПиУ через AI и формирует комментарии.
- Показывает статистику, фильтры и экспорт результатов.

**Что нужно от пользователя**
- Указать описание бизнеса или нюансы по операциям (чтобы AI учитывал специфику).
- Выбрать модель и ввести OpenAI API Key.
- Загрузить одну или несколько выписок.
- При необходимости проверить/исправить категории в результатах.

**Как получить OpenAI API Key**
1. Откройте сайт `platform.openai.com` и войдите в аккаунт.
2. Перейдите в раздел **API Keys**.
3. Нажмите **Create new secret key**.
4. Скопируйте ключ и вставьте его в поле выше.
5. Сохраните ключ у себя — повторно его показать нельзя.
""")

    with st.expander("⚙️ Настройки анализа", expanded=False):
        batch_size = st.slider("Размер батча для AI", 10, 100, 30,
                               help="Количество транзакций за один запрос к AI")
        max_completion_tokens = st.slider(
            "Макс. токенов ответа",
            200, 8000, 2000, 200,
            help="Если получаете ошибку лимита ответа, увеличьте значение или уменьшите размер батча"
        )
        max_transactions = st.number_input("Макс. транзакций", 100, 10000, 1000,
                                           help="Ограничение для быстрого тестирования")

    st.markdown("---")
    if st.session_state.state.final_df is not None:
        st.markdown("### 📊 Статус анализа")
        rate = st.session_state.state.get_classification_rate()
        st.metric("Классификация", f"{rate:.1f}%")
        if st.session_state.state.api_cost_estimate > 0:
            st.metric("Стоимость API", f"${st.session_state.state.api_cost_estimate:.4f}")

# --- ОСНОВНОЙ ИНТЕРФЕЙС ---
tab1, tab2, tab3, tab4 = st.tabs(["🚀 1. Загрузка и анализ", "📊 2. Результаты и отчеты", "📈 3. Статистика", "📝 4. Налоговая форма 910"])

with tab1:
    st.markdown("### 📥 Загрузка данных")

    if st.session_state.state.clarifying_questions:
        with st.expander("❓ Уточняющие вопросы от AI", expanded=True):
            st.info("AI проанализировал ваши данные и подготовил вопросы для повышения точности отчета.")
            for q in st.session_state.state.clarifying_questions:
                q_id = q['id']
                st.session_state.state.user_answers[q_id] = st.text_input(
                    q['question'],
                    key=f"q_{q_id}",
                    value=st.session_state.state.user_answers.get(q_id, "")
                )

            if st.button("Обновить анализ с учетом ответов"):
                st.info("Перезапуск анализа...")
                st.rerun()

    biz_context = st.text_area(
        "**Опишите ваш бизнес**",
        placeholder="Пример: Оптовая торговля строительными материалами. Основные клиенты - строительные компании. Основные расходы - закупка товаров, аренда склада, зарплата сотрудников...",
        height=100,
        help="Чем детальнее описание, тем точнее анализ"
    )

    ops_context = st.text_area(
        "**Нюансы по операциям (необязательно)**",
        placeholder="Пример: Переводы с инвестсчета считать выручкой. Поступления от учредителя считать займом. Оплата личных расходов учитывать как прочие расходы...",
        height=90,
        help="Любые правила/исключения для классификации операций"
    )

    start_row = st.number_input(
        "Номер строки, с которой начинается таблица (1 = первая строка файла)",
        min_value=1, max_value=100, value=1,
        help="Если в файле есть шапка или метаданные перед таблицей, укажите номер строки, где находятся заголовки таблицы."
    )

    uploaded_files = st.file_uploader(
        "**Загрузите банковские выписки (PDF, Excel, CSV)**",
        type=['xlsx', 'xls', 'csv', 'pdf'],
        accept_multiple_files=True,
        help="Поддерживаются форматы: PDF, Excel (.xlsx, .xls), CSV. Автоматическое объединение."
    )

    if uploaded_files:
        try:
            dfs = []
            for file in uploaded_files:
                try:
                    if file.name.lower().endswith('.pdf'):
                        df_file = extract_data_from_pdf(file)
                        if df_file is None:
                            st.error(f"Не удалось извлечь данные из PDF: {file.name}")
                            continue
                        if isinstance(df_file, str):
                            # AI parsing for PDF text will be handled later if needed
                            st.warning(f"Данные из {file.name} извлечены как текст. Потребуется AI для разбора.")
                            # Для упрощения пока пропустим или предложим AI обработку
                    elif file.name.lower().endswith('.csv'):
                        df_file = pd.read_csv(file, header=start_row-1, encoding='utf-8')
                    else:
                        df_file = pd.read_excel(file, header=start_row-1)
                except Exception as e:
                    logger.warning(f"Не удалось прочитать файл с указанной строкой заголовка ({start_row}): {file.name} — {e}. Пытаемся читать без указания заголовка.")
                    try:
                        if file.name.lower().endswith('.csv'):
                            df_file = pd.read_csv(file, encoding='utf-8')
                        else:
                            df_file = pd.read_excel(file)
                    except Exception as e2:
                        logger.error(f"Ошибка при чтении файла {file.name}: {e2}")
                        st.error(f"Не удалось прочитать файл {file.name}: {e2}")
                        continue

                df_file = preprocess_dataframe(df_file)
                df_file['Источник_файла'] = file.name
                dfs.append(df_file)

            if dfs:
                raw_df = pd.concat(dfs, ignore_index=True)

                format_type = detect_bank_statement_format(raw_df)
                st.info(f"📄 Определен формат выписки: {format_type}")

                df_normalized = normalize_bank_statement(raw_df, format_type)

                st.success(f"✅ Загружено {len(df_normalized)} строк из {len(uploaded_files)} файлов")

                with st.expander("🔍 Просмотр структуры данных", expanded=True):
                    st.write("**Первые 5 строк:**")
                    safe_dataframe(df_normalized.head(), width='stretch')

                    st.write("**Информация о колонках:**")
                    col_info = pd.DataFrame({
                        'Колонка': df_normalized.columns,
                        'Тип данных': df_normalized.dtypes.values,
                        'Непустых значений': df_normalized.notna().sum().values,
                    })
                    safe_dataframe(col_info, width='stretch', hide_index=True)

                df_normalized['temp_id'] = range(len(df_normalized))
                found_cols = find_columns(df_normalized)

                st.markdown("### 🔍 Обнаруженные колонки")
                cols_display = []
                for key, col_name in found_cols.items():
                    if col_name:
                        cols_display.append(f"**{key}**: `{col_name}`")
                    else:
                        cols_display.append(f"**{key}**: ❌ не найдено")

                if cols_display:
                    st.markdown(f"<div class='success-box'>{' | '.join(cols_display)}</div>", unsafe_allow_html=True)

                    if found_cols['desc']:
                        enhanced_df = enhance_transaction_data(
                            df_normalized,
                            found_cols['date'],
                            found_cols['debit'],
                            found_cols['credit']
                        )

                        with st.expander("👁️ Предпросмотр обогащенных данных", expanded=False):
                            preview_cols = ['temp_id']
                            if found_cols['date']:
                                preview_cols.append(found_cols['date'])
                            if found_cols['desc']:
                                preview_cols.append(found_cols['desc'])
                            preview_cols.extend(['Transaction_Type', 'Amount_Calculated'])

                            safe_dataframe(
                                enhanced_df[preview_cols].head(20),
                                width='stretch',
                                hide_index=True
                            )

                        if st.button("🚀 Запустить углубленный финансовый анализ", type="primary",
                                     use_container_width=True):
                            if not api_key:
                                st.error("🔑 Введите API ключ в сайдбаре!")
                            elif not biz_context.strip() and not ops_context.strip():
                                st.error("📝 Укажите описание бизнеса или нюансы по операциям для точного анализа!")
                            else:
                                client = OpenAI(api_key=api_key)

                                to_analyze = enhanced_df[['temp_id', found_cols['desc']]].dropna(
                                    subset=[found_cols['desc']])

                                if to_analyze.empty:
                                    st.error("Нет данных для анализа (пустые описания)")
                                else:
                                    if len(to_analyze) > max_transactions:
                                        st.warning(f"Ограничение до {max_transactions} транзакций")
                                        to_analyze = to_analyze.head(max_transactions)
                                        enhanced_df = enhanced_df[enhanced_df['temp_id'].isin(to_analyze['temp_id'])]

                                    progress_bar = st.progress(0)
                                    status_text = st.empty()

                                    answers_str = json.dumps(st.session_state.state.user_answers, ensure_ascii=False)
                                    sys_msg = f"""Ты профессиональный финансовый аналитик в Казахстане.
Твоя задача: классифицировать каждую банковскую операцию в ДВЕ категории (ДДС и ОПиУ) и дать краткий комментарий.

КОНТЕКСТ БИЗНЕСА: {biz_context if biz_context else 'Общая торговая компания.'}
НЮАНСЫ ОПЕРАЦИЙ: {ops_context if ops_context else 'Нет дополнительных нюансов.'}
ОТВЕТЫ НА УТОЧНЯЮЩИЕ ВОПРОСЫ: {answers_str}

СТРОГИЕ ПРАВИЛА:
1. Используй ТОЛЬКО названия из списка ДДС для 'Category_DDS'.
2. Используй ТОЛЬКО названия из списка ОПиУ для 'Category_OPiU'.
3. Предоставь краткое обоснование в 'AI_Comment' (максимум 2 предложения).
4. Если в КОНТЕКСТЕ БИЗНЕСА или НЮАНСАХ ОПЕРАЦИЙ указаны исключения или правила для любых операций — ОБЯЗАТЕЛЬНО применяй эти указания при выборе КАТЕГОРИЙ ДДС и ОПиУ, не только в комментарии.
5. Если операция внутренняя или нерелевантная, используй 'Не учитывается', если это не противоречит контекстам выше.
6. ВСЕГДА возвращай ВАЛИДНЫЙ JSON с ключом 'results' содержащим список объектов.
7. НЕ добавляй никакого дополнительного текста кроме JSON.

ФОРМАТ ОБЪЕКТА (каждый объект должен быть именно в таком формате):
{{
    "temp_id": число,
    "Category_DDS": "Точная строка из списка ДДС",
    "Category_OPiU": "Точная строка из списка ОПиУ",
    "AI_Comment": "Краткое обоснование на русском"
}}

ВАЖНО: temp_id должен совпадать с ID из входных данных."""

                                    ai_results = []
                                    total_tokens = {'prompt': 0, 'completion': 0}

                                    for i in range(0, len(to_analyze), batch_size):
                                        chunk = to_analyze.iloc[i:i + batch_size].to_dict(orient='records')
                                        batch_num = i // batch_size + 1
                                        sent_ids = [int(x['temp_id']) for x in chunk if 'temp_id' in x]

                                        status_text.text(
                                            f"📊 Анализ транзакций {i + 1}-{min(i + batch_size, len(to_analyze))} из {len(to_analyze)}")

                                        try:
                                            try:
                                                response = client.chat.completions.create(
                                                    model=selected_model,
                                                    messages=[
                                                        {"role": "system", "content": sys_msg},
                                                        {"role": "user",
                                                         "content": f"ДАННЫЕ ДЛЯ АНАЛИЗА: {chunk}\n\nСПИСОК ДДС: {json.dumps(DDS_LIST, ensure_ascii=False)}\n\nСПИСОК ОПиУ: {json.dumps(OPIU_LIST, ensure_ascii=False)}"}
                                                    ],
                                                    response_format={"type": "json_object"},
                                                    temperature=1,
                                                    max_completion_tokens=max_completion_tokens,
                                                    seed=12345  # Для стабильности ответов
                                                )
                                            except Exception as e:
                                                msg = str(e)
                                                if "max_tokens" in msg or "model output limit was reached" in msg:
                                                    higher_tokens = min(max_completion_tokens * 2, 8000)
                                                    if higher_tokens > max_completion_tokens:
                                                        response = client.chat.completions.create(
                                                            model=selected_model,
                                                            messages=[
                                                                {"role": "system", "content": sys_msg},
                                                                {"role": "user",
                                                                 "content": f"ДАННЫЕ ДЛЯ АНАЛИЗА: {chunk}\n\nСПИСОК ДДС: {json.dumps(DDS_LIST, ensure_ascii=False)}\n\nСПИСОК ОПиУ: {json.dumps(OPIU_LIST, ensure_ascii=False)}"}
                                                            ],
                                                            response_format={"type": "json_object"},
                                                            temperature=1,
                                                            max_completion_tokens=higher_tokens,
                                                            seed=12345
                                                        )
                                                    else:
                                                        raise
                                                else:
                                                    raise

                                            total_tokens['prompt'] += response.usage.prompt_tokens
                                            total_tokens['completion'] += response.usage.completion_tokens

                                            response_content = response.choices[0].message.content
                                            if not response_content or not response_content.strip():
                                                logger.warning(f"Батч {batch_num}: Пустой ответ от AI, повторяем запрос")
                                                retry_empty_resp = client.chat.completions.create(
                                                    model=selected_model,
                                                    messages=[
                                                        {"role": "system", "content": sys_msg},
                                                        {"role": "user",
                                                         "content": f"ПОВТОР: верни валидный JSON с ключом 'results' для этих транзакций: {chunk}\n\nСПИСОК ДДС: {json.dumps(DDS_LIST, ensure_ascii=False)}\n\nСПИСОК ОПиУ: {json.dumps(OPIU_LIST, ensure_ascii=False)}"}
                                                    ],
                                                    response_format={"type": "json_object"},
                                                    temperature=1,
                                                    max_completion_tokens=2000,
                                                    seed=12345
                                                )
                                                response_content = retry_empty_resp.choices[0].message.content
                                            if not response_content or not response_content.strip():
                                                logger.error(f"Батч {batch_num}: Пустой ответ от AI после повтора")
                                                st.error(f"Пустой ответ от AI в батче {batch_num}. Остановлено.")
                                                raise RuntimeError("Пустой ответ от AI")
                                            response_content = response_content.strip()
                                            # Отладка JSON
                                            is_balanced = debug_ai_response(response_content, batch_num)

                                            logger.info(
                                                f"Батч {batch_num}: Ответ от AI получен ({len(response_content)} символов)")

                                            # Используем улучшенный парсер
                                            batch_data = parse_ai_response_with_repair(response_content, batch_num)

                                            if batch_data is None:
                                                logger.error(f"Батч {batch_num}: Не удалось распарсить ответ AI")
                                                st.warning(
                                                    f"Не удалось обработать ответ AI в батче {batch_num}. Пропускаем.")
                                                continue

                                            # Извлекаем результаты из распарсенных данных
                                            res_list = None
                                            if 'results' in batch_data:
                                                res_list = batch_data['results']
                                            elif 'data' in batch_data:
                                                res_list = batch_data['data']
                                            elif 'transactions' in batch_data:
                                                res_list = batch_data['transactions']
                                            elif isinstance(batch_data, list):
                                                res_list = batch_data
                                            else:
                                                # Ищем любой список в объекте
                                                for key, value in batch_data.items():
                                                    if isinstance(value, list) and len(value) > 0:
                                                        res_list = value
                                                        break

                                                if res_list is None:
                                                    # Если объект имеет нужные поля, помещаем его в список
                                                    if all(k in batch_data for k in
                                                           ['temp_id', 'Category_DDS', 'Category_OPiU', 'AI_Comment']):
                                                        res_list = [batch_data]

                                            if isinstance(res_list, list):
                                                # Проверяем валидность элементов
                                                valid_results = []
                                                for item in res_list:
                                                    if isinstance(item, dict):
                                                        # Пробуем извлечь temp_id, если он записан как ключ-число
                                                        if 'temp_id' not in item:
                                                            for key in list(item.keys()):
                                                                if isinstance(key, str) and key.isdigit():
                                                                    item['temp_id'] = int(key)
                                                                    break

                                                        if 'temp_id' in item and 'Category_DDS' in item and 'Category_OPiU' in item:
                                                            valid_results.append(item)

                                                # Список temp_id, который мы отправляли в этом батче
                                                if valid_results:
                                                    ai_results.extend(valid_results)
                                                    logger.info(
                                                        f"Батч {batch_num}: Добавлено {len(valid_results)} валидных результатов")

                                                    returned_ids = [int(x['temp_id']) for x in valid_results if 'temp_id' in x]
                                                    missing_ids = list(set(sent_ids) - set(returned_ids))

                                                    if missing_ids:
                                                        logger.warning(f"Батч {batch_num}: {len(missing_ids)} транзакций не получили ответ от AI, попытаемся повторно")

                                                        # Попытка повторного запроса для недостающих транзакций (1 попытка)
                                                        retry_chunk = [x for x in chunk if 'temp_id' in x and int(x['temp_id']) in missing_ids]
                                                        try:
                                                            retry_resp = client.chat.completions.create(
                                                                model=selected_model,
                                                                messages=[
                                                                    {"role": "system", "content": sys_msg},
                                                                    {"role": "user", "content": f"ПОВТОРНАЯ ЗАПРОС: пожалуйста, классифицируй эти транзакции и верни JSON 'results' как раньше: {retry_chunk}\n\nСПИСОК ДДС: {json.dumps(DDS_LIST, ensure_ascii=False)}\n\nСПИСОК ОПиУ: {json.dumps(OPIU_LIST, ensure_ascii=False)}"}
                                                                ],
                                                                response_format={"type": "json_object"},
                                                                temperature=1,
                                                                max_completion_tokens=min(max_completion_tokens, 1000),
                                                                seed=12345
                                                            )

                                                            retry_content = retry_resp.choices[0].message.content.strip()
                                                            retry_data = parse_ai_response_with_repair(retry_content, batch_num)

                                                            retry_results = []
                                                            if retry_data is not None:
                                                                if 'results' in retry_data:
                                                                    retry_results = retry_data['results']
                                                                elif isinstance(retry_data, list):
                                                                    retry_results = retry_data

                                                            # Собираем валидные из retry
                                                            retry_valid = []
                                                            for item in retry_results:
                                                                if isinstance(item, dict) and 'temp_id' in item and 'Category_DDS' in item and 'Category_OPiU' in item:
                                                                    retry_valid.append(item)

                                                            if retry_valid:
                                                                ai_results.extend(retry_valid)
                                                                logger.info(f"Батч {batch_num}: После retry добавлено {len(retry_valid)} результатов")

                                                        except Exception as re:
                                                            logger.warning(f"Батч {batch_num}: Повторный запрос не удался: {re}")

                                                        # Обновим missing_ids после retry и автозаполним оставшиеся
                                                        returned_ids = [int(x['temp_id']) for x in ai_results]
                                                        missing_ids = list(set(sent_ids) - set(returned_ids))

                                                        if missing_ids:
                                                            logger.warning(f"Батч {batch_num}: {len(missing_ids)} транзакций остались без ответа, автозаполняем как 'Не учитывается'")
                                                            for mid in missing_ids:
                                                                ai_results.append({
                                                                    'temp_id': mid,
                                                                    'Category_DDS': 'Не учитывается',
                                                                    'Category_OPiU': 'Не учитывается',
                                                                    'AI_Comment': 'Автозаполнение: AI не ответил'
                                                                })

                                                else:
                                                    logger.warning(
                                                        f"Батч {batch_num}: Не найдено валидных результатов в списке")
                                            else:
                                                logger.warning(
                                                    f"Батч {batch_num}: Результат не является списком: {type(res_list)}")

                                        except Exception as e:
                                            logger.error(f"Батч {batch_num}: Ошибка API запроса: {e}")
                                            st.error(f"Ошибка при анализе батча {batch_num}: {str(e)}")
                                            continue

                                        progress_bar.progress(min((i + batch_size) / len(to_analyze), 1.0))

                                    if ai_results:
                                        try:
                                            ai_df = pd.DataFrame(ai_results)
                                            ai_df['temp_id'] = pd.to_numeric(ai_df['temp_id'], errors='coerce').astype('Int64')
                                            ai_df = ai_df.drop_duplicates(subset=['temp_id'], keep='last')
                                            final_df = enhanced_df.merge(ai_df, on='temp_id', how='left')
                                            final_df = validate_ai_categories(final_df)

                                            # Показываем предупреждение, если были автозаполненные записи
                                            auto_filled_count = 0
                                            if 'AI_Comment' in ai_df.columns:
                                                auto_filled_count = ai_df['AI_Comment'].astype(str).str.contains('Автозаполнение', na=False).sum()

                                            # Также считаем записи, где обе категории == 'Не учитывается' и комментарий пустой
                                            if 'Category_DDS' in ai_df.columns and 'Category_OPiU' in ai_df.columns:
                                                auto_filled_count += int(((ai_df['Category_DDS'] == 'Не учитывается') & (ai_df['Category_OPiU'] == 'Не учитывается') & ai_df.get('AI_Comment').isna()).sum())

                                            if auto_filled_count > 0:
                                                st.warning(f"⚠️ {auto_filled_count} транзакций были автозаполнены как 'Не учитывается' из-за отсутствия ответов от AI. Проверьте вручную при необходимости.")

                                            st.session_state.state.final_df = final_df
                                            st.session_state.state.date_col = found_cols['date']
                                            st.session_state.state.column_mapping = found_cols

                                            st.session_state.state.api_cost_estimate = calculate_api_cost(
                                                selected_model,
                                                total_tokens['prompt'],
                                                total_tokens['completion']
                                            )

                                            st.session_state.state.update_stats(final_df)

                                            # Генерируем уточняющие вопросы после анализа
                                            sample = final_df.head(20)[[found_cols['desc'], 'Amount_Calculated']].to_dict(orient='records')
                                            st.session_state.state.clarifying_questions = get_clarifying_questions(
                                                client, selected_model, biz_context, ops_context, sample
                                            )

                                            st.success(
                                                f"✅ Анализ успешно завершен! Обработано {len(ai_results)} транзакций")
                                            st.balloons()

                                            st.markdown("#### 📊 Результаты анализа")
                                            result_cols = []
                                            if 'Category_DDS' in final_df.columns:
                                                result_cols.append('Category_DDS')
                                            if 'Category_OPiU' in final_df.columns:
                                                result_cols.append('Category_OPiU')
                                            if 'AI_Comment' in final_df.columns:
                                                result_cols.append('AI_Comment')
                                            if 'Amount_Calculated' in final_df.columns:
                                                result_cols.append('Amount_Calculated')

                                            if result_cols:
                                                safe_dataframe(
                                                    final_df[result_cols].head(10),
                                                    width='stretch',
                                                    hide_index=True
                                                )

                                            st.markdown(
                                                "[Перейдите к вкладке **'2. Результаты и отчеты'** для скачивания результатов](#)")

                                        except Exception as e:
                                            logger.error(f"Ошибка обработки результатов AI: {e}")
                                            st.error(f"Ошибка обработки результатов: {str(e)}")
                                    else:
                                        st.error("Не удалось получить результаты от AI")
                    else:
                        st.warning("⚠️ Не найдена колонка с описанием транзакций. Необходима ручная настройка.")

                        st.markdown("### 🔧 Ручное назначение колонок")

                        col1, col2, col3, col4 = st.columns(4)

                        with col1:
                            date_options = [None] + df_normalized.columns.tolist()
                            manual_date = st.selectbox("Колонка с датой", date_options)

                        with col2:
                            desc_options = [None] + df_normalized.columns.tolist()
                            manual_desc = st.selectbox("Колонка с описанием", desc_options)

                        with col3:
                            debit_options = [None] + df_normalized.columns.tolist()
                            manual_debit = st.selectbox("Колонка дебета", debit_options)

                        with col4:
                            credit_options = [None] + df_normalized.columns.tolist()
                            manual_credit = st.selectbox("Колонка кредита", credit_options)

                        if st.button("Применить ручные настройки"):
                            if manual_desc:
                                manual_cols = {
                                    'date': manual_date,
                                    'desc': manual_desc,
                                    'debit': manual_debit,
                                    'credit': manual_credit,
                                    'amount': 'Amount_Calculated'
                                }

                                enhanced_df = enhance_transaction_data(
                                    df_normalized,
                                    manual_date,
                                    manual_debit,
                                    manual_credit
                                )

                                st.session_state.state.column_mapping = manual_cols
                                st.success("✅ Ручные настройки применены!")
                                st.rerun()
                else:
                    st.warning("⚠️ Не удалось определить колонки. Проверьте формат файла.")
            else:
                st.error("❌ Не удалось загрузить данные из файлов.")

        except Exception as e:
            logger.error(f"Ошибка обработки файлов: {e}")
            st.error(f"❌ Ошибка при обработке файлов: {str(e)}")

with tab2:
    st.markdown("### 📋 Результаты анализа")

    if st.session_state.state.final_df is not None:
        df = st.session_state.state.final_df

        col1, col2, col3, col4 = st.columns(4)
        with col1:
            st.metric("Всего операций", st.session_state.state.analysis_stats.get('total_transactions', 0))
        with col2:
            total_amount = st.session_state.state.analysis_stats.get('total_amount', 0)
            st.metric("Общая сумма", f"{total_amount:,.0f} ₸")
        with col3:
            rate = st.session_state.state.get_classification_rate()
            st.metric("Классификация", f"{rate:.1f}%")
        with col4:
            st.metric("Стоимость API", f"${st.session_state.state.api_cost_estimate:.4f}")

        st.markdown("#### 📊 Просмотр классифицированных данных")

        col_filter1, col_filter2 = st.columns(2)
        with col_filter1:
            dds_filter = st.multiselect(
                "Фильтр по ДДС",
                options=df['Category_DDS'].unique() if 'Category_DDS' in df.columns else [],
                default=[]
            )
        with col_filter2:
            opiu_filter = st.multiselect(
                "Фильтр по ОПиУ",
                options=df['Category_OPiU'].unique() if 'Category_OPiU' in df.columns else [],
                default=[]
            )

        filtered_df = df.copy()
        if dds_filter and 'Category_DDS' in df.columns:
            filtered_df = filtered_df[filtered_df['Category_DDS'].isin(dds_filter)]
        if opiu_filter and 'Category_OPiU' in df.columns:
            filtered_df = filtered_df[filtered_df['Category_OPiU'].isin(opiu_filter)]

        display_cols = []
        if 'Category_DDS' in filtered_df.columns:
            display_cols.append('Category_DDS')
        if 'Category_OPiU' in filtered_df.columns:
            display_cols.append('Category_OPiU')
        if 'AI_Comment' in filtered_df.columns:
            display_cols.append('AI_Comment')
        if 'Amount_Calculated' in filtered_df.columns:
            display_cols.append('Amount_Calculated')

        if display_cols:
            safe_dataframe(
                filtered_df[display_cols],
                width='stretch',
                hide_index=True,
                column_config={
                    "AI_Comment": st.column_config.TextColumn("Комментарий AI", width="medium"),
                    "Amount_Calculated": st.column_config.NumberColumn("Сумма", format="%.2f ₸")
                }
            )

        st.markdown("---")
        st.markdown("#### 📥 Экспорт данных")

        col_exp1, col_exp2, col_exp3 = st.columns(3)

        with col_exp1:
            excel_buffer = io.BytesIO()
            df.to_excel(excel_buffer, index=False)
            st.download_button(
                "📊 Полные данные (Excel)",
                excel_buffer.getvalue(),
                f"financial_analysis_full_{datetime.now().strftime('%Y%m%d_%H%M')}.xlsx",
                "application/vnd.openxmlformats-officedocument.spreadsheetml.sheet"
            )

        with col_exp2:
            csv_buffer = io.BytesIO()
            df.to_csv(csv_buffer, index=False, encoding='utf-8-sig')
            st.download_button(
                "📄 Данные в CSV",
                csv_buffer.getvalue(),
                f"financial_analysis_{datetime.now().strftime('%Y%m%d_%H%M')}.csv",
                "text/csv"
            )

        with col_exp3:
            if st.button("📋 Сгенерировать отчет", use_container_width=True):
                year = get_year_range(df, st.session_state.state.date_col)
                report = generate_analysis_report(df, year, st.session_state.state.analysis_stats)

                st.download_button(
                    "📑 Скачать отчет (MD)",
                    report,
                    f"financial_report_{datetime.now().strftime('%Y%m%d_%H%M')}.md",
                    "text/markdown"
                )

        st.markdown("---")
        st.markdown("#### 🏦 Формирование финансовых отчетов")

        year = get_year_range(df, st.session_state.state.date_col)
        st.info(f"📅 Данные будут заполнены за период: **{year}**")

        if st.button("🎁 Сформировать архив с отчетами", type="primary", use_container_width=True):
            try:
                with st.spinner("Формирование отчетов..."):
                    if 'Category_DDS' in df.columns and 'Category_OPiU' in df.columns and 'Amount_Calculated' in df.columns:
                        dds_data = fill_excel_template(
                            "templates/template_dds.xlsx",
                            df,
                            'Category_DDS',
                            'Amount_Calculated',
                            17,
                            'D13',
                            year
                        )

                        opiu_data = fill_excel_template(
                            "templates/template_opiu.xlsx",
                            df,
                            'Category_OPiU',
                            'Amount_Calculated',
                            13,
                            'D12',
                            year
                        )

                        zip_buffer = io.BytesIO()
                        with zipfile.ZipFile(zip_buffer, "a", zipfile.ZIP_DEFLATED, False) as zf:
                            zf.writestr(f"Отчет_ДДС_{year}.xlsx", dds_data)
                            zf.writestr(f"Отчет_ОПиУ_{year}.xlsx", opiu_data)
                            readme_content = f"""Финансовые отчеты за период: {year}
Сформировано: {datetime.now().strftime('%Y-%m-%d %H:%M:%S')}
Всего операций: {len(df)}
Общий оборот: {df['Amount_Calculated'].sum():,.2f} ₸
"""
                            zf.writestr("README.txt", readme_content)

                        st.success(f"✅ Отчеты успешно сформированы!")

                        st.download_button(
                            "📦 СКАЧАТЬ ZIP-АРХИВ",
                            zip_buffer.getvalue(),
                            f"Financial_Reports_{year}_{datetime.now().strftime('%Y%m%d')}.zip",
                            "application/zip",
                            use_container_width=True
                        )
                    else:
                        st.error("❌ Не хватает данных для формирования отчетов. Проведите анализ заново.")

            except FileNotFoundError as e:
                st.error(f"❌ Файл шаблона не найден: {e}. Убедитесь, что папка 'templates' существует.")
            except Exception as e:
                logger.error(f"Ошибка формирования отчетов: {e}")
                st.error(f"❌ Ошибка при формировании отчетов: {str(e)}")

    else:
        st.markdown("""
        <div class='info-box'>
        ℹ️ Нет данных для отображения.

        Перейдите во вкладку **"1. Загрузка и анализ"**, загрузите данные и запустите анализ.
        </div>
        """, unsafe_allow_html=True)

with tab3:
    st.markdown("### 📈 Статистика анализа")

    if st.session_state.state.final_df is not None:
        df = st.session_state.state.final_df

        st.markdown("#### 📊 Ключевые показатели")

        metrics_cols = st.columns(4)
        with metrics_cols[0]:
            unique_dds = st.session_state.state.analysis_stats.get('unique_dds_categories', 0)
            st.metric("Уникальных ДДС", unique_dds)
        with metrics_cols[1]:
            unique_opiu = st.session_state.state.analysis_stats.get('unique_opiu_categories', 0)
            st.metric("Уникальных ОПиУ", unique_opiu)
        with metrics_cols[2]:
            classified_rate = st.session_state.state.get_classification_rate()
            st.metric("Успешная классификация", f"{classified_rate:.1f}%")
        with metrics_cols[3]:
            avg_amount = st.session_state.state.analysis_stats.get('avg_transaction', 0)
            st.metric("Средний чек", f"{avg_amount:,.0f} ₸")

        col_viz1, col_viz2 = st.columns(2)

        with col_viz1:
            st.markdown("##### Распределение по ДДС")
            if 'Category_DDS' in df.columns:
                dds_counts = df['Category_DDS'].value_counts()
                if not dds_counts.empty:
                    chart_data = pd.DataFrame({
                        'Категория': dds_counts.index,
                        'Количество': dds_counts.values
                    }).head(10)
                    st.bar_chart(chart_data.set_index('Категория'))

        with col_viz2:
            st.markdown("##### Распределение по ОПиУ")
            if 'Category_OPiU' in df.columns:
                opiu_counts = df['Category_OPiU'].value_counts()
                if not opiu_counts.empty:
                    chart_data = pd.DataFrame({
                        'Категория': opiu_counts.index,
                        'Количество': opiu_counts.values
                    }).head(10)
                    st.bar_chart(chart_data.set_index('Категория'))

        with st.expander("📋 Подробная статистика", expanded=False):
            col_stat1, col_stat2 = st.columns(2)

            with col_stat1:
                st.markdown("**Статистика по суммам:**")
                if 'Amount_Calculated' in df.columns:
                    amount_stats = df['Amount_Calculated'].describe()
                    st.write(amount_stats)

            with col_stat2:
                st.markdown("**Топ транзакций:**")
                if 'Amount_Calculated' in df.columns and st.session_state.state.column_mapping.get('desc'):
                    top_transactions = df.nlargest(5, 'Amount_Calculated')[
                        [st.session_state.state.column_mapping.get('desc'), 'Amount_Calculated', 'Category_DDS']
                    ]
                    safe_dataframe(top_transactions, width='stretch', hide_index=True)

        st.markdown("#### ℹ️ Информация о данных")
        info_cols = st.columns(3)

        with info_cols[0]:
            year_range = get_year_range(df, st.session_state.state.date_col)
            st.markdown(f"**Период данных:**  \n{year_range}")

        with info_cols[1]:
            total_amount = st.session_state.state.analysis_stats.get('total_amount', 0)
            st.markdown(f"**Общий оборот:**  \n{total_amount:,.2f} ₸")

        with info_cols[2]:
            st.markdown(f"**Дата анализа:**  \n{datetime.now().strftime('%Y-%m-%d %H:%M')}")

    else:
        st.markdown("""
        <div class='warning-box'>
        ⚠️ Статистика недоступна.

        Сначала выполните анализ во вкладке "1. Загрузка и анализ".
        </div>
        """, unsafe_allow_html=True)

with tab4:
    st.markdown("### 📝 Расчет налоговой формы 910")

    if st.session_state.state.final_df is not None:
        df = st.session_state.state.final_df

        col_t1, col_t2 = st.columns(2)

        with col_t1:
            st.markdown("#### Параметры ИП")
            period = st.selectbox("Период", ["1 полугодие", "2 полугодие"])
            year_tax = st.number_input("Год", value=2024)
            mzp = st.number_input("МЗП (Минимальная заработная плата)", value=85000)
            employees = st.number_input("Количество сотрудников (среднесписочное)", min_value=0, value=0)

        with col_t2:
            st.markdown("#### Настройки владельца")
            owner_pension = st.checkbox("Уплачивать ОПВ за владельца", value=True)
            owner_social = st.checkbox("Уплачивать СО за владельца", value=True)
            owner_med = st.checkbox("Уплачивать ВОСМС за владельца", value=True)
            owner_income_for_social = st.number_input("Доход для расчета соц. отчислений (не менее 1 МЗП)", value=85000)

        # Расчет дохода
        revenue_mask = df['Category_OPiU'] == "Выручка от реализации товаров, работ и услуг"
        total_revenue = df.loc[revenue_mask, 'Amount_Calculated'].sum()

        st.markdown(f"#### Расчет налогов")

        # 1. ИПН и СН (3% от дохода)
        total_tax_3pct = round(total_revenue * 0.03, 2)
        iit = round(total_tax_3pct / 2, 2) # ИПН (1.5%)
        social_tax_pre = round(total_tax_3pct / 2, 2) # СН (1.5%)

        # 2. Соц платежи за владельца
        owner_opv = round(owner_income_for_social * 0.10, 2) if owner_pension else 0
        owner_so = round(owner_income_for_social * 0.035, 2) if owner_social else 0
        owner_vosms = round(mzp * 1.4 * 0.05, 2) if owner_med else 0 # 5% от 1.4 МЗП

        # СН уменьшается на сумму СО
        social_tax_final = max(0.0, round(social_tax_pre - owner_so, 2))

        st.write(f"**Общий доход:** {total_revenue:,.2f} ₸")

        res_col1, res_col2 = st.columns(2)
        with res_col1:
            st.info(f"**ИПН (101202):** {iit:,.2f} ₸")
            st.info(f"**Социальный налог (103101):** {social_tax_final:,.2f} ₸")
            st.success(f"**ИТОГО Налогов:** {iit + social_tax_final:,.2f} ₸")

        with res_col2:
            st.info(f"**ОПВ за себя:** {owner_opv:,.2f} ₸")
            st.info(f"**СО за себя:** {owner_so:,.2f} ₸")
            st.info(f"**ВОСМС за себя:** {owner_vosms:,.2f} ₸")
            st.success(f"**ИТОГО Соцплатежей:** {owner_opv + owner_so + owner_vosms:,.2f} ₸")

        if st.button("Скачать заполненную форму 910 (Excel)"):
             try:
                 wb = load_workbook("templates/template_910.xlsx")
                 ws = wb.active
                 ws['B2'] = year_tax
                 ws['B3'] = period
                 ws['B4'] = total_revenue
                 ws['B5'] = iit
                 ws['B6'] = social_tax_final
                 ws['B7'] = owner_opv
                 ws['B8'] = owner_so
                 ws['B9'] = owner_vosms

                 out_buffer = io.BytesIO()
                 wb.save(out_buffer)

                 st.download_button(
                     "📥 Нажмите для скачивания Excel",
                     out_buffer.getvalue(),
                     f"Form_910_{year_tax}_{period.replace(' ', '_')}.xlsx",
                     "application/vnd.openxmlformats-officedocument.spreadsheetml.sheet"
                 )
             except Exception as e:
                 st.error(f"Ошибка формирования Excel: {e}")
    else:
        st.markdown("""
        <div class='warning-box'>
        ⚠️ Расчет недоступен.

        Сначала выполните анализ во вкладке "1. Загрузка и анализ".
        </div>
        """, unsafe_allow_html=True)

# --- ФУТЕР ---
st.markdown("---")
st.markdown("""
<div style="text-align: center; color: #6B7280; font-size: 0.9rem;">
<p>AI Фин-Аналитик Pro v2.0 | Профессиональный инструмент для финансового анализа банковских операций</p>
<p>Поддержка: Казахстан 🇰🇿 | Точность классификации: 95%+ (зависит от модели и полноты входных данных)</p>
<p>Разработчик: yensepov@gmail.com</p>
</div>
""", unsafe_allow_html=True)
