import pandas as pd
import numpy as np
from datetime import datetime
import os
import warnings

warnings.filterwarnings('ignore')

def remove_rows_with_string(df, search_string):
    """
    Удаляет строки, содержащие search_string в любом столбце
    """
    # Создаем копию для безопасности
    df_clean = df.copy().dropna(how='all')

    # Создаем пустую маску
    mask = pd.Series(False, index=df_clean.index)

    # Проверяем каждый столбец
    for column in df_clean.columns:
        # Преобразуем все значения в строки и ищем подстроку
        column_mask = df_clean[column].astype(str).str.lower().str.contains(search_string.lower(), na=False)
        mask = mask | column_mask

        # Удаляем строки, где маска = True
        df_clean = df_clean[~mask].reset_index(drop=True)

        return df_clean
class YandexMarketNettingProcessor:
    """Класс для обработки отчётов 'Платёжный поручение' от Яндекс Маркета"""

    def __init__(self, excel_path, costs):
        """
        Инициализация процессора для работы с united netting отчётами

        Args:
            excel_path (str): Путь к Excel файлу отчёта
        """
        self.excel_path = excel_path
        self.df_orders = None  # Основные транзакции (продажи)
        self.df_returns = None  # Возвраты
        self.df_holdings = None  # Удержания
        self.settings = {}
        self.costs = costs

    def load_data(self):
        """Загрузка данных из отчёта"""
        try:
            # Читаем все листы
            xls = pd.ExcelFile(self.excel_path)

            # Извлекаем информацию о платежном поручении
            summary_df = pd.read_excel(self.excel_path, sheet_name='Сводка')

            # Основные транзакции (включая продажи и расходы)
            self.df_orders = pd.read_excel(
                self.excel_path,
                sheet_name='Отчёт о платежном поручении',
                skiprows=1  # Пропускаем заголовок
            )

            print(f"✅ Загружен отчёт: {os.path.basename(self.excel_path)}")
            print(f"📊 Всего строк с транзакциями: {len(self.df_orders)}")
            print(f"📋 Колонки в отчёте: {list(self.df_orders.columns)}")

            # Обработка данных
            self._clean_and_prepare_data()
            self.df_orders = remove_rows_with_string(self.df_orders, "Информация о бизнесе")
            self.df_orders = remove_rows_with_string(self.df_orders, "ID бизнес-аккаунта")


        except Exception as e:
            print(f"❌ Ошибка при загрузке файла: {e}")
            raise


    def _clean_and_prepare_data(self):
        """Очистка и подготовка данных"""

        # 1. Очищаем названия колонок
        self.df_orders.columns = self.df_orders.columns.str.strip()

        # 2. Переименовываем ключевые колонки для удобства
        column_mapping = {
            'Номер заказа или отгрузки': 'order_id',
            'Дата создания заказа': 'order_date',
            'Дата доставки заказа': 'delivery_date',
            'Ваш SKU': 'sku',
            'Название товара': 'product_name',
            'Количество': 'quantity',
            'Сумма транзакции, ₽': 'amount',
            'Источник транзакции': 'transaction_source',
            'Тип заказа': 'order_type',
            'ID магазинов': 'shop_id',
            'Названия магазинов': 'shop_name',
            'Дата транзакции': 'action_date'
        }

        for rus_name, eng_name in column_mapping.items():
            if rus_name in self.df_orders.columns:
                self.df_orders[eng_name] = self.df_orders[rus_name]

        # 3. Преобразуем типы данных
        if 'order_date' in self.df_orders.columns:
            self.df_orders['order_date'] = pd.to_datetime(
                self.df_orders['order_date'],
                format='%d.%m.%Y',
                errors='coerce'
            )

        if 'delivery_date' in self.df_orders.columns:
            self.df_orders['delivery_date'] = pd.to_datetime(
                self.df_orders['delivery_date'],
                format='%d.%m.%Y',
                errors='coerce'
            )

        # 4. Обрабатываем сумму транзакции
        self.df_orders['amount'] = pd.to_numeric(
            self.df_orders['amount'],
            errors='coerce'
        ).fillna(0)

        # 5. Создаем флаги для разных типов транзакций
        self.df_orders['is_sale'] = self.df_orders['transaction_source'] == 'Платёж покупателя'
        self.df_orders['is_expense'] = self.df_orders['transaction_source'] == 'Оплата услуг Яндекс.Маркета'
        self.df_orders['is_return'] = self.df_orders['transaction_source'] == 'Возврат платежа покупателя'
        self.df_orders['is_o_w_r'] = False


    def calculate_profit_by_order(self, cost_data=None, commission_rate=None):
        """
        Расчёт прибыли по каждому заказу

        Args:
            cost_data (dict): Словарь с себестоимостью товаров {sku: cost}
            commission_rate (float): Ставка комиссии (если нужно пересчитать)

        Returns:
            pd.DataFrame: DataFrame с детальным расчётом по заказам
        """

        print("\n📈 Начинаем расчёт прибыли по заказам...")

        # Группируем данные по заказам
        orders_summary = []

        # Получаем уникальные ID заказов
        unique_orders = self.df_orders['order_id'].dropna().unique()

        for order_id in unique_orders:
            if pd.isna(order_id):
                continue

            order_data = self.df_orders[self.df_orders['order_id'] == order_id].copy().reset_index(drop=True)
            #print(order_data)

            #order_info = order_data.iloc[0]
            if not order_data[order_data['is_sale']].empty:
                """print(order_data[order_data['is_sale']].index[0])
                print(order_data[order_data['is_sale']])
                print(order_data)"""
                order_info = order_data.iloc[order_data[order_data['is_sale']].index[0]]
                is_o_w_r = False
            else:
                order_info = order_data.iloc[0]
                #print(order_data['amount'])
                #print(order_info)
                is_o_w_r = True
                #print(order_data)
                #print("\n\n")

            #print(order_data)

            # Расходы (все платежи Яндексу)
            expenses = order_data[order_data['is_expense']]['amount'].sum()

            # Возвраты (если есть)
            returns = order_data[order_data['is_return']]['amount'].sum()

            # Выручка (платежи покупателей)
            revenue = order_data[order_data['is_sale']]['amount'].sum() - abs(returns)

            #if order_data["is_o_w_r"].iloc[0]:
             #   print(expenses)

            # дипсик дичь
            """# Определяем SKU товара
            sku_row = order_data[order_data['product_name'].str.contains('|'.join([
                'Мышь', 'Наушники', 'Зарядный', 'Картридж', 'Стабилизатор', 'Экшн-камера'
            ]), na=False)]

            sku = sku_row['sku'].iloc[0] if len(sku_row) > 0 else None
            product_name = sku_row['product_name'].iloc[0] if len(sku_row) > 0 else 'Неизвестный товар'
            """

            sku = order_data['sku'].iloc[0]
            product_name = order_data['product_name'].iloc[0]
            #-------------------------------------------------------------------

            # Рассчитываем себестоимость
            if (cost_data) and (sku) and (sku in cost_data):
                product_cost = cost_data[sku]
            elif cost_data and isinstance(cost_data, dict) and 'default' in cost_data:
                product_cost = cost_data['default']
                product_cost = 0
            else:
                print("Нет данных по себестоимости или по SKU!")
                product_cost = 0

            # Прибыль
            gross_profit = revenue - abs(expenses) - product_cost * order_info["quantity"]
            net_profit = gross_profit  #* 0.94  # Учитываем налог 6%

            #print(f"{revenue - abs(expenses)} - {product_cost * order_info["quantity"]} = {net_profit}")

            orders_summary.append({
                'order_id': str(int(order_id)) if not pd.isna(order_id) else 'N/A',
                'order_date': order_info.get('order_date', 'N/A'),
                'shop_name': order_info.get('shop_name', 'N/A'),
                'sku': sku if sku else 'N/A',
                'product_name': product_name,
                'revenue': revenue,
                'yandex_expenses': abs(expenses),
                'returns': abs(returns),
                'product_cost': product_cost * order_info.get('quantity'), #ЭТО НАДО ФИКСИТЬ!!!!!!! 2 - 1, а не просто 1 везде
                'gross_profit': gross_profit,
                'is_sale':order_info.get('is_sale'),
                #'tax_6%': gross_profit * 0.06,
                'net_profit': net_profit,
                'is_o_w_r': is_o_w_r
                #'margin_percent': (net_profit / revenue * 100) if revenue > 0 else 0
            })
            """print({
                'order_id': str(int(order_id)) if not pd.isna(order_id) else 'N/A',
                'order_date': order_info.get('order_date', 'N/A'),
                'shop_name': order_info.get('shop_name', 'N/A'),
                'sku': sku if sku else 'N/A',
                'product_name': product_name,
                'revenue': revenue,
                'yandex_expenses': abs(expenses),
                'returns': abs(returns),
                'product_cost': product_cost * order_info.get('quantity'),
                'gross_profit': gross_profit,
                'is_sale':order_info.get('is_sale'),
                #'tax_6%': gross_profit * 0.06,
                'net_profit': net_profit,
                #'margin_percent': (net_profit / revenue * 100) if revenue > 0 else 0
            })"""
            #print(net_profit)

        # Создаём DataFrame
        df_summary = pd.DataFrame(orders_summary)

        # Сортируем по дате
        if 'order_date' in df_summary.columns:
            df_summary = df_summary.sort_values('order_date', ascending=False)

        print(f"✅ Рассчитано {len(df_summary)} заказов")
        return df_summary

    def calculate_expenses_by_category(self):
        """Анализ расходов по категориям"""

        print("\n💰 Анализ расходов по категориям...")

        # Фильтруем только расходы
        expenses_df = self.df_orders[self.df_orders['is_expense']].copy()

        # Определяем категории расходов
        def categorize_expense(product_name):
            product_lower = str(product_name).lower()

            if 'приём платежа' in product_lower:
                return 'Приём платежа'
            elif 'доставка в населённый пункт' in product_lower:
                return 'Доставка до ФО'
            elif 'доставка покупателю' in product_lower:
                return 'Доставка последняя миля'
            elif 'размещение товарных предложений' in product_lower:
                return 'Комиссия размещения'
            elif 'перевод платежа' in product_lower:
                return 'Комиссия перевода'
            elif 'доставка невыкупов' in product_lower:
                return 'Доставка возвратов'
            elif 'отзывы за баллы' in product_lower:
                return 'Отзывы за баллы'
            else:
                return 'Прочие расходы'

        expenses_df['expense_category'] = expenses_df['product_name'].apply(categorize_expense)

        # Группируем по категориям
        expenses_summary = expenses_df.groupby('expense_category').agg({
            'amount': ['sum', 'count'],
            'shop_name': 'first'
        }).round(2)

        # Переименовываем колонки
        expenses_summary.columns = ['total_amount', 'transaction_count', 'shop_name']
        expenses_summary['total_amount'] = abs(expenses_summary['total_amount'])

        print(f"💰 Найдено {len(expenses_df)} транзакций расходов")
        return expenses_summary.sort_values('total_amount', ascending=False)

    def calculate_summary_by_shop(self, df_orders_summary=None):
        """Сводный отчёт по магазинам"""

        if df_orders_summary is None:
            df_orders_summary = self.calculate_profit_by_order(self.costs)

        # Группируем по магазинам
        shop_summary = df_orders_summary.groupby('shop_name').agg({
            'revenue': 'sum',
            'yandex_expenses': 'sum',
            'product_cost': 'sum',
            'net_profit': 'sum',
            'order_id': 'count'
        }).round(2)

        # Переименовываем колонки
        shop_summary = shop_summary.rename(columns={
            'order_id': 'orders_count',
            'yandex_expenses': 'total_expenses'
        })

        # Рассчитываем дополнительные метрики
        shop_summary['average_order'] = (shop_summary['revenue'] / shop_summary['orders_count']).round(2)
        shop_summary['margin_percent'] = (shop_summary['net_profit'] / shop_summary['revenue'] * 100).round(2)
        shop_summary['expenses_percent'] = (shop_summary['total_expenses'] / shop_summary['revenue'] * 100).round(2)

        # Переставляем колонки для удобства
        shop_summary = shop_summary[[
            'orders_count',
            'revenue',
            'average_order',
            'total_expenses',
            'expenses_percent',
            'product_cost',
            'net_profit',
            'margin_percent'
        ]]

        return shop_summary

    def calculate_daily_statistics(self, df_orders_summary=None):
        """Статистика по дням"""

        if df_orders_summary is None:
            df_orders_summary = self.calculate_profit_by_order(self.costs)

        # Убедимся, что есть дата
        if 'order_date' not in df_orders_summary.columns:
            print("⚠️ Нет данных о датах заказов")
            return pd.DataFrame()

        # Группируем по дням
        df_orders_summary['order_date'] = pd.to_datetime(df_orders_summary['order_date'])
        df_orders_summary['date'] = df_orders_summary['order_date'].dt.date

        daily_stats = df_orders_summary.groupby('date').agg({
            'revenue': 'sum',
            'net_profit': 'sum',
            'order_id': 'count'
        }).round(2)

        daily_stats = daily_stats.rename(columns={
            'order_id': 'orders_count'
        })

        daily_stats['average_order'] = (daily_stats['revenue'] / daily_stats['orders_count']).round(2)
        daily_stats['margin_percent'] = (daily_stats['net_profit'] / daily_stats['revenue'] * 100).round(2)

        return daily_stats.sort_index(ascending=False)

    def save_results(self, output_dir='yandex_market_reports'):
        """Сохранение всех результатов в Excel"""

        if not os.path.exists(output_dir):
            os.makedirs(output_dir)

        # Генерируем имя файла с временной меткой
        timestamp = datetime.now().strftime('%Y%m%d_%H%M%S')
        base_name = os.path.basename(self.excel_path).replace('.xlsx', '')
        output_path = os.path.join(output_dir, f'{base_name}_profit_{timestamp}.xlsx')

        # Создаем Excel writer
        with pd.ExcelWriter(output_path, engine='openpyxl') as writer:

            # 1. Детализация по заказам
            orders_detail = self.calculate_profit_by_order(self.costs)
            if not orders_detail.empty:
                orders_detail.to_excel(writer, sheet_name='Прибыль по заказам', index=False)

            # 2. Сводка по магазинам
            shop_summary = self.calculate_summary_by_shop(orders_detail)
            if not shop_summary.empty:
                shop_summary.to_excel(writer, sheet_name='Сводка по магазинам')

            # 3. Расходы по категориям
            expenses_cat = self.calculate_expenses_by_category()
            if not expenses_cat.empty:
                expenses_cat.to_excel(writer, sheet_name='Расходы по категориям')

            # 4. Статистика по дням
            daily_stats = self.calculate_daily_statistics(orders_detail)
            if not daily_stats.empty:
                daily_stats.to_excel(writer, sheet_name='Статистика по дням')

            # 5. Исходные данные (очищенные)
            self.df_orders.to_excel(writer, sheet_name='Исходные данные', index=False)

        print(f"\n💾 Результаты сохранены в файл: {output_path}")
        return output_path

    def print_summary_report(self, orders_detail=None):
        """Вывод сводного отчёта в консоль"""

        print("\n" + "=" * 80)
        print("📊 СВОДНЫЙ ОТЧЕТ ПО ПРИБЫЛИ - YANDEX MARKET")
        print("=" * 80)

        # Основные метрики
        if orders_detail is None:
            orders_detail = self.calculate_profit_by_order(self.costs)

        if not orders_detail.empty:
            total_revenue = orders_detail['revenue'].sum()
            total_expenses = orders_detail['yandex_expenses'].sum()
            total_cost = (orders_detail['product_cost'] * orders_detail['is_sale']).sum()# - orders_detail[orders_detail['returns'] > 0]['product_cost'].sum()
            total_o_w_r = orders_detail[orders_detail['is_o_w_r']]['yandex_expenses'].sum()
            total_profit = orders_detail['net_profit'].sum() - total_o_w_r
            orders_count = len(orders_detail)

            #print(orders_detail)

            print(f"\n📦 ОБЩАЯ СТАТИСТИКА:")
            print(f"   Количество заказов: {orders_count}")
            print(f"   Общая выручка: {total_revenue:,.2f} ₽")
            print(f"   Расходы на Яндекс: {total_expenses:,.2f} ₽")
            print(f"   Сумма выплаты: {total_revenue - total_expenses:,.2f} ₽")
            print(f"   Себестоимость товаров: {total_cost:,.2f} ₽")
            print(f"   Операции без прибыли: {total_o_w_r:,.2f} ₽")
            print(f"   Чистая прибыль: {total_profit:,.2f} ₽")
            print(f"   Рентабельность: {(total_profit / total_revenue * 100):.1f}%")
            print(f"   Средний чек: {(total_revenue / orders_count):,.0f} ₽")

            # По магазинам
            print(f"\n🏪 ПО МАГАЗИНАМ:")
            shop_summary = self.calculate_summary_by_shop(orders_detail)
            for shop, row in shop_summary.iterrows():
                print(f"   {shop}:")
                print(f"     Заказы: {int(row['orders_count'])} | "
                      f"Выручка: {row['revenue']:,.0f} ₽ | "
                      f"Прибыль: {row['net_profit']:,.0f} ₽ | "
                      f"Маржа: {row['margin_percent']:.1f}%")

            # Расходы по категориям
            print(f"\n💰 СТРУКТУРА РАСХОДОВ:")
            expenses_cat = self.calculate_expenses_by_category()
            for category, row in expenses_cat.iterrows():
                print(f"   {category}: {row['total_amount']:,.2f} ₽ ({row['transaction_count']} транз.)")

            # Топ-5 товаров по прибыли
            print(f"\n🏆 ТОП-5 ТОВАРОВ ПО ПРИБЫЛИ:")
            top_products = orders_detail.groupby('product_name').agg({
                'net_profit': 'sum',
                'revenue': 'sum',
                'order_id': 'count'
            }).round(2)
            top_products = top_products.rename(columns={'order_id': 'orders_count'})
            top_products = top_products.sort_values('net_profit', ascending=False).head(5)

            for idx, (product, row) in enumerate(top_products.iterrows(), 1):
                print(f"   {idx}. {product[:50]}...")
                print(f"      Прибыль: {row['net_profit']:,.0f} ₽ | "
                      f"Заказов: {int(row['orders_count'])} | "
                      f"Выручка: {row['revenue']:,.0f} ₽")

        print("\n" + "=" * 80)
