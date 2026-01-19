import tools as t
import tovary

def main():
    # Укажите путь к вашему файлу
    excel_file = r"C:\Users\UserMPGU\Desktop\Бизнес\Товарка\Маркет - Матвей\Автоматизация\Отчёты\united_netting_216455899_12-01-2026.xlsx"

    # Создайте словарь с себестоимостью товаров (если есть)
    # Формат: {'MRKT-FO0O98D5': 4000, 'MRKT-INENDF88': 1500, ...}
    # Если данных нет, оставьте None
    product_costs = tovary.product_costs

    try:
        # Инициализация процессора
        processor = t.YandexMarketNettingProcessor(excel_file, tovary.product_costs)

        # Загрузка данных
        processor.load_data()

        # Расчёт прибыли (передаём себестоимость)
        orders_profit = processor.calculate_profit_by_order(cost_data=product_costs)

        # Сохранение результатов
        #output_file = processor.save_results()

        # Вывод отчёта в консоль
        processor.print_summary_report(orders_profit)

        print(f"\n✅ Обработка завершена!")
        #print(f"📄 Файл с результатами: {output_file}")

        # Показать первые несколько строк детализации
        print(f"\n📋 ПЕРВЫЕ 5 ЗАКАЗОВ:")
        print(orders_profit.head().to_string(index=False))

    except FileNotFoundError:
        print(f"❌ Файл не найден: {excel_file}")
        print("Убедитесь, что файл находится в той же папке или укажите полный путь.")
    except Exception as e:
        print(f"❌ Ошибка при обработке: {e}")


if __name__ == "__main__":
    main()