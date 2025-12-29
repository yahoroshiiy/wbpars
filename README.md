# Парсер товаров Wildberries

Парсер для сбора данных о товарах с сайта Wildberries.ru с использованием Selenium.

# Особенности

- Сбор полной информации о товарах
- Фильтрация по заданным критериям
- Сохранение результатов в Excel
- Автоматическое восстановление при сбоях
- Защита от блокировок

# Установка
pip install -r requirements.txt
python parser.py

# Иcпользование
На строке 952 изменяем название товара,которое ищем.
На строке 955 max_pages=1, max_products_per_page=8 изменяем под ваши требования.
На строках 959-965         
        if products_list:
            parser.save_to_xlsx(products_list, "wbcatalog.xlsx")
            print("Сбор данных завершен")
            
            parser.filter_products("wb_catalog.xlsx", "wbfiltered.xlsx")
        else:
            print("Товары не найдены")  
изменяем xlsx под свои названия
фильтрация и все остальное так же по аналогии меняется