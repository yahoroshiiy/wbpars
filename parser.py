import time
import random
import json
import urllib.parse
import re
import os
from selenium import webdriver
from selenium.webdriver.common.by import By
from selenium.webdriver.support.ui import WebDriverWait
from selenium.webdriver.support import expected_conditions as EC
from selenium.webdriver.edge.options import Options as EdgeOptions
from selenium.webdriver.chrome.options import Options as ChromeOptions
from selenium.webdriver.chrome.service import Service as ChromeService
from selenium.common.exceptions import (
    InvalidSessionIdException, 
    WebDriverException, 
    TimeoutException,
    NoSuchElementException
)
from webdriver_manager.chrome import ChromeDriverManager
from openpyxl import Workbook
from openpyxl.styles import Font, Alignment


class WildberriesParser:
    def __init__(self, headless=False):
        self.base_url = "https://www.wildberries.ru"
        self.headless = headless
        self.driver = None
        self._setup_driver()
    
    def __enter__(self):
        return self
    
    def __exit__(self, exc_type, exc_val, exc_tb):
        if self.driver:
            try:
                self.driver.quit()
            except:
                pass

    def _setup_driver(self):
        driver_created = False
        
        try:
            chrome_options = ChromeOptions()
            if self.headless:
                chrome_options.add_argument("--headless")
            
            chrome_options.add_argument("--disable-blink-features=AutomationControlled")
            chrome_options.add_experimental_option("excludeSwitches", ["enable-automation"])
            chrome_options.add_experimental_option('useAutomationExtension', False)
            chrome_options.add_argument("--user-agent=Mozilla/5.0 (Windows NT 10.0; Win64; x64) AppleWebKit/537.36")
            chrome_options.add_argument("--no-sandbox")
            chrome_options.add_argument("--disable-dev-shm-usage")
            chrome_options.add_argument("--disable-gpu")
            
            service = ChromeService(ChromeDriverManager().install())
            self.driver = webdriver.Chrome(service=service, options=chrome_options)
            driver_created = True
            print("Браузер Chrome успешно запущен")
        except Exception as e:
            print(f"Не удалось запустить Chrome: {e}")
            return
        
        if not driver_created:
            raise Exception("Не удалось запустить браузер. Установите Chrome.")
        
        self.driver.execute_script("Object.defineProperty(navigator, 'webdriver', {get: () => undefined})")
        self.driver.set_window_size(1920, 1080)
        self.driver.set_page_load_timeout(30)
        self.driver.set_script_timeout(30)
    
    def _check_session(self):
        try:
            self.driver.current_url
            return True
        except (InvalidSessionIdException, WebDriverException):
            return False
    
    def _reconnect_driver(self):
        print("Восстановление соединения с браузером...")
        try:
            if self.driver:
                self.driver.quit()
        except:
            pass
        
        time.sleep(2)
        self._setup_driver()
        print("Соединение восстановлено")

    def get_products_from_page(self, query, page):
        max_retries = 3
        
        for retry in range(max_retries):
            try:
                if not self._check_session():
                    print(f"Потеряно соединение, попытка {retry+1}/{max_retries}...")
                    self._reconnect_driver()
                    if retry < max_retries - 1:
                        continue
                    else:
                        print("Не удалось восстановить соединение")
                        return []
                
                encoded_query = urllib.parse.quote(query)
                search_url = f"{self.base_url}/catalog/0/search.aspx?search={encoded_query}&page={page}"
                
                print(f"Загружаем страницу поиска: {search_url}")
                
                try:
                    self.driver.get(search_url)
                except TimeoutException:
                    print("Страница загружается дольше обычного...")
                
                time.sleep(random.uniform(2, 4))
                
                try:
                    WebDriverWait(self.driver, 8).until(
                        EC.presence_of_element_located((By.CLASS_NAME, "product-card"))
                    )
                    print("Товары обнаружены на странице")
                except TimeoutException:
                    print("Товары не найдены, пробуем альтернативный поиск...")
                    try:
                        WebDriverWait(self.driver, 4).until(
                            EC.presence_of_element_located((By.CSS_SELECTOR, "[data-card-index]"))
                        )
                        print("Товары найдены другим способом")
                    except:
                        pass
                
                time.sleep(1)
                
                products = []
                
                try:
                    state = self.driver.execute_script("""
                        try {
                            return window.__STATE__;
                        } catch(e) {
                            return null;
                        }
                    """)
                    
                    if state and isinstance(state, dict):
                        for key, value in state.items():
                            if isinstance(value, dict) and "products" in value:
                                products = value["products"]
                                if products:
                                    print(f"Найдено товаров в данных страницы: {len(products)}")
                                    break
                except:
                    pass
                
                if not products:
                    card_selectors = [
                        "[data-card-index]",
                        ".product-card",
                        "article[data-nm-id]",
                        ".product-card__wrapper"
                    ]
                    
                    cards = []
                    for selector in card_selectors:
                        try:
                            found_cards = self.driver.find_elements(By.CSS_SELECTOR, selector)
                            if found_cards and len(found_cards) > 0:
                                cards = found_cards
                                print(f"Найдено карточек товаров: {len(cards)}")
                                break
                        except:
                            continue
                    
                    if not cards:
                        print("Карточки товаров не найдены")
                        return []
                    
                    max_cards_to_parse = min(len(cards), 25)
                    
                    for i, card in enumerate(cards[:max_cards_to_parse]):
                        try:
                            product_data = {}
                            
                            product_id = (
                                card.get_attribute("data-nm-id") or
                                card.get_attribute("data-card-index") or
                                card.get_attribute("id")
                            )
                            
                            if not product_id:
                                try:
                                    link = card.find_element(By.CSS_SELECTOR, "a[href*='/catalog/']")
                                    href = link.get_attribute("href")
                                    match = re.search(r'/catalog/(\d+)/', href)
                                    if match:
                                        product_id = match.group(1)
                                except:
                                    continue
                            
                            if not product_id:
                                continue
                            
                            product_data["id"] = str(product_id).strip()
                            product_data["nmId"] = product_data["id"]
                            
                            name_selectors = [
                                ".product-card__name",
                                "a.product-card__name",
                                "h3.product-card__name"
                            ]
                            
                            for selector in name_selectors:
                                try:
                                    name_elem = card.find_element(By.CSS_SELECTOR, selector)
                                    name_text = name_elem.text.strip()
                                    if name_text and len(name_text) > 3:
                                        product_data["name"] = name_text
                                        break
                                except:
                                    continue
                            
                            if "name" not in product_data:
                                product_data["name"] = ""
                            
                            price_selectors = [".price", ".product-card__price"]
                            product_data["price"] = None
                            for selector in price_selectors:
                                try:
                                    price_elem = card.find_element(By.CSS_SELECTOR, selector)
                                    price_text = price_elem.text.strip()
                                    m = re.search(r'(\d[\d\s]{2,})\s*₽', price_text)
                                    if m:
                                        product_data["price"] = float(m.group(1).replace(" ", ""))
                                        break
                                except:
                                    continue
                            
                            rating_selectors = ["[class*='rating__value']", "[class*='product-rating']"]
                            product_data["rating"] = None
                            for selector in rating_selectors:
                                try:
                                    rating_elem = card.find_element(By.CSS_SELECTOR, selector)
                                    rating_text = rating_elem.text or rating_elem.get_attribute("data-rating") or ""
                                    
                                    if rating_text:
                                        rating_match = re.search(r'(\d+[.,]\d+)', str(rating_text).replace(',', '.'))
                                        if rating_match:
                                            val = float(rating_match.group(1))
                                            if val > 5 and val <= 10:
                                                val = val / 2
                                            elif val > 10:
                                                val = val / 10
                                            if 0 <= val <= 5:
                                                product_data["rating"] = val
                                                break
                                except:
                                    continue
                            
                            feedback_selectors = ["[class*='feedback__count']", "[class*='review__count']"]
                            product_data["feedbacks"] = None
                            for selector in feedback_selectors:
                                try:
                                    reviews_elem = card.find_element(By.CSS_SELECTOR, selector)
                                    reviews_text = reviews_elem.text or reviews_elem.get_attribute("data-feedback-count") or ""
                                    
                                    if reviews_text:
                                        reviews_match = re.search(r'(\d+)', str(reviews_text))
                                        if reviews_match:
                                            product_data["feedbacks"] = int(reviews_match.group(1))
                                            break
                                except:
                                    continue
                            
                            product_data["country"] = ""
                            
                            products.append(product_data)
                        except Exception as e:
                            if i < 3:
                                print(f"Проблема с карточкой {i+1}: {e}")
                            continue
                    
                    print(f"Обработано карточек товаров: {len(products)}")
                
                return products
                
            except (InvalidSessionIdException, WebDriverException) as e:
                print(f"Проблема с браузером: {e}")
                if retry < max_retries - 1:
                    print(f"Попытка восстановления {retry+1}/{max_retries}...")
                    self._reconnect_driver()
                    time.sleep(2)
                    continue
                else:
                    print("Не удалось восстановить работу")
                    return []
            except Exception as e:
                print(f"Ошибка при поиске товаров: {e}")
                if retry < max_retries - 1:
                    print(f"Повторная попытка {retry+1}/{max_retries}...")
                    time.sleep(2)
                    continue
                else:
                    return []

    def get_product_details(self, product_id):
        max_retries = 2
        
        for retry_count in range(max_retries):
            try:
                if not self._check_session():
                    print(f"Потеряно соединение для товара {product_id}")
                    self._reconnect_driver()
                    if retry_count < max_retries - 1:
                        continue
                    else:
                        return None
                
                product_url = f"{self.base_url}/catalog/{product_id}/detail.aspx"
                print(f"Загружаем страницу товара: {product_id}")
                
                try:
                    self.driver.get(product_url)
                except TimeoutException:
                    print(f"Товар {product_id} загружается медленно...")
                
                time.sleep(1.5)
                
                product_data = {}
                product_data["url"] = self.driver.current_url
                product_data["article"] = product_id
                
                name_selectors = ["h1", "h1[class*='name']", "h1[class*='title']"]
                product_data["name"] = None
                
                for selector in name_selectors:
                    try:
                        name_elem = self.driver.find_element(By.CSS_SELECTOR, selector)
                        name_text = name_elem.text.strip()
                        if name_text and len(name_text) > 3:
                            product_data["name"] = name_text
                            break
                    except:
                        continue
                
                if not product_data["name"]:
                    product_data["name"] = f"Товар {product_id}"
                
                product_data["price"] = None
                try:
                    price_elements = self.driver.find_elements(By.CSS_SELECTOR, "[class*='price']")
                    prices = []
                    for el in price_elements:
                        try:
                            txt = el.text.strip()
                            m = re.search(r'(\d[\d\s]{2,})\s*₽', txt)
                            if m:
                                price = float(m.group(1).replace(" ", ""))
                                prices.append(price)
                        except:
                            continue
                    if prices:
                        product_data["price"] = max(prices)
                except:
                    pass
                
                product_data["description"] = ""
                try:
                    desc_selectors = ["[class*='description']", ".product-description"]
                    for selector in desc_selectors:
                        try:
                            desc_elem = self.driver.find_element(By.CSS_SELECTOR, selector)
                            desc_text = desc_elem.text.strip()
                            if desc_text and len(desc_text) > 10:
                                desc_text = re.sub(r'<[^>]+>', '', desc_text)
                                desc_text = re.sub(r'\s+', ' ', desc_text).strip()
                                product_data["description"] = desc_text[:1500]
                                break
                        except:
                            continue
                except:
                    pass
                
                images = []
                try:
                    img_selectors = ["img[src*='images.wbstatic.net']", "img[src*='wbstatic.net']"]
                    for selector in img_selectors:
                        try:
                            img_elements = self.driver.find_elements(By.CSS_SELECTOR, selector)
                            for img in img_elements[:8]:
                                src = img.get_attribute("src") or img.get_attribute("data-src")
                                if src:
                                    if src.startswith("//"):
                                        src = "https:" + src
                                    elif src.startswith("/"):
                                        src = "https://www.wildberries.ru" + src
                                    if src not in images:
                                        images.append(src)
                        except:
                            continue
                except:
                    pass
                
                product_data["images"] = ", ".join(images) if images else ""
                
                characteristics = []
                try:
                    char_selectors = [".product-params__item", "[class*='product-params']"]
                    for selector in char_selectors:
                        try:
                            char_elements = self.driver.find_elements(By.CSS_SELECTOR, selector)
                            for elem in char_elements[:30]:
                                try:
                                    text = elem.text.strip()
                                    if ":" in text:
                                        parts = text.split(":", 1)
                                        if len(parts) == 2:
                                            name = parts[0].strip()
                                            value = parts[1].strip()
                                            if name and value:
                                                is_duplicate = False
                                                for existing in characteristics:
                                                    if existing["name"].lower() == name.lower():
                                                        is_duplicate = True
                                                        break
                                                if not is_duplicate:
                                                    characteristics.append({"name": name, "value": value})
                                except:
                                    continue
                        except:
                            continue
                except:
                    pass
                
                if characteristics:
                    product_data["characteristics"] = json.dumps(characteristics[:20], ensure_ascii=False)
                else:
                    product_data["characteristics"] = ""
                
                product_data["country"] = None
                try:
                    for item in characteristics:
                        char_name = item["name"].lower()
                        if "страна" in char_name:
                            product_data["country"] = item["value"]
                            break
                    
                    if not product_data["country"]:
                        country_selectors = ["[class*='country']", "[data-country]"]
                        for selector in country_selectors:
                            try:
                                country_elem = self.driver.find_element(By.CSS_SELECTOR, selector)
                                country_text = country_elem.text.strip()
                                if country_text:
                                    product_data["country"] = country_text
                                    break
                            except:
                                continue
                except:
                    pass
                
                product_data["seller_name"] = None
                product_data["seller_url"] = None
                try:
                    seller_selectors = ["a[href*='/seller/']", "[class*='seller']"]
                    for selector in seller_selectors:
                        try:
                            seller_elements = self.driver.find_elements(By.CSS_SELECTOR, selector)
                            for elem in seller_elements[:3]:
                                try:
                                    if selector.startswith("a"):
                                        href = elem.get_attribute("href")
                                        if href and "/seller/" in href:
                                            product_data["seller_url"] = href
                                            product_data["seller_name"] = elem.text.strip() or None
                                            break
                                    else:
                                        text = elem.text.strip()
                                        if text and len(text) > 2:
                                            product_data["seller_name"] = text
                                except:
                                    continue
                            if product_data["seller_name"] or product_data["seller_url"]:
                                break
                        except:
                            continue
                except:
                    pass
                
                product_data["sizes"] = None
                try:
                    size_selectors = ["[class*='size']", "[data-size]"]
                    sizes_found = []
                    for selector in size_selectors:
                        try:
                            size_elements = self.driver.find_elements(By.CSS_SELECTOR, selector)
                            for elem in size_elements[:15]:
                                try:
                                    size_text = elem.text.strip()
                                    if size_text and re.match(r'^(?:\d{2,3}|XS|S|M|L|XL|XXL|XXXL)$', size_text, re.IGNORECASE):
                                        if size_text not in sizes_found:
                                            sizes_found.append(size_text)
                                except:
                                    continue
                        except:
                            continue
                    
                    if sizes_found:
                        product_data["sizes"] = ", ".join(sizes_found[:10])
                except:
                    pass
                
                product_data["quantity"] = None
                try:
                    page_text = self.driver.find_element(By.TAG_NAME, "body").text
                    quantity_patterns = [
                        r'в\s+наличии[:\s]*(\d+)',
                        r'остаток[ов]*[:\s]*(\d+)',
                        r'(\d+)\s*шт',
                        r'количество[:\s]*(\d+)'
                    ]
                    
                    for pattern in quantity_patterns:
                        matches = re.findall(pattern, page_text, re.IGNORECASE)
                        for match in matches:
                            try:
                                val = int(match)
                                if val >= 0:
                                    product_data["quantity"] = val
                                    break
                            except:
                                pass
                        if product_data["quantity"] is not None:
                            break
                except:
                    pass
                
                product_data["rating"] = None
                try:
                    rating_selectors = [
                        "[class*='rating__value']",
                        "[class*='product-rating']",
                        "[data-rating]"
                    ]
                    
                    for selector in rating_selectors:
                        try:
                            rating_elem = self.driver.find_element(By.CSS_SELECTOR, selector)
                            rating_text = rating_elem.get_attribute("data-rating") or rating_elem.text or ""
                            
                            if rating_text:
                                rating_match = re.search(r'(\d+[.,]\d+)', str(rating_text).replace(',', '.'))
                                if rating_match:
                                    val = float(rating_match.group(1))
                                    if val > 5 and val <= 10:
                                        val = val / 2
                                    elif val > 10:
                                        val = val / 10
                                    if 0 <= val <= 5:
                                        product_data["rating"] = round(val, 1)
                                        break
                        except:
                            continue
                except:
                    pass
                
                product_data["feedbacks"] = None
                try:
                    feedback_selectors = [
                        "[class*='feedback__count']",
                        "[class*='review__count']"
                    ]
                    
                    for selector in feedback_selectors:
                        try:
                            feedback_elem = self.driver.find_element(By.CSS_SELECTOR, selector)
                            feedback_text = feedback_elem.get_attribute("data-feedback-count") or feedback_elem.text or ""
                            
                            if feedback_text:
                                feedback_match = re.search(r'(\d+)', str(feedback_text))
                                if feedback_match:
                                    product_data["feedbacks"] = int(feedback_match.group(1))
                                    break
                        except:
                            continue
                except:
                    pass
                
                product_data["link"] = product_data.get("url", product_url)
                product_data["seller_link"] = product_data.get("seller_url", None)
                product_data["stock"] = product_data.get("quantity", None)
                product_data["reviews"] = product_data.get("feedbacks", None)
                
                time.sleep(random.uniform(1, 2))
                print(f"Товар {product_id} успешно обработан")
                return product_data
                
            except (InvalidSessionIdException, WebDriverException) as e:
                print(f"Проблема с браузером для товара {product_id}: {e}")
                if retry_count < max_retries - 1:
                    print(f"Повторная попытка {retry_count + 1}/{max_retries}...")
                    self._reconnect_driver()
                    time.sleep(2)
                    continue
                else:
                    print(f"Не удалось обработать товар {product_id}")
                    return None
            except Exception as e:
                print(f"Ошибка при обработке товара {product_id}: {e}")
                if retry_count < max_retries - 1:
                    print(f"Повторная попытка {retry_count + 1}/{max_retries}...")
                    time.sleep(2)
                    continue
                else:
                    return None
        
        return None

    def parse_all_products(self, query, max_pages=1, max_products_per_page=10):
        all_products = []
        
        try:
            print("Начинаем работу...")
            self.driver.get(self.base_url)
            time.sleep(random.uniform(1, 2))
            
            for page in range(1, max_pages + 1):
                print(f"\nОбрабатываем страницу {page}...")
                
                products = self.get_products_from_page(query, page)
                print(f"Найдено товаров на странице: {len(products) if products else 0}")
                
                if not products:
                    print("Товары не найдены, завершаем")
                    break
                
                products_to_parse = products[:max_products_per_page]
                print(f"Будет обработано товаров: {len(products_to_parse)}")
                
                for idx, p in enumerate(products_to_parse, 1):
                    product_id = None
                    if isinstance(p, dict):
                        product_id = p.get("id") or p.get("nmId") or p.get("nm_id")
                        if product_id:
                            product_id = str(product_id).strip()
                    elif isinstance(p, (int, str)):
                        product_id = str(p).strip()
                    
                    if not product_id or product_id == "None" or product_id == "":
                        print(f"Пропускаем товар {idx}: нет ID")
                        continue
                    
                    print(f"\n[{idx}/{len(products_to_parse)}] Обрабатываем товар {product_id}...")
                    
                    start_time = time.time()
                    product_details = self.get_product_details(product_id)
                    elapsed_time = time.time() - start_time
                    
                    if elapsed_time > 30:
                        print(f"Внимание: обработка заняла {elapsed_time:.1f} секунд")
                    
                    if product_details:
                        all_products.append(product_details)
                        
                        if len(all_products) % 3 == 0:
                            print(f"Промежуточный результат: {len(all_products)} товаров")
                    else:
                        print(f"Не удалось обработать товар {product_id}")
                
                if page < max_pages:
                    time.sleep(random.uniform(2, 3))
                    
        except Exception as e:
            print(f"Критическая ошибка: {e}")
        
        return all_products
    
    def save_to_xlsx(self, products, filename="wb_catalog.xlsx"):
        if not products:
            print("Нет данных для сохранения")
            return
        
        wb = Workbook()
        ws = wb.active
        ws.title = "Товары"
        
        headers = [
            "Ссылка на товар",
            "Артикул",
            "Название",
            "Цена",
            "Описание",
            "Ссылки на изображения",
            "Характеристики",
            "Название селлера",
            "Ссылка на селлера",
            "Размеры",
            "Остатки",
            "Рейтинг",
            "Количество отзывов",
            "Страна производства"
        ]
        ws.append(headers)
        
        for cell in ws[1]:
            cell.font = Font(bold=True)
            cell.alignment = Alignment(horizontal="center", vertical="center", wrap_text=True)

        for p in products:
            name = p.get("name", "")
            if name:
                name = str(name).strip()
                name = re.sub(r'[\x00-\x08\x0B-\x0C\x0E-\x1F]', '', name)
            
            characteristics_text = ""
            try:
                char_json = p.get("characteristics") or ""
                if char_json and isinstance(char_json, str) and char_json.strip().startswith("["):
                    char_list = json.loads(char_json)
                    if isinstance(char_list, list) and len(char_list) > 0:
                        char_parts = []
                        for item in char_list[:15]:
                            if isinstance(item, dict):
                                item_name = item.get("name", "")
                                item_value = item.get("value", "")
                                if item_name and item_value:
                                    char_parts.append(f"{item_name}: {item_value}")
                        characteristics_text = " | ".join(char_parts)
                elif char_json:
                    characteristics_text = str(char_json)[:800]
            except:
                characteristics_text = str(p.get("characteristics") or "")[:800]
            
            rating = p.get("rating")
            if rating is not None:
                try:
                    rating = float(rating)
                    if rating == int(rating):
                        rating = int(rating)
                    else:
                        rating = round(rating, 1)
                except:
                    rating = ""
            else:
                rating = ""
            
            ws.append([
                p.get("link") or "",
                p.get("article") or "",
                name,
                p.get("price") if p.get("price") is not None else "",
                str(p.get("description") or "")[:800],
                p.get("images") or "",
                characteristics_text,
                p.get("seller_name") or "",
                p.get("seller_link") or "",
                p.get("sizes") or "",
                p.get("stock") if p.get("stock") is not None else "",
                rating,
                p.get("reviews") if p.get("reviews") is not None else "",
                p.get("country") or ""
            ])

        for col in ws.columns:
            max_length = 0
            col_letter = col[0].column_letter
            for cell in col:
                try:
                    cell_value = str(cell.value) if cell.value is not None else ""
                    if len(cell_value) > max_length:
                        max_length = len(cell_value)
                except:
                    pass
            adjusted_width = min(max_length + 2, 50)
            ws.column_dimensions[col_letter].width = adjusted_width
        
        try:
            wb.save(filename)
            print(f"Данные сохранены в файл: {filename}")
        except Exception as e:
            print(f"Ошибка при сохранении файла: {e}")

    def filter_products(self, input_file="wb_catalog.xlsx", output_file="wb_filtered.xlsx"):
        from openpyxl import load_workbook, Workbook
        from openpyxl.styles import Font, Alignment
        
        def to_float(value, default=None):
            if value is None:
                return default
            if isinstance(value, (int, float)):
                return float(value)
            
            text = str(value).strip()
            if not text:
                return default
            
            text = text.replace('\u00a0', ' ')
            text = text.replace(' ', '')
            text = text.replace(',', '.')
            text = re.sub(r'[^0-9.\-]', '', text)
            
            if text in ('', '.', '-', '-.'):
                return default
            
            try:
                return float(text)
            except ValueError:
                return default

        def normalize_header(header):
            return str(header).strip().lower() if header is not None else ""

        if not os.path.exists(input_file):
            print(f"Файл не найден: {input_file}")
            return

        print("\n" + "="*50)
        print("Фильтрация товаров...")
        print("="*50)

        wb = load_workbook(input_file, data_only=True)
        ws = wb.active

        if ws.max_row < 2:
            print(f"Файл пустой: {input_file}")
            return

        raw_headers = [cell.value for cell in ws[1]]
        headers = [normalize_header(h) for h in raw_headers]
        
        print(f"Колонок: {len(headers)}")
        print(f"Товаров: {ws.max_row - 1}")

        column_positions = {}
        search_patterns = {
            'Цена': ['цена', 'price'],
            'Рейтинг': ['рейтинг', 'rating'],
            'Страна': ['страна производства', 'страна', 'country'],
        }

        for key, patterns in search_patterns.items():
            found = None
            for pattern in patterns:
                if pattern in headers:
                    found = headers.index(pattern)
                    break
            if found is None:
                print(f"Колонка '{key}' не найдена")
                column_positions[key] = -1
            else:
                column_positions[key] = found
                print(f"Колонка '{key}' найдена")

        price_idx = column_positions.get('Цена', -1)
        rating_idx = column_positions.get('Рейтинг', -1)
        country_idx = column_positions.get('Страна', -1)

        def check_country(country_value):
            if not country_value:
                return False
            
            text = str(country_value).strip().lower()
            russia_patterns = [
                "россия", "рф", "russia", "russian", 
                "russian federation", "ru", "rossiya"
            ]
            
            for pattern in russia_patterns:
                if pattern in text:
                    return True
            
            return False

        filtered_data = [raw_headers]
        total_count = 0
        rejected = {"rating": 0, "price": 0, "country": 0}

        for row in ws.iter_rows(min_row=2, values_only=True):
            total_count += 1

            price = to_float(row[price_idx] if price_idx >= 0 else None)
            rating = to_float(row[rating_idx] if rating_idx >= 0 else None)
            country = row[country_idx] if country_idx >= 0 else None

            if rating is None or rating < 4.5:
                rejected["rating"] += 1
                continue

            if price is None or price > 10000:
                rejected["price"] += 1
                continue
            
            if not check_country(country):
                rejected["country"] += 1
                continue
            
            filtered_data.append(list(row))

        if len(filtered_data) <= 1:
            print("\n" + "="*50)
            print("Нет товаров, соответствующих критериям!")
            print("="*50)
            print("Критерии отбора:")
            print("  - Рейтинг от 4.5")
            print("  - Цена до 10000 руб.")
            print("  - Страна: Россия")
            print("="*50)
            return

        new_wb = Workbook()
        new_ws = new_wb.active
        new_ws.title = "Отфильтрованные товары"

        for row in filtered_data:
            new_ws.append(row)

        for cell in new_ws[1]:
            cell.font = Font(bold=True)
            cell.alignment = Alignment(horizontal='center', vertical='center', wrap_text=True)

        for column in new_ws.columns:
            max_len = 0
            col_letter = column[0].column_letter
            for cell in column:
                if cell.value is None:
                    continue
                max_len = max(max_len, len(str(cell.value)))
            new_ws.column_dimensions[col_letter].width = min(max_len + 2, 50)

        try:
            new_wb.save(output_file)
            print(f"Результат сохранен: {output_file}")
        except Exception as e:
            print(f"Проблема при сохранении: {e}")
            return

        print("\n" + "="*50)
        print("Итоги фильтрации:")
        print("="*50)
        print(f"Всего товаров: {total_count}")
        print(f"Отклонено по рейтингу: {rejected['rating']}")
        print(f"Отклонено по цене: {rejected['price']}")
        print(f"Отклонено по стране: {rejected['country']}")
        print(f"Одобрено товаров: {len(filtered_data) - 1}")
        print(f"Файл с результатами: {output_file}")
        print("="*50 + "\n")


if __name__ == "__main__":
    with WildberriesParser(headless=False) as parser:
        search_query = "пальто из натуральной шерсти"
        
        print("Начинаем сбор данных...")
        products_list = parser.parse_all_products(search_query, max_pages=1, max_products_per_page=8)
        
        print(f"\nСобрано товаров: {len(products_list)}")
        
        if products_list:
            parser.save_to_xlsx(products_list, "wbcatalog.xlsx")
            print("Сбор данных завершен")
            
            parser.filter_products("wb_catalog.xlsx", "wbfiltered.xlsx")
        else:
            print("Товары не найдены")