import requests
from urllib.parse import quote
import time
from schema import Product
from urllib.parse import urlparse
from tqdm import tqdm
from openpyxl import Workbook

def build_card_url(product_id: int, basket_num: int) -> str:
    vol = product_id // 100000
    part = product_id // 1000

    return (
        f"https://spb-basket-cdn-{basket_num:02d}.geobasket.ru/"
        f"vol{vol}/part{part}/{product_id}/info/ru/card.json"
    )
def fetch_card_json(url: int) -> dict:
    headers = {
        "User-Agent": "Mozilla/5.0",
        "Accept": "application/json, text/plain, */*",
        "Referer": "https://www.wildberries.ru/",
    }

    response = requests.get(url, headers=headers, timeout=30)
    response.raise_for_status()
    return response.json()

def fetch_wb_search(query: str, page: int, retries: int = 5) -> dict:
    url = "https://search.wb.ru/exactmatch/ru/common/v18/search"

    params = {
        "appType": 1,
        "curr": "rub",
        "dest": -1257786,
        "lang": "ru",
        "page": page,
        "query": query,
        "resultset": "catalog",
        "sort": "popular",
        "spp": 30,
        "suppressSpellcheck": "false",
    }

    headers = {
        "Referer": f"https://www.wildberries.ru/catalog/0/search.aspx?search={quote(query)}",
        "User-Agent": (
            "Mozilla/5.0 (Windows NT 10.0; Win64; x64) "
            "AppleWebKit/537.36 (KHTML, like Gecko) "
            "Chrome/145.0.0.0 Safari/537.36"
        ),
    }

    session = requests.Session()

    for attempt in range(1, retries + 1):
        try:
            response = session.get(url=url, params=params, headers=headers, timeout=30)

            if response.status_code == 200:
                return response.json()

            if response.status_code == 429:
                retry_after = response.headers.get("Retry-After")
                sleep_seconds = (
                    int(retry_after)
                    if retry_after and retry_after.isdigit()
                    else min(2 ** attempt, 30)
                )
                print(f"Получен 429, ждём {sleep_seconds} сек.")
                time.sleep(sleep_seconds)
                continue

            response.raise_for_status()

        except requests.RequestException as e:
            if attempt == retries:
                raise RuntimeError(
                    f"Не удалось получить данные поиска после {retries} попыток"
                ) from e

            sleep_seconds = min(2 ** attempt, 30)
            print(f"Ошибка запроса: {e}. Повтор через {sleep_seconds} сек.")
            time.sleep(sleep_seconds)

    raise RuntimeError("Не удалось получить данные после нескольких попыток")


def build_image_urls(card_json_url: str, photo_count: int) -> list[str]:
    parts = urlparse(card_json_url).path.strip("/").split("/")
    product_path = "/".join(parts[:3])

    base = f"https://spb-basket-cdn-11.geobasket.ru/{product_path}/images/big"
    return [f"{base}/{i}.webp" for i in range(1, photo_count + 1)]


def save_products_to_excel(products: list[Product], file_name: str = "products.xlsx"):
    workbook = Workbook()

    sheet = workbook.active
    sheet.title = "Товары"

    sheet.append([
        "Артикул",
        "Название",
        "Цена",
        "Рейтинг",
        "Описание",
        "Размеры",
        "Ссылки на фото",
        "Ссылка на товар",
        "Поставщик",
        "Ссылка на поставщика",
        "Количество товара",
        "Количество отзывов",
        "Характеристики",
    ])

    for product in products:
        sizes_text = ", ".join(product.sizes) if product.sizes else ""
        photos_text = "\n".join(product.urls_photo) if product.urls_photo else ""
        characteristics_text = str(product.characteristic) if product.characteristic else ""

        sheet.append([
            product.id,
            product.name,
            product.price,
            product.rating,
            product.description,
            sizes_text,
            photos_text,
            product.url,
            product.name_supplier,
            product.url_supplier,
            product.totalquantity,
            product.count_review,
            characteristics_text,
        ])

    workbook.save(file_name)
    print(f"Данные сохранены в файл: {file_name}")

def parse_products(query: str, page: int = 1) -> list[Product]:
    data = fetch_wb_search(query, page=page)
    products = data.get("products", [])

    filtered_products: list[Product] = []

    for product in tqdm(products, desc="Обработка товаров"):
        try:
            product_id = int(product["id"])

            card_url = build_card_url(product_id, basket_num=8)

            card_data = fetch_card_json(card_url)
            photo_count = card_data.get("media", {}).get("photo_count", 0)

            sizes = [
                size.get("name", "")
                for size in product.get("sizes", [])
                if size.get("name")
            ]

            price = product.get("sizes", [{}])[0].get("price", {}).get("product", 0)
            if product.get("rating", 0) <= 4.5 and card_data.get("options", []).get("Страна производства", False) == "Россия":
                continue

            filtered_products.append(
                Product(
                    id=product_id,
                    url=f"https://www.wildberries.ru/catalog/{product_id}/detail.aspx",
                    name=product.get("name", ""),
                    rating=float(product.get("rating", 0)),
                    price=float(price/100),
                    description=card_data.get("description", ""),
                    characteristic=card_data.get("grouped_options", []),
                    urls_photo=build_image_urls(card_url, photo_count),
                    sizes=sizes,
                    url_supplier=f"https://www.wildberries.ru/seller/{product['supplierId']}",
                    name_supplier=product.get("supplier", ""),
                    totalquantity=int(product.get("totalQuantity", 0)),
                    count_review=product.get("nmFeedbacks"),
                )
            )

        except Exception as e:
            print(f"Ошибка при обработке товара {product.get('id')}: {e}")

    return filtered_products



# https://spb-basket-cdn-08.geobasket.ru/vol3040/part304086/304086323/info/ru/card.json
if __name__ == "__main__":
    query = "пальто из натуральной шерсти"

    print("Поиск товаров...")
    products = parse_products(query, page=1)

    print(f"Найдено товаров: {len(products)}")
    save_products_to_excel(products, "wb_products.xlsx")