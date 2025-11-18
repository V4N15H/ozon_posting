import requests
import pandas as pd
from dotenv import load_dotenv
import os
import httpx
from datetime import datetime, timedelta, timezone
import numpy as np


# ============ 1. Настройки ============
load_dotenv()
SITE_API_URL = "https://seller.ozon.ru/api/site/fbo-posting-service/posting/list"  # URL для парсинга заказов
REGION_API_URL ="https://seller.ozon.ru/api/site/address-api/api/cities_tree?country_uids=42fb1c32-0cfe-5c96-9fb5-7f8e8449f28c&country_uids=061b16ee-90a7-51bf-8af6-491737c8fd62&country_uids=25ab8e1d-4cab-5c18-a226-67dfb56dac7f&country_uids=13a6e0b2-f138-597d-a3ff-071876394e41&lang=ru"
COOKIE = "__Secure-ext_xcid=27faf522100f77d2b130d016cfc1b9a7; __Secure-ab-group=38; __Secure-ETC=bc0825e8423099a1cb9076432fb3f7f1; __Secure-user-id=142345068; bacntid=6248116; sc_company_id=290929; abt_data=7.m1MvWyNUHGd8Y96nZKoBJVJ7-GOTXw8nZqFDLhssPNnDHSFm0fb3qJInkCG1fNafBVVPhbI3XdC45DZ3UrUSSOzDQG6GElxIcRXtJ4J2ri3obeB3JPjNl2sBq7Pw1rj_Rpq-tsh5H7foB0F4wOpxDupAov-JJUtyNyOZEarUSbAnP1aNza7ZriOcWbFuQQ1U-6qAUuSH2_FPERRBJlNpVUkBYdHkeptSSsTLzIdzxGjfFP-jXI2EZjVa-7Zx68OY6dBl4I_Spr1qb0Y62d7To56TD11nFAHNGOloao7dc8uyLyrba9kkHXpKfhBsW5K4Ty7ZqiC1xvT5cHv7olJlnIpcB0MDnlamrIkqFiHHqZZSgDEwIlepPRQhGddDh6wXEogCWRv4V0Ejuunqnxn3mSq0MK0OV5-0shcCWPocNXNNr4gOGlyoKMsyTufJJ4JPkETNWs8pGVEUq3kYRRnDjhVAis1DzeV7lyN0RGDzVwmZMaaH97Tt1xBzxtxEunEuyGatOJ8U9ktPbqhsAXUR5amTEq1HDTmuCEhVkCi2OLD4SZ9KKgnNdvj00Kh5EVwZ74ud39N3FMNOob6xKC_14mCzNm_6DrVhvYnP0TE0OJNrPRlAumzwJfm1T3b2f5FevFyjXso1NDpST1I; x-o3-language=ru; __Secure-access-token=9.142345068.VbGj-Qd2SeOQJIO8YLXtXA.38.ASiK1GsHZ4ehbqW_Hv7jZkB5G-jRFMHtt1IFLMmA5Lee2PjZIrIu5NQe56VU7LTNgl8MnVEIpzkZOyyszfzL0Q3yCulSF_XnNeUJfSXxwPCZ0O583ItYavr1Nw8MFzriUw.20230917093549.20251118134313.RexqdU1xtA9vpzZUJgqsvUtTOP1Oiu4l6A5juTKRChQ.1cb42cbd4889e4c2d; __Secure-refresh-token=9.142345068.VbGj-Qd2SeOQJIO8YLXtXA.38.ASiK1GsHZ4ehbqW_Hv7jZkB5G-jRFMHtt1IFLMmA5Lee2PjZIrIu5NQe56VU7LTNgl8MnVEIpzkZOyyszfzL0Q3yCulSF_XnNeUJfSXxwPCZ0O583ItYavr1Nw8MFzriUw.20230917093549.20251118134313.YvUfw3HljXdfW8_XorDmFgRegrxYiRHvDLudqHO39IM.1bbef1540211db377"
API_URL = "https://api-seller.ozon.ru/v2/posting/fbo/list"
OUTPUT_FILE = "ozon_clusters.xlsx"


# ============ 2. Функции ============
def get_posting_numbers():
    """
    Парсит сайт заказов и извлекает номера отправлений (posting_number),
    где время доставки = 28 часов.
    """
    timeout = httpx.Timeout(connect=5.0, read=40.0, write=5.0, pool=5.0)
    client = httpx.Client(timeout=timeout)

    headers = {
        "Accept": "application/json, text/plain, */*",
        "Accept-Encoding": "gzip, deflate, br, zstd",
        "Accept-Language": "ru",
        "Content-Type": "application/json",
        "Cookie": COOKIE,
        "Origin": "https://seller.ozon.ru",
        "Priority": "u=1, i",
        "Referer": "https://seller.ozon.ru/app/postings/fbo?statusAlias=all&processedAtFrom=2025-11-10T20%3A00%3A00.000Z&processedAtTo=2025-11-11T19%3A59%3A59.999Z",
        "Sec-Ch-Ua": '"Chromium";v="142", "Google Chrome";v="142", "Not_A Brand";v="99"',
        "Sec-Ch-Ua-Mobile": "?0",
        "Sec-Ch-Ua-Platform": '"Windows"',
        "Sec-Fetch-Dest": "empty",
        "Sec-Fetch-Mode": "cors",
        "Sec-Fetch-Site": "same-origin",
        "User-Agent": "Mozilla/5.0 (Windows NT 10.0; Win64; x64) AppleWebKit/537.36 (KHTML, like Gecko) Chrome/142.0.0.0 Safari/537.36",
        "X-O3-App-Name": "seller-ui",
        "x-O3-Company-Id": "290929",
        "x-O3-Language": "ru",
        "x-O3-Page-Type": "PostingsFbo",
    }
    cursor = None
    posting_numbers = []
    counter = 0
    while True:
        json_payload = {
        "filter": {
            "company_id": "290929",
            "processed_at_from": (datetime.now(timezone.utc) - timedelta(days=365))
            .isoformat(timespec="seconds")
            .replace("+00:00", "Z"),
            "processed_at_to": datetime.now(timezone.utc)
            .isoformat(timespec="seconds")
            .replace("+00:00", "Z"),
        },
        "limit": "1000",
        "sort_dir": "desc",
        }
        if cursor:
            json_payload["cursor"] = cursor
        try:
            response = client.post(url=SITE_API_URL, headers=headers, json=json_payload, follow_redirects=True)
            data = response.json()
            result = data.get("result")
            cursor = result.get("cursor")
            postings = result.get("postings")
            for p in postings:
                est_time = p.get("estimated_delivery_time_hours")
                # Фильтр по времени доставки (точное совпадение)
                if est_time != "28":
                        continue
                posting_number = p.get("posting_number")
                posting_numbers.append(posting_number)
                counter +=1
            if not cursor or cursor == "":
                break
        except httpx.ReadTimeout:
            print("Время ожидания вышло, прекращаю цикл")
            break
        print(cursor)
    return posting_numbers


def get_api_data(posting_numbers):
    """
    Получает данные о городe и кластере отправления через API.
    """
    headers = {
        "Host": "api-seller.ozon.ru",
        "Client-Id": os.environ.get("CLIENT_ID"),
        "Api-Key": os.environ.get("API_KEY"),
        "Content-Type": "application/json",
    }
    json_payload = {
        "dir": "DESC",
        "filter": {
            "since": (datetime.now(timezone.utc) - timedelta(days=365))
            .isoformat(timespec="seconds")
            .replace("+00:00", "Z"),
            "to": datetime.now(timezone.utc)
            .isoformat(timespec="seconds")
            .replace("+00:00", "Z"),
        },
        "limit": 1000,
        "offset": 0,
        "translit": True,
        "with": {
            "analytics_data": True,
            "financial_data": True,
        },
    }
    results = []
    seen_cities = []
    counter = 0
    while counter <=21:
        response = requests.post(url=API_URL, headers=headers, json=json_payload)
        data = response.json()
        result = data.get("result", [])
        if not result or result == []:
            print("Достигнут предел пагинации")
            break
        for item in result:
            posting_number = item.get("posting_number")
            analytics = item.get("analytics_data", {})
            finances = item.get("financial_data", {})
            city = analytics.get("city")
            if not city:
                continue
            if posting_number in posting_numbers and city not in seen_cities:
                print(posting_number)
                seen_cities.append(city)
                results.append(
                    {
                        "city": city,
                        "cluster_from": finances.get("cluster_from"),
                    }
                )
        counter += 1

        json_payload["offset"] = 1000 * counter
    return results

def get_region(data_dict):
    '''
    Получает данные о регионах через запрос к неофициальному API.
    '''
    headers_region = {
        "Accept": "application/json, text/plain, */*",
        "Accept-Encoding": "gzip, deflate, br, zstd",
        "Accept-Language": "ru",
        "Content-Type": "application/json",
        "Cookie": COOKIE,
        "Origin": "https://seller.ozon.ru",
        "Priority": "u=1, i",
        "Referer": "https://seller.ozon.ru/app/postings/fbo?statusAlias=all&processedAtFrom=2025-11-10T20%3A00%3A00.000Z&processedAtTo=2025-11-11T19%3A59%3A59.999Z",
        "Sec-Ch-Ua": '"Chromium";v="142", "Google Chrome";v="142", "Not_A Brand";v="99"',
        "Sec-Ch-Ua-Mobile": "?0",
        "Sec-Ch-Ua-Platform": '"Windows"',
        "Sec-Fetch-Dest": "empty",
        "Sec-Fetch-Mode": "cors",
        "Sec-Fetch-Site": "same-origin",
        "User-Agent": "Mozilla/5.0 (Windows NT 10.0; Win64; x64) AppleWebKit/537.36 (KHTML, like Gecko) Chrome/142.0.0.0 Safari/537.36",
        "X-O3-App-Name": "seller-ui",
        "x-O3-Company-Id": "290929",
        "x-O3-Language": "ru",
        "x-O3-Page-Type": "highlights-other",
    }
    timeout = httpx.Timeout(connect=5.0, read=40.0, write=5.0, pool=5.0)
    client = httpx.Client(timeout=timeout)
    response = client.get(url=REGION_API_URL, headers=headers_region, follow_redirects=True)
    all_data = response.json()
    results = all_data.get("result", [])
    for item in data_dict:
        city_des = item["city"] # город к которому подбирается регион
        for result in results:
            if result.get("name") == "Россия":  # отдельная обработка для России с учетом федеральных округов
                federal_districts = result.get("nodes", [])
                for district in federal_districts:
                    regions = district.get("nodes", [])
                    for region in regions:
                        region_name = region.get("name")
                        cities = region.get("nodes", [])
                        for city in cities:
                            city_name = city.get("name")
                            if city_name == city_des:
                                item["region"] = region_name
            else:
                regions = result.get("nodes", [])
                for region in regions:
                    region_name = region.get("name")
                    if region.get("type") == "city":
                        if region_name == city_des:
                            print(region_name, "Город федерального значения")
                        continue
                    else:
                        cities = region.get("nodes", [])
                    for city in cities:
                        city_name = city.get("name")
                        if city_name == city_des:
                            item["region"] = region_name
    return data_dict


def format_grouped_data(df, group_columns, value_column):
    """
    Форматирует DataFrame так, что значения группирующих колонок
    повторяются только один раз для каждой группы
    """
    df_sorted = df.sort_values(group_columns + [value_column])
    df_formatted = df_sorted.copy()

    for i, col in enumerate(group_columns):
        # Создаем составной ключ для всех предыдущих колонок группировки
        grouping_cols = group_columns[:i + 1]
        mask = df_sorted[grouping_cols] == df_sorted[grouping_cols].shift(1)
        mask = mask.all(axis=1) if i > 0 else mask

        df_formatted.loc[mask, col] = ''

    return df_formatted
def save_to_excel(data, filename):
    """
    Сохраняет результаты в Excel.
    """
    df = pd.DataFrame(data)
    df = df.reindex(columns=['cluster_from', 'region', 'city'])
    df_sorted = df.sort_values(['cluster_from', 'region', 'city'])
    cluster_duplicates = df_sorted['cluster_from'] == df_sorted['cluster_from'].shift(1)
    region_duplicates = df_sorted['region'] == df_sorted['region'].shift(1)

    # Заменяем дубликаты пустыми строками
    df_modified = df_sorted.copy()
    df_modified.loc[cluster_duplicates, 'cluster_from'] = ''
    df_modified.loc[region_duplicates, 'region'] = ''
    df_modified.to_excel(filename, index=False)
    print(f"Результаты сохранены в {filename}")


# ============ 3. Основная логика ============
def main():
    print("Парсинг данных с сайта...")
    posting_numbers = get_posting_numbers()
    print("Получение данных из API...")
    data = get_api_data(posting_numbers)
    print("Обработка регионов...")
    results = get_region(data)
    print(results)
    print("Сохранение в Excel...")
    save_to_excel(results, OUTPUT_FILE)


if __name__ == "__main__":
    main()
