import pandas as pd
import os
import logging
import requests
import re
import urllib.parse
import gdown
import shutil
import random
import time
import zipfile
from concurrent.futures import ThreadPoolExecutor, as_completed
from threading import Lock
from openpyxl import Workbook
from openpyxl.utils.dataframe import dataframe_to_rows
from openpyxl.styles import Font, Alignment, PatternFill
from openpyxl.utils import get_column_letter

# === Settings ===
mo_url = "https://docs.google.com/spreadsheets/d/10rjmxAyeeQDCNbyxErdxWO4FuSQ172EEjzlAIM-Dz94/export?format=xlsx&gid=1094921248"
msk_url = "https://docs.google.com/spreadsheets/d/10rjmxAyeeQDCNbyxErdxWO4FuSQ172EEjzlAIM-Dz94/export?format=xlsx&gid=320619068"
base_export_url = "https://docs.google.com/spreadsheets/d/10rjmxAyeeQDCNbyxErdxWO4FuSQ172EEjzlAIM-Dz94/export?format=xlsx&gid="
other_sheets = {
    "SPB": {
        "gid": "1320100828",
        "label": "СПБ",
        "output_file": "spb_updated.xlsx"
    },
    "NSK": {
        "gid": "0",
        "label": "НСК",
        "output_file": "nsk_updated.xlsx"
    },
    "EKB": {
        "gid": "407395155",
        "label": "ЕКБ",
        "output_file": "ekb_updated.xlsx"
    }
}
yandex_disk_url = "https://disk.yandex.ru/d/g4o3CTDWNjkrHQ"
yandex_api_url = "https://cloud-api.yandex.net/v1/disk/public/resources"
yandex_drivecont_url = "https://disk.yandex.ru/d/MQ7dVqbqacAxUA"
msk_output_file = "msk_updated.xlsx"
DOWNLOAD_DIR = "./temp_gdrive_download"
YANDEX_LOCAL_DIR = r"C:\Users\PC\Yandex.Disk\drivecont"
PARENT_FOLDER = ""
PROXY = ""
RETRY_ATTEMPTS = 3
IMGUR_REQUEST_DELAY = 1  # Delay in seconds between Imgur API requests

# === Proxy setup for requests ===
proxies = {
    'http': f'http://{PROXY}',
    'https': f'http://{PROXY}'
}

# === Initialize logging ===
logging.basicConfig(
    level=logging.DEBUG,
    format='%(asctime)s - %(levelname)s - %(message)s',
    handlers=[
        logging.FileHandler("process.log", encoding="utf-8"),
        logging.StreamHandler()
    ]
)

# Locks for thread safety
df_lock = Lock()
cache_lock = Lock()
imgur_lock = Lock()  # Lock for serializing Imgur downloads

# === Custom rmtree function to handle permissions ===
def robust_rmtree(path, max_retries=3, delay=1):
    """Удаляет директорию с обработкой ошибок доступа и повторными попытками."""
    def remove_readonly(func, path, _):
        """Обработчик ошибок для удаления файлов с атрибутом 'только чтение'."""
        os.chmod(path, 0o666)  # Снимаем атрибут только чтение
        func(path)

    for attempt in range(1, max_retries + 1):
        try:
            if os.path.exists(path):
                shutil.rmtree(path, onerror=remove_readonly)
                logging.info(f"🗑️ Successfully deleted folder: {path}")
                return True
            else:
                logging.debug(f"📁 Folder {path} does not exist, no deletion needed.")
                return True
        except PermissionError as e:
            logging.error(f"❌ PermissionError deleting {path} (attempt {attempt}/{max_retries}): {e}")
            if attempt < max_retries:
                logging.info(f"⏳ Retrying after {delay} seconds...")
                time.sleep(delay)
                delay *= 2  # Экспоненциальная задержка
            continue
        except Exception as e:
            logging.error(f"❌ Error deleting {path} (attempt {attempt}/{max_retries}): {e}")
            if attempt < max_retries:
                logging.info(f"⏳ Retrying after {delay} seconds...")
                time.sleep(delay)
                delay *= 2
            continue
    logging.error(f"❌ Failed to delete {path} after {max_retries} attempts.")
    return False

# === Cache for Yandex Disk folders ===
yandex_folder_cache = None

def fetch_yandex_folders(public_key: str, path: str = '') -> dict:
    global yandex_folder_cache
    with cache_lock:
        if yandex_folder_cache is not None:
            return yandex_folder_cache

        yandex_folder_cache = {}
    try:
        api_path = path.strip("/")
        if api_path == "":
            params = {'public_key': public_key, 'limit': 1000}
        else:
            params = {'public_key': public_key, 'path': '/' + api_path, 'limit': 1000}
        request_url = f"{yandex_api_url}?{urllib.parse.urlencode(params)}"
        logging.debug(f"📡 Fetching Yandex folders: {request_url}")
        response = requests.get(yandex_api_url, params=params, proxies=proxies)
        response.raise_for_status()
        data = response.json()

        if data.get('type') != 'dir':
            logging.debug(f"📁 Path /{api_path} is not a directory.")
            return yandex_folder_cache

        items = data.get('_embedded', {}).get('items', [])
        logging.debug(f"📁 Found {len(items)} items in /{api_path}: {[item['name'] for item in items]}")

        def process_item(item):
            if item['type'] == 'dir':
                folder_name = item['name']
                folder_path = item['path'].lstrip('/').strip('/')
                folder_url = f"{public_key}/{urllib.parse.quote(folder_path, safe='')}"
                with cache_lock:
                    yandex_folder_cache[folder_name] = folder_url
                fetch_yandex_folders(public_key, folder_path)

        with ThreadPoolExecutor() as executor:
            futures = [executor.submit(process_item, item) for item in items]
            for future in as_completed(futures):
                future.result()

        return yandex_folder_cache
    except requests.exceptions.HTTPError as e:
        logging.error(f"❌ HTTP error while caching folders: {e}")
        return yandex_folder_cache
    except Exception as e:
        logging.error(f"❌ Error while caching folders: {e}")
        return yandex_folder_cache

# === Check supported domains ===
def is_supported_domain(url: str) -> bool:
    supported_domains = ['disk.yandex.ru', 'yadi.sk', 'drive.google.com', 'imgur.com']
    return any(domain in url.lower() for domain in supported_domains)

# === Download and extract Yandex Disk zip file ===
def download_and_extract_yandex_zip(zip_url: str, container_number: str) -> bool:
    container_dir = os.path.join(YANDEX_LOCAL_DIR, container_number.replace('/', '_').replace('\\', '_'))
    temp_zip_path = os.path.join(DOWNLOAD_DIR, f"{container_number}.zip")

    logging.debug(f"📥 Downloading Yandex Disk zip: {zip_url} → {temp_zip_path}")

    for attempt in range(1, RETRY_ATTEMPTS + 1):
        logging.info(f"🔁 Attempt {attempt} downloading zip: {zip_url}")
        try:
            # Download the zip file
            response = requests.get(f"{yandex_api_url}/download", params={'public_key': zip_url}, proxies=proxies)
            response.raise_for_status()
            download_url = response.json().get('href')
            if not download_url:
                logging.error(f"❌ No download URL provided for {zip_url}")
                return False

            # Download the zip file content
            zip_response = requests.get(download_url, proxies=proxies, stream=True)
            zip_response.raise_for_status()

            # Ensure download directory exists
            os.makedirs(DOWNLOAD_DIR, exist_ok=True)

            # Save zip file
            with open(temp_zip_path, 'wb') as f:
                for chunk in zip_response.iter_content(chunk_size=8192):
                    if chunk:
                        f.write(chunk)
            logging.info(f"✅ Zip file downloaded: {temp_zip_path}")

            # Extract zip file to container_dir
            if os.path.exists(container_dir):
                robust_rmtree(container_dir)
            os.makedirs(container_dir, exist_ok=True)

            with zipfile.ZipFile(temp_zip_path, 'r') as zip_ref:
                zip_ref.extractall(container_dir)
            logging.info(f"✅ Zip file extracted to: {container_dir}")

            # Clean up the downloaded zip file
            try:
                os.remove(temp_zip_path)
                logging.debug(f"🗑️ Deleted temporary zip file: {temp_zip_path}")
            except Exception as e:
                logging.error(f"❌ Error deleting temporary zip file {temp_zip_path}: {e}")

            # Check for images in the extracted folder
            has_images = check_local_images(container_dir)
            if has_images:
                logging.info(f"✅ Found images in extracted folder: {container_dir}")
                return True
            else:
                logging.warning(f"⚠️ No images found in extracted folder: {container_dir}")
                robust_rmtree(container_dir)  # Clean up if no images
                return False

        except requests.exceptions.HTTPError as e:
            logging.error(f"❌ HTTP error downloading zip {zip_url}: {e}")
            if attempt == RETRY_ATTEMPTS:
                logging.error(f"❌ All download attempts exhausted for zip: {zip_url}")
                return False
        except zipfile.BadZipFile:
            logging.error(f"❌ Invalid zip file: {temp_zip_path}")
            return False
        except Exception as e:
            logging.error(f"❌ Error downloading/extracting zip {zip_url}: {e}")
            if attempt == RETRY_ATTEMPTS:
                logging.error(f"❌ All download attempts exhausted for zip: {zip_url}")
                return False
        finally:
            if os.path.exists(temp_zip_path):
                try:
                    os.remove(temp_zip_path)
                    logging.debug(f"🗑️ Deleted temporary zip file: {temp_zip_path}")
                except Exception as e:
                    logging.error(f"❌ Error deleting temporary zip file {temp_zip_path}: {e}")

    return False

# === Check for Yandex folder, zip, or images ===
def check_yandex_folder(container_number: str, gdrive_files: list = None, folder_url: str = None) -> tuple[bool, str]:
    if folder_url:
        # Check if the URL points to a zip file
        try:
            params = {'public_key': folder_url}
            response = requests.get(yandex_api_url, params=params, proxies=proxies)
            response.raise_for_status()
            data = response.json()
            resource_type = data.get('type')
            if resource_type == 'file' and data.get('name', '').lower().endswith('.zip'):
                logging.debug(f"🔍 Yandex URL {folder_url} is a zip file")
                clean_name = container_number.replace('/', '_').replace('\\', '_')
                if download_and_extract_yandex_zip(folder_url, clean_name):
                    folder_url = f"{yandex_drivecont_url}/{urllib.parse.quote(clean_name, safe='')}"
                    logging.info(f"✅ Zip extracted and folder created: {folder_url}")
                    return True, folder_url
                else:
                    logging.warning(f"❌ Failed to process zip file or no images found: {folder_url}")
                    return False, ''
        except requests.exceptions.HTTPError as e:
            logging.error(f"❌ HTTP error checking Yandex resource {folder_url}: {e}")
            return False, ''
        except Exception as e:
            logging.error(f"❌ Error checking Yandex resource {folder_url}: {e}")
            return False, ''

        # Otherwise, check if it's a folder with images
        logging.debug(f"🔍 Checking Yandex folder directly at: {folder_url}")
        has_images = check_for_images_in_folder(folder_url, '')
        if has_images:
            logging.info(f"✅ Folder at {folder_url} contains images")
            return True, folder_url
        else:
            logging.warning(f"❌ Folder at {folder_url} found but contains no images")
            return False, folder_url
    else:
        # Check for the container_number under yandex_drivecont_url
        logging.debug(f"🔍 Checking for folder '{container_number}' on Yandex Disk: {yandex_drivecont_url}")
        folder_cache = fetch_yandex_folders(yandex_drivecont_url, PARENT_FOLDER.strip('/'))
        
        folder_url = folder_cache.get(container_number)
        if not folder_url:
            logging.error(f"❌ Folder '{container_number}' not found in cache for {yandex_drivecont_url}")
            return False, ''

        logging.debug(f"✅ Found folder in cache: {folder_url}")
        
        if gdrive_files:
            yandex_images = []
            def collect_yandex_images(public_key: str, path: str):
                try:
                    api_path = path.strip("/")
                    if api_path == "":
                        params = {'public_key': public_key, 'limit': 1000}
                    else:
                        params = {'public_key': public_key, 'path': '/' + api_path, 'limit': 1000}
                    response = requests.get(yandex_api_url, params=params, proxies=proxies)
                    response.raise_for_status()
                    items = response.json().get('_embedded', {}).get('items', [])

                    def process_sub_item(item):
                        if item['type'] == 'file' and item['name'].lower().endswith(('.jpg', '.jpeg', '.png', '.jfif')):
                            yandex_images.append(item['name'])
                        elif item['type'] == 'dir':
                            sub_path = item['path'].lstrip('/')
                            collect_yandex_images(public_key, sub_path)

                    with ThreadPoolExecutor() as executor:
                        futures = [executor.submit(process_sub_item, item) for item in items]
                        for future in as_completed(futures):
                            future.result()
                except requests.exceptions.HTTPError as e:
                    if e.response.status_code == 404:
                        logging.debug(f"❌ Path {public_key}/{path} not found.")
                    else:
                        logging.error(f"❌ HTTP error checking images in {public_key}/{path}: {e}")
                except Exception as e:
                    logging.error(f"❌ Error checking images in {public_key}/{path}: {e}")

            collect_yandex_images(yandex_drivecont_url, container_number)
            logging.debug(f"📸 Yandex folder '{container_number}' contains images: {yandex_images}")

            gdrive_filenames = [f['name'] for f in gdrive_files] if gdrive_files else []
            missing_files = [f for f in gdrive_filenames if f not in yandex_images]
            
            if not missing_files and yandex_images:
                logging.info(f"✅ Folder '{container_number}' contains all required images: {yandex_images}")
                return True, folder_url
            else:
                logging.warning(f"❌ Folder '{container_number}' missing images: {missing_files}")
                return False, folder_url
        else:
            has_images = check_for_images_in_folder(yandex_drivecont_url, container_number)
            if has_images:
                logging.info(f"✅ Folder '{container_number}' found and contains images: {folder_url}")
                return True, folder_url
            else:
                logging.warning(f"❌ Folder '{container_number}' found but contains no images: {folder_url}")
                return False, folder_url

# === Check for images in folder ===
def check_for_images_in_folder(public_key: str, path: str) -> bool:
    try:
        api_path = path.strip("/")
        if api_path == "":
            params = {'public_key': public_key, 'limit': 1000}
        else:
            params = {'public_key': public_key, 'path': '/' + api_path, 'limit': 1000}
        request_url = f"{yandex_api_url}?{urllib.parse.urlencode(params)}"
        logging.debug(f"📸 Checking for images in folder: {public_key}/{api_path}")
        response = requests.get(yandex_api_url, params=params, proxies=proxies)
        response.raise_for_status()
        data = response.json()
        items = data.get('_embedded', {}).get('items', [])
        logging.debug(f"📁 Found {len(items)} items in folder /{api_path}: {[item['name'] for item in items]}")
        has_images = any(
            item['type'] == 'file' and item['name'].lower().endswith(('.jpg', '.jpeg', '.png', '.jfif'))
            for item in items
        )
        logging.debug(f"📸 Images found: {has_images}")
        return has_images
    except requests.exceptions.HTTPError as e:
        if e.response.status_code == 404:
            logging.debug(f"❌ Folder {path} not found (404).")
            return False
        logging.error(f"❌ HTTP error checking images in folder {path}: {e}")
        return False
    except Exception as e:
        logging.error(f"❌ Error checking images in folder {path}: {e}")
        return False

# === Check local images recursively ===
def check_local_images(directory: str) -> bool:
    logging.debug(f"🔍 Checking local images in: {directory}")
    try:
        found = False

        def check_dir(root, files):
            nonlocal found
            for file in files:
                if file.lower().endswith(('.jpg', '.jpeg', '.png', '.jfif')):
                    logging.debug(f"✅ Found image: {os.path.join(root, file)}")
                    found = True
                    return

        with ThreadPoolExecutor() as executor:
            futures = []
            for root, _, files in os.walk(directory):
                futures.append(executor.submit(check_dir, root, files))
            for future in as_completed(futures):
                future.result()
                if found:
                    return True
        if not found:
            logging.debug(f"❌ No images found in: {directory}")
        return found
    except Exception as e:
        logging.error(f"❌ Error checking local images in {directory}: {e}")
        return False

# === Get Google Drive folder contents ===
def get_gdrive_folder_contents(gdrive_url: str) -> list:
    try:
        folder_id = re.search(r'(?:folders/|id=)([a-zA-Z0-9_-]+)', gdrive_url)
        if not folder_id:
            logging.warning(f"❌ Invalid Google Drive folder URL: {gdrive_url}")
            return []
        
        folder_id = folder_id.group(1)
        logging.debug(f"📥 Fetching contents of Google Drive folder: {gdrive_url}")
        files = []
        return files
    except Exception as e:
        logging.error(f"❌ Error fetching Google Drive folder contents: {e}")
        return []

# === Download folder from Google Drive ===
def download_gdrive_folder(gdrive_url: str, container_number: str) -> bool:
    container_dir = os.path.join(DOWNLOAD_DIR, container_number)
    logging.debug(f"📥 Downloading folder from Google Drive: {gdrive_url} → {container_dir}")

    for attempt in range(1, RETRY_ATTEMPTS + 1):
        logging.info(f"🔁 Attempt {attempt} downloading: {gdrive_url}")
        try:
            if os.path.exists(container_dir):
                robust_rmtree(container_dir)  # Use robust_rmtree instead of shutil.rmtree
            os.makedirs(container_dir, exist_ok=True)

            gdown.download_folder(
                url=gdrive_url,
                output=container_dir,
                quiet=False,
                proxy=proxies['http'],
                use_cookies=False,
                verify=True
            )

            logging.info(f"✅ Folder successfully downloaded: {container_dir}")
            has_images = check_local_images(container_dir)
            if has_images:
                logging.info(f"✅ Found image(s) in {container_dir}")
            else:
                logging.warning(f"⚠️ No images in folder {container_dir}")
            return True
        except Exception as e:
            logging.error(f"❌ Error downloading folder {gdrive_url}: {e}")
            if attempt == RETRY_ATTEMPTS:
                logging.error(f"❌ All download attempts exhausted for: {gdrive_url}")
                return False

    return False

def parse_proxy(proxy_str):
    """Обрабатывает строку прокси в формате login:password@host:port"""
    try:
        if '@' not in proxy_str:
            return None
        credentials, address = proxy_str.split('@', 1)
        if ':' not in credentials or ':' not in address:
            return None
        username, password = credentials.split(':', 1)
        host, port = address.split(':', 1)
        return {
            'http': f"http://{username}:{password}@{host}:{port}",
            'https': f"http://{username}:{password}@{host}:{port}"
        }
    except Exception as e:
        logging.error(f"❌ Ошибка обработки прокси: {str(e)}")
        return None

def download_image(image_url, save_path, proxies=None):
    """Скачивает изображение по URL и сохраняет в указанный путь"""
    try:
        logging.debug(f"📥 Скачивание изображения: {image_url}")
        logging.debug(f"🔍 Checking if urlparse is available: {hasattr(urllib.parse, 'urlparse')}")
        response = requests.get(
            image_url,
            proxies=proxies,
            timeout=30,
            headers={
                "User-Agent": "Mozilla/5.0 (Windows NT 10.0; Win64; x64) AppleWebKit/537.36 (KHTML, like Gecko) Chrome/91.0.4472.124 Safari/537.36",
                "Accept": "image/webp,image/apng,image/*,*/*;q=0.8",
                "Referer": "https://imgur.com/"
            }
        )
        response.raise_for_status()

        # Определяем имя файла из URL
        parsed_url = urllib.parse.urlparse(image_url)
        filename = os.path.basename(parsed_url.path)

        # Если в URL нет расширения, попробуем определить из заголовка
        if '.' not in filename or len(filename.split('.')[-1]) > 4:
            content_type = response.headers.get('content-type', '')
            if 'jpeg' in content_type:
                ext = '.jpg'
            elif 'png' in content_type:
                ext = '.png'
            elif 'gif' in content_type:
                ext = '.gif'
            else:
                ext = '.jpg'  # Расширение по умолчанию
            filename = f"image_{int(time.time())}{ext}"

        # Сохраняем файл
        full_path = os.path.join(save_path, filename)
        with open(full_path, 'wb') as f:
            f.write(response.content)

        logging.debug(f"✅ Изображение успешно сохранено: {full_path} (Размер: {len(response.content)/1024:.2f} KB)")
        return full_path
    except requests.exceptions.HTTPError as e:
        logging.error(f"❌ HTTP ошибка при скачивании {image_url}: {str(e)}")
        return None
    except requests.exceptions.ProxyError:
        logging.error(f"❌ Ошибка прокси при скачивании {image_url}: Неверные учетные данные или недоступный прокси")
        return None
    except requests.exceptions.ConnectTimeout:
        logging.error(f"❌ Таймаут подключения при скачивании {image_url}")
        return None
    except Exception as e:
        logging.error(f"❌ Произошла ошибка при скачивании {image_url}: {str(e)}")
        return None

def download_imgur_album(imgur_url: str, container_number: str) -> bool:
    container_dir = os.path.join(DOWNLOAD_DIR, container_number)
    logging.debug(f"📥 Downloading Imgur content: {imgur_url} → {container_dir}")

    # Imgur API Access Token
    ACCESSTOKEN = ""  # Ensure this is valid
    headers = {
        "Authorization": f"Bearer {ACCESSTOKEN}",
        "User-Agent": "Mozilla/5.0 (Windows NT 10.0; Win64; x64) AppleWebKit/537.36 (KHTML, like Gecko) Chrome/139.0.0.0 Safari/537.36 Edg/139.0.0.0",
        "Accept": "application/json",
        "Accept-Encoding": "gzip, deflate, br, zstd",
        "Accept-Language": "ru,en;q=0.9,en-GB;q=0.8,en-US;q=0.7",
        "Referer": "https://imgur.com/",
        "Sec-Ch-Ua": '"Not;A=Brand";v="99", "Microsoft Edge";v="139", "Chromium";v="139"',
        "Sec-Ch-Ua-Mobile": "?0",
        "Sec-Ch-Ua-Platform": '"Windows"',
        "Sec-Fetch-Dest": "empty",
        "Sec-Fetch-Mode": "cors",
        "Sec-Fetch-Site": "same-site",
        "X-Imgur-Defender-Bypass": "1",
        "Origin": "https://imgur.com",
        "Connection": "keep-alive"
    }

    with imgur_lock:  # Ensure single-threaded Imgur downloads
        for attempt in range(1, RETRY_ATTEMPTS + 1):
            logging.info(f"🔁 Attempt {attempt} downloading Imgur content: {imgur_url}")
            try:
                # Create directory for the container
                if os.path.exists(container_dir):
                    robust_rmtree(container_dir)  # Use robust_rmtree instead of shutil.rmtree
                os.makedirs(container_dir, exist_ok=True)

                # Check if URL is an album or a single image
                album_match = re.search(r'imgur\.com/a/([a-zA-Z0-9_-]+)', imgur_url)
                image_match = re.search(r'imgur\.com/([a-zA-Z0-9]+)', imgur_url)

                images = []
                if album_match:
                    # Handle album
                    album_id = album_match.group(1)
                    api_url = f"https://api.imgur.com/3/album/{album_id}/images"
                    logging.debug(f"📡 Fetching album images via proxy: {api_url}")
                    response = requests.get(api_url, headers=headers, timeout=15, proxies=proxies)
                    response.raise_for_status()
                    data = response.json()
                    if not data.get('success'):
                        logging.error(f"❌ Imgur API error: {data.get('data', {}).get('error', 'Unknown error')}")
                        logging.debug(f"Response headers: {response.headers}")
                        return False
                    images = data.get('data', [])
                    logging.info(f"✅ Found {len(images)} images in album {album_id}")
                elif image_match:
                    # Handle single image
                    image_id = image_match.group(1)
                    api_url = f"https://api.imgur.com/3/image/{image_id}"
                    logging.debug(f"📡 Fetching single image via proxy: {api_url}")
                    response = requests.get(api_url, headers=headers, timeout=15, proxies=proxies)
                    response.raise_for_status()
                    data = response.json()
                    if not data.get('success'):
                        logging.error(f"❌ Imgur API error: {data.get('data', {}).get('error', 'Unknown error')}")
                        logging.debug(f"Response headers: {response.headers}")
                        return False
                    images = [data.get('data', {})]
                    logging.info(f"✅ Found single image {image_id}")
                else:
                    logging.warning(f"❌ Invalid Imgur URL: {imgur_url}")
                    return False

                if not images:
                    logging.warning(f"❌ No images found in Imgur content: {imgur_url}")
                    return False

                # Download each image using the download_image function
                for img in images:
                    img_url = img.get('link')
                    if not img_url:
                        logging.warning(f"⚠️ Image missing link in Imgur response: {img}")
                        continue

                    # Use download_image function
                    result = download_image(img_url, container_dir, proxies)
                    if not result:
                        logging.warning(f"⚠️ Failed to download image {img_url}")
                        continue
                    time.sleep(IMGUR_REQUEST_DELAY)  # Delay between image downloads

                # Check if any images were successfully downloaded
                has_images = check_local_images(container_dir)
                if has_images:
                    logging.info(f"✅ Imgur content successfully downloaded: {container_dir}")
                    return True
                else:
                    logging.warning(f"⚠️ No images in folder {container_dir}")
                    return False

            except requests.exceptions.HTTPError as e:
                if e.response.status_code == 401:
                    logging.error(f"❌ Imgur API authentication failed. Check ACCESSTOKEN.")
                    logging.debug(f"Response headers: {e.response.headers}")
                elif e.response.status_code == 429:
                    logging.error(f"❌ Imgur API rate limit exceeded. Retrying after delay...")
                    logging.debug(f"Response headers: {e.response.headers}")
                    time.sleep(10 * attempt)  # Exponential backoff for retries
                else:
                    logging.error(f"❌ HTTP error downloading Imgur content {imgur_url}: {e}")
                    logging.debug(f"Response headers: {e.response.headers}")
                if attempt == RETRY_ATTEMPTS:
                    logging.error(f"❌ All download attempts exhausted for: {imgur_url}")
                    return False
            except requests.exceptions.ProxyError:
                logging.error(f"❌ Proxy error for {imgur_url}: Invalid credentials or unreachable proxy")
                if attempt == RETRY_ATTEMPTS:
                    logging.error(f"❌ All download attempts exhausted for: {imgur_url}")
                    return False
            except requests.exceptions.ConnectTimeout:
                logging.error(f"❌ Timeout connecting to Imgur API for {imgur_url}")
                if attempt == RETRY_ATTEMPTS:
                    logging.error(f"❌ All download attempts exhausted for: {imgur_url}")
                    return False
            except Exception as e:
                logging.error(f"❌ Error downloading Imgur content {imgur_url}: {e}")
                if attempt == RETRY_ATTEMPTS:
                    logging.error(f"❌ All download attempts exhausted for: {imgur_url}")
                    return False
            finally:
                time.sleep(IMGUR_REQUEST_DELAY * 2)  # Increased delay after each attempt

    return False

# === Sync to Yandex Disk ===
def sync_to_yandex_disk(container_number: str) -> bool:
    src_dir = os.path.join(DOWNLOAD_DIR, container_number)
    dst_dir = os.path.join(YANDEX_LOCAL_DIR, container_number.replace('/', '_').replace('\\', '_'))

    logging.debug(f"🔄 Syncing: {src_dir} → {dst_dir}")

    try:
        if not os.path.exists(src_dir):
            logging.error(f"❌ Source folder {src_dir} does not exist")
            return False
        if os.path.exists(dst_dir):
            robust_rmtree(dst_dir)  # Use robust_rmtree instead of shutil.rmtree
        shutil.copytree(src_dir, dst_dir)
        logging.info(f"✅ Folder {container_number} synced to Yandex Disk: {dst_dir}")
        return True
    except Exception as e:
        logging.error(f"❌ Error syncing to Yandex Disk: {e}")
        return False

# === Clean outdated Yandex Disk folders ===
def clean_yandex_disk_folders(container_numbers: set):
    """Удаляет папки в YANDEX_LOCAL_DIR, которых нет в списке container_numbers."""
    logging.info(f"🗑️ Starting cleanup of outdated folders in {YANDEX_LOCAL_DIR}")
    try:
        # List all folders in YANDEX_LOCAL_DIR
        yandex_folders = [
            f for f in os.listdir(YANDEX_LOCAL_DIR)
            if os.path.isdir(os.path.join(YANDEX_LOCAL_DIR, f))
        ]
        logging.debug(f"📁 Found {len(yandex_folders)} folders in {YANDEX_LOCAL_DIR}: {yandex_folders}")

        # Identify folders to delete
        folders_to_delete = [
            folder for folder in yandex_folders
            if folder not in container_numbers
        ]
        logging.debug(f"🗑️ Folders to delete (not in Google Sheets): {folders_to_delete}")

        # Delete outdated folders
        for folder in folders_to_delete:
            folder_path = os.path.join(YANDEX_LOCAL_DIR, folder)
            if robust_rmtree(folder_path):
                logging.info(f"✅ Deleted outdated folder: {folder_path}")
            else:
                logging.error(f"❌ Failed to delete outdated folder: {folder_path}")

        logging.info(f"🗑️ Cleanup completed. Deleted {len(folders_to_delete)} outdated folders.")
    except Exception as e:
        logging.error(f"❌ Error during Yandex Disk folder cleanup: {str(e)}")

# === Get folder URL ===
def get_folder_url(folder_url: str, container_number: str = None) -> str:
    try:
        parsed = urllib.parse.urlparse(folder_url)
        hostname = parsed.netloc.lower()

        if 'disk.yandex' in hostname or 'yadi.sk' in hostname:
            # Check if the URL points to a zip file
            try:
                params = {'public_key': folder_url}
                response = requests.get(yandex_api_url, params=params, proxies=proxies)
                response.raise_for_status()
                data = response.json()
                resource_type = data.get('type')
                if resource_type == 'file' and data.get('name', '').lower().endswith('.zip'):
                    if not container_number:
                        logging.warning("❌ Container number not provided for Yandex zip")
                        return ''
                    clean_name = container_number.replace('/', '_').replace('\\', '_')
                    if download_and_extract_yandex_zip(folder_url, clean_name):
                        new_yandex_url = f"{yandex_drivecont_url}/{urllib.parse.quote(clean_name, safe='')}"
                        logging.info(f"✅ Zip extracted and folder created: {new_yandex_url}")
                        return new_yandex_url
                    else:
                        logging.warning(f"❌ Failed to process zip file or no images found: {folder_url}")
                        return ''
            except requests.exceptions.HTTPError as e:
                logging.error(f"❌ HTTP error checking Yandex resource {folder_url}: {e}")
                return ''
            except Exception as e:
                logging.error(f"❌ Error checking Yandex resource {folder_url}: {e}")
                return ''

            # Otherwise, check if it's a folder with images
            has_images = check_for_images_in_folder(folder_url, '')
            if has_images:
                logging.info(f"✅ Yandex folder {folder_url} contains images")
                return folder_url
            else:
                logging.warning(f"❌ Yandex folder {folder_url} found but contains no images")
                return ''

        elif 'drive.google.com' in hostname:
            if not container_number:
                logging.warning("❌ Container number not provided for Google Drive")
                return ''
            clean_name = container_number.replace('/', '_').replace('\\', '_')
            gdrive_files = get_gdrive_folder_contents(folder_url)
            has_images, yandex_url = check_yandex_folder(clean_name, gdrive_files)

            if yandex_url and has_images:
                logging.info(f"✅ Folder '{clean_name}' already exists on Yandex Disk with required images: {yandex_url}")
                return yandex_url
            else:
                logging.info(f"❌ Folder '{clean_name}' not found on Yandex Disk or missing images. Downloading from Google Drive...")
                if download_gdrive_folder(folder_url, clean_name):
                    logging.info(f"🔄 Syncing folder '{clean_name}' to Yandex Disk...")
                    if sync_to_yandex_disk(clean_name):
                        has_images, new_yandex_url = check_yandex_folder(clean_name)
                        if new_yandex_url and has_images:
                            logging.info(f"✅ Folder '{clean_name}' now on Yandex Disk: {new_yandex_url}")
                            return new_yandex_url
                        else:
                            logging.error(f"❌ Folder '{clean_name}' not found on Yandex Disk after sync or no images")
                    else:
                        logging.error(f"❌ Failed to sync folder '{clean_name}' to Yandex Disk")
                else:
                    logging.warning(f"❌ Failed to download folder from Google Drive for {clean_name}")
                return ''

        elif 'imgur.com' in hostname:
            album_match = re.search(r'imgur\.com/a/([a-zA-Z0-9_-]+)', folder_url)
            if album_match:
                if not container_number:
                    logging.warning("❌ Container number not provided for Imgur album")
                    return ''
                clean_name = container_number.replace('/', '_').replace('\\', '_')
                has_images, yandex_url = check_yandex_folder(clean_name)

                if yandex_url and has_images:
                    logging.info(f"✅ Folder '{clean_name}' already exists on Yandex Disk with required images: {yandex_url}")
                    return yandex_url
                else:
                    logging.info(f"❌ Folder '{clean_name}' not found on Yandex Disk or missing images. Downloading from Imgur...")
                    if download_imgur_album(folder_url, clean_name):
                        logging.info(f"🔄 Syncing folder '{clean_name}' to Yandex Disk...")
                        if sync_to_yandex_disk(clean_name):
                            has_images, new_yandex_url = check_yandex_folder(clean_name)
                            if new_yandex_url and has_images:
                                logging.info(f"✅ Folder '{clean_name}' now on Yandex Disk: {new_yandex_url}")
                                return new_yandex_url
                            else:
                                logging.error(f"❌ Folder '{clean_name}' not found on Yandex Disk after sync or no images")
                        else:
                            logging.error(f"❌ Failed to sync folder '{clean_name}' to Yandex Disk")
                    else:
                        logging.warning(f"❌ Failed to download Imgur album for {clean_name}")
                    return ''
            else:
                image_match = re.search(r'imgur\.com/([a-zAZ0-9]+)', folder_url)
                if image_match:
                    image_id = image_match.group(1)
                    return f"https://i.imgur.com/{image_id}.jpg"
                logging.warning(f"❌ Invalid Imgur URL: {folder_url}")
                return ''
        else:
            logging.warning(f"❌ Unsupported domain: {folder_url}")
            return ''
    except Exception as e:
        logging.error(f"❌ Error processing URL {folder_url}: {e}")
        return ''

# === Process row for multithreading ===
def process_row(idx, row, df, label):
    container_number = str(row['Номер контейнера']).strip()
    photo_url = str(row['Фото']).strip()

    if not is_supported_domain(photo_url):
        logging.warning(f"❌ Unsupported photo URL: {photo_url}")
        return idx, None

    parsed = urllib.parse.urlparse(photo_url)
    hostname = parsed.netloc.lower()

    if 'disk.yandex' in hostname or 'yadi.sk' in hostname:
        # Check if the URL points to a zip file
        try:
            params = {'public_key': photo_url}
            response = requests.get(yandex_api_url, params=params, proxies=proxies)
            response.raise_for_status()
            data = response.json()
            resource_type = data.get('type')
            if resource_type == 'file' and data.get('name', '').lower().endswith('.zip'):
                logging.debug(f"🔍 Yandex URL {photo_url} is a zip file for container {container_number}")
                clean_name = container_number.replace('/', '_').replace('\\', '_')
                if download_and_extract_yandex_zip(photo_url, clean_name):
                    new_yandex_url = f"{yandex_drivecont_url}/{urllib.parse.quote(clean_name, safe='')}"
                    logging.info(f"✅ Zip extracted and folder created for {container_number}: {new_yandex_url}")
                    return idx, new_yandex_url
                else:
                    logging.warning(f"❌ Failed to process zip file or no images found for {container_number}: {photo_url}")
                    return idx, None
        except requests.exceptions.HTTPError as e:
            logging.error(f"❌ HTTP error checking Yandex resource {photo_url}: {e}")
            return idx, None
        except Exception as e:
            logging.error(f"❌ Error checking Yandex resource {photo_url}: {e}")
            return idx, None

        # Otherwise, check if it's a folder with images
        has_images = check_for_images_in_folder(photo_url, '')
        if has_images:
            logging.info(f"✅ Yandex folder {photo_url} for container {container_number} contains images")
            return idx, photo_url
        else:
            logging.warning(f"❌ Yandex folder {photo_url} for container {container_number} found but contains no images")
            return idx, None

    if 'drive.google.com' in hostname or re.search(r'imgur\.com/a/', photo_url):
        clean_name = container_number.replace('/', '_').replace('\\', '_')
        has_images, yandex_url = check_yandex_folder(clean_name)

        if yandex_url and has_images:
            return idx, yandex_url
        else:
            source = 'Google Drive' if 'drive.google.com' in photo_url else 'Imgur'
            logging.info(f"❌ Folder '{clean_name}' not found on Yandex Disk or missing images. Downloading from {source}...")
            download_success = (
                download_gdrive_folder(photo_url, clean_name)
                if 'drive.google.com' in photo_url
                else download_imgur_album(photo_url, clean_name)
            )
            if download_success:
                logging.info(f"🔄 Syncing folder '{clean_name}' to Yandex Disk...")
                if sync_to_yandex_disk(clean_name):
                    has_images, new_yandex_url = check_yandex_folder(clean_name)
                    if new_yandex_url and has_images:
                        return idx, new_yandex_url
                    else:
                        logging.error(f"❌ Folder '{clean_name}' not found on Yandex Disk after sync or no images")
                else:
                    logging.error(f"❌ Failed to sync folder '{clean_name}' to Yandex Disk")
            else:
                logging.warning(f"❌ Failed to download folder from {source} for {clean_name}")
            return idx, None
    else:
        # Handle single Imgur image URLs
        image_match = re.search(r'imgur\.com/([a-zA-Z0-9]+)', photo_url)
        if image_match:
            image_id = image_match.group(1)
            return idx, f"https://i.imgur.com/{image_id}.jpg"
        logging.warning(f"❌ Invalid photo URL: {photo_url}")
        return idx, None

# === Process DataFrame ===
def process_dataframe(df, label):
    unnamed_cols = [col for col in df.columns if col.startswith('Unnamed')]
    df.drop(columns=unnamed_cols, inplace=True)

    required_cols = ['Цена для ОПТ', 'С НДС', 'Комментарий']
    if not all(col in df.columns for col in required_cols):
        logging.critical(f"❌ Missing required columns in {label}: {required_cols}")
        raise ValueError(f"Missing columns in {label}")

    df.rename(columns={'Цена для ОПТ': 'Цена'}, inplace=True)
    df.rename(columns={'С НДС': 'ЮР.Л'}, inplace=True)
    df['Цена'] = df['Цена'].apply(lambda x: x + 5000 if pd.notna(x) and isinstance(x, (int, float)) else x)
    df['ЮР.Л'] = df['ЮР.Л'].apply(lambda x: x + 5000 if pd.notna(x) and isinstance(x, (int, float)) else x)

    comment_idx = df.columns.get_loc('Комментарий')
    df.insert(comment_idx + 1, 'ИНФО', label)

    results = []
    with ThreadPoolExecutor() as executor:
        futures = [executor.submit(process_row, idx, row, df, label) for idx, row in df.iterrows()]
        for future in as_completed(futures):
            results.append(future.result())

    for idx, foto in results:
        with df_lock:
            if foto:
                df.at[idx, 'Фото'] = foto

    return df

# === Write sheet function ===
def write_sheet(ws, df, sheet_name, headers, start_row=1, include_header=True):
    if include_header:
        ws.append(headers)
        for cell in ws[ws.max_row]:
            cell.font = Font(bold=True)
            cell.alignment = Alignment(horizontal="center")

    photo_col = headers.index('Фото') + 1 if 'Фото' in headers else -1
    type_col = headers.index('Тип') + 1 if 'Тип' in headers else -1

    for row in dataframe_to_rows(df, index=False, header=False):
        ws.append(row)
        current_row = ws.max_row
        for col_idx, value in enumerate(row, start=1):
            cell = ws.cell(row=current_row, column=col_idx)
            if col_idx == photo_col and value and isinstance(value, str):
                cell.hyperlink = value
                cell.style = "Hyperlink"
            if col_idx == type_col and value and 'new' in str(value).lower():
                cell.fill = PatternFill(start_color="4472C4", end_color="4472C4", fill_type="solid")
                cell.font = Font(color="FFFFFF")

    last_row = ws.max_row
    ws.auto_filter.ref = f"A1:{get_column_letter(len(headers))}{last_row}"

    col_widths = {}
    for row in ws.iter_rows(min_row=1, max_row=last_row):
        for cell in row:
            col = get_column_letter(cell.column)
            val = str(cell.value) if cell.value else ""
            col_widths[col] = max(col_widths.get(col, 10), len(val) * 1.2)
    for col, width in col_widths.items():
        ws.column_dimensions[col].width = min(width, 100)
    if 'C' in col_widths:
        ws.column_dimensions['C'].width = 10

# === Read data from Google Sheets ===
try:
    mo_df = pd.read_excel(mo_url)
    logging.info(f"✅ Successfully read {len(mo_df)} rows from 'МО'")
except Exception as e:
    logging.critical(f"❌ Error reading 'МО': {e}")
    raise

try:
    msk_df = pd.read_excel(msk_url)
    logging.info(f"✅ Successfully read {len(msk_df)} rows from 'МСК'")
except Exception as e:
    logging.critical(f"❌ Error reading 'МСК': {e}")
    raise

# Process MSK and MO in parallel
def process_msk_mo():
    global msk_df, mo_df
    msk_df = process_dataframe(msk_df, "МСК")
    mo_df = process_dataframe(mo_df, "МО")

with ThreadPoolExecutor(max_workers=2) as executor:
    executor.submit(process_msk_mo)

# === Process other sheets (SPB, NSK, EKB) and collect container numbers ===
container_numbers = set()

# Add container numbers from MSK and MO
if 'Номер контейнера' in msk_df.columns:
    container_numbers.update(msk_df['Номер контейнера'].dropna().astype(str).str.strip().str.replace('/', '_').str.replace('\\', '_'))
if 'Номер контейнера' in mo_df.columns:
    container_numbers.update(mo_df['Номер контейнера'].dropna().astype(str).str.strip().str.replace('/', '_').str.replace('\\', '_'))

# Process other sheets and collect container numbers
other_dfs = {}
def process_other_sheet(key, config):
    url = base_export_url + config["gid"]
    label = config["label"]
    output_file = config["output_file"]
    
    try:
        df = pd.read_excel(url)
        logging.info(f"✅ Successfully read {len(df)} rows from '{label}'")
    except Exception as e:
        logging.critical(f"❌ Error reading '{label}': {e}")
        return

    df = process_dataframe(df, label)
    other_dfs[key] = df

    # Collect container numbers
    if 'Номер контейнера' in df.columns:
        with df_lock:
            container_numbers.update(df['Номер контейнера'].dropna().astype(str).str.strip().str.replace('/', '_').str.replace('\\', '_'))

    bu_20_df_other = df[
        df['Тип'].str.contains('20', case=False, na=False) &
        ~df['Тип'].str.contains('new', case=False, na=False)
    ]
    new_20_df_other = df[
        df['Тип'].str.contains('20', case=False, na=False) &
        df['Тип'].str.contains('new', case=False, na=False)
    ]
    bu_40_df_other = df[
        df['Тип'].str.contains('40', case=False, na=False) &
        ~df['Тип'].str.contains('new', case=False, na=False)
    ]
    new_40_df_other = df[
        df['Тип'].str.contains('40', case=False, na=False) &
        df['Тип'].str.contains('new', case=False, na=False)
    ]

    wb = Workbook()
    headers = list(df.columns)

    ws_all = wb.active
    ws_all.title = "ALL"
    ws_all.append(headers)
    for cell in ws_all[1]:
        cell.font = Font(bold=True)
        cell.alignment = Alignment(horizontal="center")

    ws_all.append([label])
    for cell in ws_all[ws_all.max_row]:
        cell.font = Font(bold=True)
        cell.alignment = Alignment(horizontal="center")
    write_sheet(ws_all, df, label, headers, ws_all.max_row + 1, False)

    wb.create_sheet(label)
    write_sheet(wb[label], df, label, headers)

    wb.create_sheet("(20 БУ)")
    write_sheet(wb["(20 БУ)"], bu_20_df_other, "(20 БУ)", headers)

    wb.create_sheet("(20 НОВЫЕ)")
    write_sheet(wb["(20 НОВЫЕ)"], new_20_df_other, "(20 НОВЫЕ)", headers)

    wb.create_sheet("(40 БУ)")
    write_sheet(wb["(40 БУ)"], bu_40_df_other, "(40 БУ)", headers)

    wb.create_sheet("(40 НОВЫЕ)")
    write_sheet(wb["(40 НОВЫЕ)"], new_40_df_other, "(40 НОВЫЕ)", headers)

    try:
        wb.save(output_file)
        logging.info(f"✅ File '{output_file}' successfully saved")
    except Exception as e:
        logging.critical(f"❌ Error saving file: {e}")
        raise

    folder = label.lower()
    os.makedirs(folder, exist_ok=True)
    categories_other = {
        "20 БУ": bu_20_df_other,
        "20 НОВЫЕ": new_20_df_other,
        "40 БУ": bu_40_df_other,
        "40 НОВЫЕ": new_40_df_other,
    }
    for cat, sub_df in categories_other.items():
        cat_wb = Workbook()
        cat_ws = cat_wb.active
        cat_ws.title = cat
        write_sheet(cat_ws, sub_df, cat, headers)
        cat_wb.save(os.path.join(folder, f"{cat}.xlsx"))

    print(f"✅ {label} processing completed. File saved as '{output_file}'")

with ThreadPoolExecutor() as executor:
    futures = [executor.submit(process_other_sheet, key, config) for key, config in other_sheets.items()]
    for future in as_completed(futures):
        future.result()

# === Fetch data from Yandex Disk (Клушинское) ===
type_mapping = {
    "10 футов": "10DC",
    "20 ФУТОВ НОВЫЕ": "20DC NEW",
    "20 футов": "20DC",
    "40 футов": "40DC",
    "40 футов новые": "40DC NEW",
    "Бытовка из контейнера": "BT",
    "Бытовки": "BT",
    "бытовка из контейнера": "BT",
    "Ячейки - 120": "CELL"
}
klush_data = []

try:
    params = {'public_key': yandex_disk_url, 'limit': 1000}
    response = requests.get(yandex_api_url, params=params, proxies=proxies)
    response.raise_for_status()
    root_data = response.json()
    root_items = root_data.get('_embedded', {}).get('items', [])
    logging.info(f"📁 Root folders on Yandex Disk ({yandex_disk_url}): {[item['name'] for item in root_items]}")

    klush_data_lock = Lock()
    bt_counter = [1]

    def process_folder(folder):
        if folder['type'] != 'dir':
            return
        folder_name = folder['name'].split('(')[0].strip()
        folder_type = None
        for key in type_mapping:
            if folder_name.lower() == key.lower():
                folder_type = type_mapping[key]
                break
        if not folder_type:
            logging.warning(f"⚠️ Unknown folder type: {folder_name}")
            return

        sub_path = folder['path'].lstrip('/').strip('/')
        sub_params = {'public_key': yandex_disk_url, 'path': '/' + sub_path if sub_path else '', 'limit': 1000}
        if sub_path == '':
            del sub_params['path']
        try:
            sub_response = requests.get(yandex_api_url, params=sub_params, proxies=proxies)
            sub_response.raise_for_status()
            sub_items = sub_response.json().get('_embedded', {}).get('items', [])
            logging.debug(f"📁 Subfolders in {folder_name}: {[item['name'] for item in sub_items]}")
        except requests.exceptions.HTTPError as e:
            if e.response.status_code == 404:
                logging.warning(f"❌ Folder '{folder_name}' not found on Yandex Disk (404). Skipping.")
                return
            raise
        except Exception as e:
            logging.error(f"❌ Error fetching data from folder '{folder_name}': {e}")
            return

        local_data = []

        def process_sub_folder(sub_folder):
            if sub_folder['type'] != 'dir':
                return None
            if 'БРОНЬ' in sub_folder['name'].upper():
                logging.info(f"⏭️ Skipped folder with 'БРОНЬ': {sub_folder['name']}")
                return None

            name_parts = sub_folder['name'].split(' - ', 1)
            container_number = name_parts[0].strip()
            price = None
            if len(name_parts) > 1:
                price_str = name_parts[1].split()[0].replace(',', '')
                if price_str.isdigit():
                    price = float(price_str) * 1000

            if folder_type == "BT":
                with klush_data_lock:
                    container_number = f"BT{bt_counter[0]}"
                    bt_counter[0] += 1

            sub_folder_path = sub_folder['path'].lstrip('/').strip('/')
            quoted_sub_folder_path = urllib.parse.quote(sub_folder_path, safe='')
            sub_folder_url = f"{yandex_disk_url}/{quoted_sub_folder_path}"

            return {
                'Номер контейнера': container_number,
                'Тип': folder_type,
                'Фото': sub_folder_url,
                'Терминал': 'Клушинское',
                'Цена': price,
                'ЮР.Л': price * 1.25 if price else None,
                'Комментарий': '',
                'ИНФО': 'Клуш(2)',
            }

        with ThreadPoolExecutor() as executor:
            futures = [executor.submit(process_sub_folder, sub_folder) for sub_folder in sub_items]
            for future in as_completed(futures):
                result = future.result()
                if result:
                    local_data.append(result)

        with klush_data_lock:
            klush_data.extend(local_data)

    with ThreadPoolExecutor() as executor:
        futures = [executor.submit(process_folder, folder) for folder in root_items]
        for future in as_completed(futures):
            future.result()

    klush_df = pd.DataFrame(klush_data)
    if not klush_data:
        logging.warning("⚠️ No data for Клуш(2). Creating empty DataFrame.")
        klush_df = pd.DataFrame(columns=['Номер контейнера', 'Тип', 'Фото', 'Терминал', 'Цена', 'ЮР.Л', 'Комментарий', 'ИНФО'])

except Exception as e:
    logging.critical(f"❌ Error fetching Yandex Disk data (Клушинское): {e}")
    raise

# === Clean outdated Yandex Disk folders ===
clean_yandex_disk_folders(container_numbers)

# === Clean temporary folder ===
if os.path.exists(DOWNLOAD_DIR):
    if robust_rmtree(DOWNLOAD_DIR):
        logging.info(f"🗑️ Temporary folder {DOWNLOAD_DIR} deleted")
    else:
        logging.error(f"❌ Failed to delete temporary folder {DOWNLOAD_DIR}. Continuing execution...")

# === Create Excel file for MSK ===
combined_df = pd.concat([msk_df, mo_df, klush_df], ignore_index=True)
bu_20_df = combined_df[
    combined_df['Тип'].str.contains('20', case=False, na=False) &
    ~combined_df['Тип'].str.contains('new', case=False, na=False)
]
new_20_df = combined_df[
    combined_df['Тип'].str.contains('20', case=False, na=False) &
    combined_df['Тип'].str.contains('new', case=False, na=False)
]
bu_40_df = combined_df[
    combined_df['Тип'].str.contains('40', case=False, na=False) &
    ~combined_df['Тип'].str.contains('new', case=False, na=False)
]
new_40_df = combined_df[
    combined_df['Тип'].str.contains('40', case=False, na=False) &
    combined_df['Тип'].str.contains('new', case=False, na=False)
]
graf_df = combined_df[combined_df['Комментарий'].astype(str).str.contains('графит', case=False, na=False)]

wb = Workbook()
headers = list(msk_df.columns)

ws_all = wb.active
ws_all.title = "ALL"
ws_all.append(headers)
for cell in ws_all[1]:
    cell.font = Font(bold=True)
    cell.alignment = Alignment(horizontal="center")

ws_all.append(["МСК"])
for cell in ws_all[ws_all.max_row]:
    cell.font = Font(bold=True)
    cell.alignment = Alignment(horizontal="center")
write_sheet(ws_all, msk_df, "МСК", headers, ws_all.max_row + 1, False)

ws_all.append(["МО"])
for cell in ws_all[ws_all.max_row]:
    cell.font = Font(bold=True)
    cell.alignment = Alignment(horizontal="center")
write_sheet(ws_all, mo_df, "МО", headers, ws_all.max_row + 1, False)

ws_all.append(["Клуш(2)"])
for cell in ws_all[ws_all.max_row]:
    cell.font = Font(bold=True)
    cell.alignment = Alignment(horizontal="center")
write_sheet(ws_all, klush_df, "Клуш(2)", headers, ws_all.max_row + 1, False)

wb.create_sheet("МСК")
write_sheet(wb["МСК"], msk_df, "МСК", headers)

wb.create_sheet("МО")
write_sheet(wb["МО"], mo_df, "МО", headers)

wb.create_sheet("Клуш(2)")
write_sheet(wb["Клуш(2)"], klush_df, "Клуш(2)", headers)

wb.create_sheet("(20 БУ)")
write_sheet(wb["(20 БУ)"], bu_20_df, "(20 БУ)", headers)

wb.create_sheet("(20 НОВЫЕ)")
write_sheet(wb["(20 НОВЫЕ)"], new_20_df, "(20 НОВЫЕ)", headers)

wb.create_sheet("(40 БУ)")
write_sheet(wb["(40 БУ)"], bu_40_df, "(40 БУ)", headers)

wb.create_sheet("(40 НОВЫЕ)")
write_sheet(wb["(40 НОВЫЕ)"], new_40_df, "(40 НОВЫЕ)", headers)

try:
    wb.save(msk_output_file)
    logging.info(f"✅ File '{msk_output_file}' successfully saved")
except Exception as e:
    logging.critical(f"❌ Error saving file: {e}")
    raise

# Add separate folders and files for MSK
folder = "msk"
os.makedirs(folder, exist_ok=True)
categories = {
    "20 БУ": bu_20_df,
    "20 НОВЫЕ": new_20_df,
    "40 БУ": bu_40_df,
    "40 НОВЫЕ": new_40_df,
    "графитовые": graf_df
}
for cat, sub_df in categories.items():
    cat_wb = Workbook()
    cat_ws = cat_wb.active
    cat_ws.title = cat
    write_sheet(cat_ws, sub_df, cat, headers)
    cat_wb.save(os.path.join(folder, f"{cat}.xlsx"))

print(f"✅ MSK processing completed. File saved as '{msk_output_file}'")
