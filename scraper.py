import os
import requests # type: ignore
from bs4 import BeautifulSoup # type: ignore
from urllib.parse import urljoin, urlparse
from openpyxl import Workbook, load_workbook # type: ignore

class ImageDownloader:
    def __init__(self):
        self.downloaded = set()

    def rename_filename(self, name):
        return name.strip('/').replace('/', '-').replace(' ', '-').replace('?', '')

    def create_folder(self, name):
        path = os.path.join("images", name)
        os.makedirs(path, exist_ok=True)
        return path

    def download(self, images, folder_name, name):
        folder_path = self.create_folder(folder_name)
        local_paths = []
        for i, url in enumerate(images):
            if url in self.downloaded:
                continue
            try:
                ext = os.path.splitext(urlparse(url).path)[1] or ".jpg"
                filename = os.path.basename(urlparse(url).path)
                image_path = os.path.join(folder_path, filename)
                response = requests.get(url)
                if response.status_code == 200:
                    with open(image_path, "wb") as f:
                        f.write(response.content)
                    self.downloaded.add(url)
                    local_paths.append((url, image_path))
            except Exception as e:
                print(f"Failed to download image: {url} | Error: {e}")
        return local_paths

class ExcelFile:
    def __init__(self):
        self.file_name = "image_data.xlsx"
        if not os.path.exists(self.file_name):
            self.wb = Workbook()
            self.sheet = self.wb.active
            self.sheet.title = "Image Info"
            self.sheet.append(["Image URL", "Alt Text", "Page URL"])
            self.wb.save(self.file_name)
        self.wb = load_workbook(self.file_name)
        self.sheet = self.wb.active

    def add_data(self, image_url, alt_text, page_url):
        self.sheet.append([image_url, alt_text, page_url])
        self.wb.save(self.file_name)

class PageParser:
    def __init__(self, domain="https://www.propero.in"):
        self.domain = domain

    def get_full_url(self, src):
        if src.startswith('//'):
            return 'https:' + src
        elif src.startswith('/'):
            return self.domain + src
        elif src.startswith('http'):
            return src
        return None

    def parse_images(self, url):
        try:
            soup = BeautifulSoup(requests.get(url).text, 'html.parser')
            image_info = []
            for img in soup.find_all('img'):
                src = img.get('src', '')
                full_url = self.get_full_url(src)
                alt_text = img.get('alt', '').strip()
                if full_url:
                    image_info.append((full_url, alt_text))
            return image_info
        except Exception as e:
            print(f"Error parsing images from {url}: {e}")
            return []

    def extract_internal_links(self, url):
        try:
            soup = BeautifulSoup(requests.get(url).text, 'html.parser')
            links = set()
            for a in soup.find_all('a'):
                href = a.get('href')
                if href and href.startswith('/'):
                    full_url = urljoin(url, href)
                    links.add(full_url)
            return list(links)
        except Exception as e:
            print(f"Error parsing links from {url}: {e}")
            return []

class WebScraper:
    def __init__(self, base_url):
        self.base_url = base_url.rstrip('/')
        self.domain = urlparse(base_url).netloc
        self.visited = set()
        self.downloader = ImageDownloader()
        self.parser = PageParser(domain=f"https://{self.domain}")
        self.excel = ExcelFile()

    def get_name_from_url(self, url):
        return self.downloader.rename_filename(urlparse(url).path.split("/")[-1] or "home")

    def is_internal(self, url):
        return urlparse(url).netloc == self.domain

    def process_page(self, url):
        if url in self.visited:
            return
        print(f"Processing: {url}")
        self.visited.add(url)

        slug = self.get_name_from_url(url)
        image_info = self.parser.parse_images(url)
        image_urls = [img_url for img_url, _ in image_info]
        self.downloader.download(image_urls, slug, slug)

        for image_url, alt_text in image_info:
            self.excel.add_data(image_url, alt_text, url)

        for link in self.parser.extract_internal_links(url):
            if self.is_internal(link) and link not in self.visited:
                self.process_page(link)

    def run(self):
        self.process_page(self.base_url)

    def delete_empty_folders(self, base_dir):
        for root, dirs, files in os.walk(base_dir, topdown=False):
            if not files and not dirs:
                os.rmdir(root)
                print(f"Deleted empty folder: {root}")

if __name__ == "__main__":
    scraper = WebScraper("https://www.propero.in/")
    scraper.run()
    scraper.delete_empty_folders("images")
