import re
import time
import random
import openpyxl
import os
import threading
import requests
from playwright.sync_api import sync_playwright

# ================= 全局配置 =================
failed_locations = []
success_locations = []
proxies = [
    "http://127.0.0.1:7890",  # 请根据实际代理地址修改
]
lock = threading.Lock()

# 防检测浏览器参数
BROWSER_ARGS = [
    "--disable-blink-features=AutomationControlled",
    "--disable-dev-shm-usage",
    "--no-sandbox",
    "--disable-gpu",
    "--user-agent=Mozilla/5.0 (Windows NT 10.0; Win64; x64) AppleWebKit/537.36 (KHTML, like Gecko) Chrome/122.0.0.0 Safari/537.36"
]

# 保存路径配置
SAVE_FOLDER = os.path.abspath("./Tripadvisor_1")
IMAGE_FOLDER = os.path.abspath("./images_1")
os.makedirs(SAVE_FOLDER, exist_ok=True)
os.makedirs(IMAGE_FOLDER, exist_ok=True)


# ================= 工具函数 =================
def parse_tripadvisor_url(url):
    geo_match = re.search(r'g(\d+)', url)
    loc_match = re.search(r'd(\d+)', url)
    return (geo_match.group(1), loc_match.group(1)) if geo_match and loc_match else (None, None)


def clean_text(text):
    if not text: return ""
    clean = re.sub(r'[\x00-\x1f\x7f-\x9f\n\r\t]', ' ', text)
    clean = re.sub(r'[^\x20-\x7E\u4e00-\u9fa5，。！？、；：""''（）【】]', '', clean)
    return clean.strip()


def safe_get_text(element, selector):
    if not element: return ""
    try:
        target = element.query_selector(selector)
        if target:
            return target.inner_text().strip()
    except:
        try:
            return target.evaluate("node => node.textContent").strip()
        except:
            pass
    return ""


def download_images(img_urls, save_dir, prefix):
    if not img_urls: return
    os.makedirs(save_dir, exist_ok=True)
    headers = {'User-Agent': 'Mozilla/5.0 (Windows NT 10.0; Win64; x64) AppleWebKit/537.36'}
    proxy_conf = {'http': proxies[0], 'https': proxies[0]} if proxies else None
    for i, url in enumerate(img_urls):
        try:
            if 'photo-' in url and 'photo-o' not in url:
                url = re.sub(r'photo-[a-z]\d+', 'photo-o', url)
            resp = requests.get(url, headers=headers, proxies=proxy_conf, timeout=15, stream=True, verify=False)
            if resp.status_code == 200:
                file_path = os.path.join(save_dir, f"{prefix}_{i}.jpg")
                with open(file_path, "wb") as f:
                    for chunk in resp.iter_content(8192): f.write(chunk)
        except:
            pass


def save_excel_append(data, name, loc_id):
    """线程安全的Excel保存（追加模式）"""
    if not data: return False
    with lock:
        safe_name = re.sub(r'[\\/:*?"<>|]', '-', clean_text(name))[:50]
        file_path = os.path.join(SAVE_FOLDER, f"{safe_name}_{loc_id}.xlsx")

        # 更新表头，加入贡献数列
        headers = ['目的地名称', '城市', '用户', '发布地', '贡献数', '地址', '评论数', '总点赞', '该评论点赞', '日期',
                   '评分', '位置',
                   '服务', '清洁度', '图片数', '评论内容']

        if os.path.exists(file_path):
            wb = openpyxl.load_workbook(file_path)
            ws = wb.active
        else:
            wb = openpyxl.Workbook()
            ws = wb.active
            ws.append(headers)

        for row in data:
            ws.append(row)

        wb.save(file_path)
        return True


# ================= 核心爬虫 =================
def crawl(url):
    geo_id, location_id = parse_tripadvisor_url(url)
    if not geo_id or not location_id: return []

    temp_reviews = []
    location_name = ""

    try:
        with sync_playwright() as p:
            browser = p.chromium.launch(headless=False, args=BROWSER_ARGS)
            context = browser.new_context(viewport={"width": 1920, "height": 1080})
            page = context.new_page()

            print(f"🌐 开始抓取 | ID: {location_id}")
            page.goto(url, wait_until="networkidle", timeout=60000)

            try:
                title = page.title()
                location_name = clean_text(title.split(" - ")[0]) if " - " in title else clean_text(title)
            except:
                location_name = f"Loc_{location_id}"

            page_num = 1
            while True:
                print(f"📄 正在处理第 {page_num} 页评论")
                page.mouse.wheel(0, 1500)
                time.sleep(2)

                try:
                    more_btns = page.query_selector_all(
                        'span:has-text("Read more"), span:has-text("More"), button:has-text("Read more")')
                    for btn in more_btns:
                        if btn.is_visible():
                            time.sleep(0.5)
                            btn.click(force=True)
                    time.sleep(1)
                except:
                    pass

                cards = page.query_selector_all('div[data-automation="reviewCard"], div[data-testid="review-card"]')
                print(f"✅ 第{page_num}页找到 {len(cards)} 条评论")

                for card_idx, card in enumerate(cards):
                    try:
                        # ---------------- 用户信息提取 (针对 Michael D 截图优化) ----------------

                        # 1. 用户名：查找含有 profile 链接的文本
                        name = safe_get_text(card, 'span > a[href*="/Profile/"]') or \
                               safe_get_text(card, 'a[data-testid="reviewer-name"]') or \
                               safe_get_text(card, '.ui_header_link') or "Anonymous"

                        # 2. 发布地：通常在用户名下方，或者在特定图标旁边
                        loc = safe_get_text(card, 'span[data-testid="reviewer-location"]') or \
                              safe_get_text(card, '.userLoc') or "Unknown"

                        # 3. 贡献数：寻找包含 "contributions" 的文本，并提取数字
                        contributions = "0"
                        contrib_elem = card.query_selector('span:has-text("contributions")')
                        if contrib_elem:
                            raw_contrib = contrib_elem.inner_text()
                            match = re.search(r'(\d+)', raw_contrib.replace(',', ''))
                            if match:
                                contributions = match.group(1)
                        # -----------------------------------------------------------------------

                        # 2. 日期 (不许动)
                        date = "Unknown"
                        date_elem = card.query_selector(
                            'span[data-published-date], span[data-automation="reviewDate"], time, span[class*="ratingDate"]')
                        if date_elem:
                            date = clean_text(date_elem.get_attribute("data-published-date") or date_elem.inner_text())
                        if date == "Unknown":
                            written_div = card.query_selector('div:has-text("Written")')
                            if written_div:
                                match = re.search(r'Written\s+(.+)', written_div.inner_text())
                                if match: date = clean_text(match.group(1))

                        # 3. 评论内容 (不许动)
                        content = safe_get_text(card,
                                                'span[data-testid="review-text"], span[data-automation="reviewText"], span[class*="JguWG"]')

                        # 4. 点赞数 (不许动)
                        likes = "0"
                        like_elem = card.query_selector('button[aria-label*="helpful vote"]')
                        if like_elem:
                            num_span = like_elem.query_selector('span.biGQs')
                            if num_span:
                                likes = num_span.inner_text().strip()
                        if likes == "0":
                            like_span = card.query_selector('span.kLqdM')
                            if like_span:
                                likes = like_span.inner_text().strip()
                        if likes == "0":
                            like_text_btn = card.query_selector('button:has-text("Helpful")')
                            if like_text_btn:
                                like_raw = like_text_btn.inner_text()
                                match = re.search(r'(\d+)', like_raw)
                                if match:
                                    likes = match.group(1)

                        # 5. 评分 (不许动)
                        ratings_data = card.evaluate("""node => {
                            const res = { main: "0", l: "N/A", s: "N/A", c: "N/A" };
                            let mSvg = node.querySelector('svg[data-automation="bubbleRatingImage"]');
                            res.main = mSvg?.querySelector('title')?.textContent?.match(/\\d/)?.[0] || "0";
                            let items = node.querySelectorAll('div[class*="rating"], div[class*="label"]');
                            items.forEach(i => {
                                let txt = i.textContent.toLowerCase();
                                let s = i.querySelector('svg')?.querySelector('title')?.textContent?.match(/\\d/)?.[0];
                                if (s) {
                                    if (txt.includes('location')) res.l = s;
                                    if (txt.includes('service')) res.s = s;
                                    if (txt.includes('cleanliness')) res.c = s;
                                }
                            });
                            return res;
                        }""")

                        # 6. 图片处理 (不许动)
                        img_urls = []
                        imgs = card.query_selector_all('img[src*="photo"]')
                        for im in imgs:
                            src = im.get_attribute("src")
                            if src and "avatar" not in src.lower(): img_urls.append(src)
                        if img_urls:
                            download_images(img_urls, os.path.join(IMAGE_FOLDER, location_id),
                                            f"p{page_num}_c{card_idx}")

                        # 添加到暂存列表 (确保列对应：用户, 发布地, 贡献数)
                        temp_reviews.append([
                            location_name, "Beijing", name, loc, contributions,
                            "0", "0", "0", likes, date,
                            ratings_data['main'], ratings_data['l'], ratings_data['s'], ratings_data['c'],
                            str(len(img_urls)), content
                        ])

                        if len(temp_reviews) >= 10:
                            save_excel_append(temp_reviews, location_name, location_id)
                            print(f"💾 已实时保存 10 条评论 (ID: {location_id})")
                            temp_reviews = []

                    except Exception as e:
                        print(f"⚠️ 解析单条评论失败: {str(e)[:50]}")
                        continue

                next_btn = page.query_selector('a[aria-label="Next page"]')
                if next_btn and next_btn.is_visible():
                    next_btn.click()
                    time.sleep(random.uniform(8, 12))
                    page_num += 1
                else:
                    break

            if temp_reviews:
                save_excel_append(temp_reviews, location_name, location_id)

            browser.close()
    except Exception as e:
        print(f"❌ 运行异常: {e}")

    return True


# ================= 线程管理 =================
def worker(url, semaphore):
    with semaphore:
        crawl(url)


def main():
    if not os.path.exists("id.xlsx"):
        print("❌ 未找到 id.xlsx")
        return
    wb = openpyxl.load_workbook("id.xlsx")
    urls = [wb.active.cell(i, 2).value for i in range(2, wb.active.max_row + 1) if wb.active.cell(i, 2).value]

    semaphore = threading.Semaphore(10)

    threads = []
    for url in urls:
        t = threading.Thread(target=worker, args=(url, semaphore))
        t.start()
        threads.append(t)
        time.sleep(1)

    for t in threads: t.join()
    print("✨ 全部任务处理完毕。")


if __name__ == "__main__":
    main()