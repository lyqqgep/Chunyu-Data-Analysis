import re
import time
import random
import openpyxl
import os
import threading
import requests
import urllib3  # 新增：用于忽略警告
from playwright.sync_api import sync_playwright

# 忽略 InsecureRequestWarning 警告
urllib3.disable_warnings(urllib3.exceptions.InsecureRequestWarning)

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

# 保存路径配置 (回归原始设置)
SAVE_FOLDER = os.path.abspath("./Tripadvisor_Chairman Mao Memorial Hall (Maozhuxi Jiniantang).xlsx")
IMAGE_FOLDER = os.path.abspath("./images_Chairman Mao Memorial Hall (Maozhuxi Jiniantang).xlsx")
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

        headers = ['目的地名称', '城市', '用户', '发布地', '贡献数', '地址', '评论数', '总点赞', '该评论点赞', '日期',
                   '评分', '位置', '服务', '清洁度', '图片数', '评论内容']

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

            browser = p.chromium.connect_over_cdp(
                "http://127.0.0.1:9222"
            )

            context = browser.contexts[0]

            if context.pages:
                page = context.pages[0]
            else:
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

                # 增加滚动深度，确保底部翻页按钮被渲染
                page.mouse.wheel(0, 3000)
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

                cards = []

                for _ in range(10):

                    cards = page.query_selector_all(
                        'div[data-automation="reviewCard"]'
                    )

                    if len(cards) > 0:
                        break

                    print("等待评论加载...")
                    time.sleep(2)

                print("最终评论数:", len(cards))
                print(f"✅ 第{page_num}页找到 {len(cards)} 条评论")

                for card_idx, card in enumerate(cards):
                    try:
                        # 1. 用户名：
                        name = safe_get_text(card, 'span > a[href*="/Profile/"]') or \
                               safe_get_text(card, 'a[data-testid="reviewer-name"]') or \
                               safe_get_text(card, '.ui_header_link') or "Anonymous"

                        # 2. 发布地：
                        loc = "Unknown"
                        contrib_node = card.query_selector('span:has-text("contributions")')
                        if contrib_node:
                            parent_container = contrib_node.evaluate_handle("node => node.parentElement")
                            if parent_container:
                                full_text = parent_container.as_element().inner_text()
                                temp_loc = full_text.replace(name, "").split("contributions")[0].strip()
                                temp_loc = re.sub(r'^[·•\s]+', '', temp_loc).strip()
                                if temp_loc:
                                    loc = temp_loc

                        if loc == "Unknown" or loc == "":
                            loc = safe_get_text(card, 'span[data-testid="reviewer-location"]') or "Unknown"

                        # 3. 贡献数：
                        contributions = "0"
                        contrib_elem = card.query_selector('span:has-text("contributions")')
                        if contrib_elem:
                            raw_contrib = contrib_elem.inner_text()
                            match = re.search(r'(\d+)', raw_contrib.replace(',', ''))
                            if match:
                                contributions = match.group(1)

                        # 4. 日期
                        date = "Unknown"
                        date_elem = card.query_selector(
                            'span[data-published-date], span[data-automation="reviewDate"], time, span[class*="ratingDate"]')
                        if date_elem:
                            date = clean_text(date_elem.get_attribute("data-published-date") or date_elem.inner_text())

                        # 5. 评论内容
                        content = safe_get_text(card, 'span[data-testid="review-text"], span[class*="JguWG"]')

                        # 6. 点赞数
                        likes = "0"
                        like_elem = card.query_selector('button[aria-label*="helpful vote"]')
                        if like_elem:
                            num_span = like_elem.query_selector('span.biGQs')
                            if num_span: likes = num_span.inner_text().strip()

                        # 7. 评分
                        ratings_data = card.evaluate("""node => {
                            const res = { main: "0", l: "N/A", s: "N/A", c: "N/A" };
                            let mSvg = node.querySelector('svg[data-automation="bubbleRatingImage"]');
                            res.main = mSvg?.querySelector('title')?.textContent?.match(/\\d/)?.[0] || "0";
                            return res;
                        }""")

                        # 8. 图片处理
                        img_urls = []
                        imgs = card.query_selector_all('img[src*="photo"]')
                        for im in imgs:
                            src = im.get_attribute("src")
                            if src and "avatar" not in src.lower(): img_urls.append(src)
                        if img_urls:
                            download_images(img_urls, os.path.join(IMAGE_FOLDER, location_id),
                                            f"p{page_num}_c{card_idx}")

                        # 写入列表
                        temp_reviews.append([
                            location_name, "Beijing", name, loc, contributions,
                            "0", "0", "0", likes, date,
                            ratings_data['main'], "N/A", "N/A", "N/A",
                            str(len(img_urls)), content
                        ])

                        if len(temp_reviews) >= 10:
                            save_excel_append(temp_reviews, location_name, location_id)
                            temp_reviews = []

                    except Exception as e:
                        print(f"⚠️ 解析单条评论失败: {e}")
                        continue

                # --- 强化版翻页检测逻辑 ---
                # 替代原来的 if next_btn ... else ... 部分
                next_btn = page.query_selector(
                    'a[aria-label="Next page"], a[data-testid="pagination-next"], button:has-text("Next")')

                if next_btn and next_btn.is_visible():
                    # 自动点击
                    next_btn.click()
                    time.sleep(random.uniform(5, 10))
                    page_num += 1
                else:
                    # 进入手动模式：脚本暂停，等待您翻页后按回车
                    print(f"\n⚠️ 第 {page_num} 页未检测到下一页按钮，请手动点击下一页（如果存在）")
                    print("完成后按 Enter 键继续...")
                    input()
                    # 注意：您手动点击后，页面已经跳转，无需再点击
                    page_num += 1
                    time.sleep(3)
                    continue  # 重新开始循环，抓取新的一页

            if temp_reviews:
                save_excel_append(temp_reviews, location_name, location_id)

            browser.close()
    except Exception as e:
        print(f"❌ 运行异常: {e}")
    return True


def worker(url, semaphore):
    with semaphore: crawl(url)


def main():
    if not os.path.exists("Chairman Mao Memorial Hall (Maozhuxi Jiniantang).xlsx"): return
    wb = openpyxl.load_workbook("Chairman Mao Memorial Hall (Maozhuxi Jiniantang).xlsx")
    urls = [wb.active.cell(i, 2).value for i in range(2, wb.active.max_row + 1) if wb.active.cell(i, 2).value]
    # 注意：并发过高（如10个窗口）极易导致全线被封 IP，建议下调到 3-5
    semaphore = threading.Semaphore(1)
    threads = []
    for url in urls:
        t = threading.Thread(target=worker, args=(url, semaphore))
        t.start()
        threads.append(t)
    for t in threads: t.join()


if __name__ == "__main__":
    main()