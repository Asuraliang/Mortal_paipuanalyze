import undetected_chromedriver as webdriver
from urllib.parse import unquote
from selenium.webdriver.common.by import By
from selenium.webdriver.support.ui import WebDriverWait
from selenium.webdriver.support import expected_conditions as EC
from selenium.common.exceptions import TimeoutException, StaleElementReferenceException, NoSuchElementException
import time
import os
import openpyxl
import configparser
from openpyxl import Workbook

# --- 1. 配置区 ---
config = configparser.ConfigParser()
config.read('config.ini',encoding='utf-8')
EXCEL_FILENAME = config.get('info','EXCEL_FILENAME')  # 保存的Excel名称
RECORDS_TO_PROCESS = int(config.get('info','RECORDS_TO_PROCESS'))  # 查询的场数
MAX_RETRIES = int(config.get('info','MAX_RETRIES'))  # 失败重复次数
URL_TO_OPEN = config.get('info','URL_TO_OPEN') # 牌谱屋主页
print(EXCEL_FILENAME,RECORDS_TO_PROCESS,MAX_RETRIES,URL_TO_OPEN)

# --- 2. 浏览器与Excel初始化 ---
options = webdriver.ChromeOptions()
options.add_argument("--disable-popup-blocking")
print("正在启动浏览器...")
driver = webdriver.Chrome(options=options)
driver.maximize_window()

print(f"准备Excel文件: {EXCEL_FILENAME}...")
if not os.path.exists(EXCEL_FILENAME):
    workbook = Workbook()
    sheet = workbook.active
    sheet.title = "ScrapedData"
    sheet.append(["牌谱链接","Rating", "一致率", "Total","Mortal解析链接"])
else:
    workbook = openpyxl.load_workbook(EXCEL_FILENAME)
sheet = workbook.active

# --- 可复用的Cloudflare处理函数 (保持不变) ---
def handle_cloudflare(driver_instance):
    try:
        print("检查是否存在Cloudflare验证...")
        cloudflare_iframe_selector = (By.CSS_SELECTOR, "iframe[src*='challenges.cloudflare.com']")
        iframe = WebDriverWait(driver_instance, 5).until(EC.presence_of_element_located(cloudflare_iframe_selector))
        driver_instance.switch_to.frame(iframe)
        print("发现Cloudflare验证，正在处理...")
        checkbox_selector = (By.CSS_SELECTOR, "input[type='checkbox']")
        checkbox = WebDriverWait(driver_instance, 15).until(EC.element_to_be_clickable(checkbox_selector))
        try:
            checkbox.click()
        except Exception:
            driver_instance.execute_script("arguments[0].click();", checkbox)
        driver_instance.switch_to.default_content()
        WebDriverWait(driver_instance, 60).until(EC.invisibility_of_element_located(cloudflare_iframe_selector))
        print("✅ Cloudflare验证成功。")
        return True
    except TimeoutException:
        print("未发现Cloudflare验证。")
        return False

def decode_mjai_url(encoded_url):
    """解码mjai.ekyu.moe的加密URL"""
    base_url = "https://game.maj-soul.com/1/"
    # 提取url参数后的部分
    url_part = encoded_url.split("url=")[1]
    # 进行URL解码
    decoded_url = unquote(url_part)
    # 确保返回完整URL
    if not decoded_url.startswith(base_url):
        decoded_url = base_url + decoded_url.lstrip("/")
    return decoded_url

try:
    # --- 3. 打开主页面并滚动加载 ---
    print("打开主页面...")
    driver.get(URL_TO_OPEN)
    
    ai_review_button_selector = "a[title='AI 检讨']"
    main_window_handle = driver.current_window_handle
    processed_hrefs = set()
    stall_counter = 0

    while len(processed_hrefs) < RECORDS_TO_PROCESS:
        time.sleep(2)
        buttons_in_view = driver.find_elements(By.CSS_SELECTOR, ai_review_button_selector)
        tasks = []
        for button in buttons_in_view:
            try:
                href = button.get_attribute('href')
                if href and href not in processed_hrefs:
                    tasks.append(href)
            except StaleElementReferenceException: continue
        if not tasks:
            stall_counter += 1
            print(f"当前屏幕无新任务，尝试滚动... (第 {stall_counter}/3 次尝试)")
            if stall_counter >= 3:
                print("连续3次未发现新任务，处理结束。")
                break
        else:
            stall_counter = 0
            print(f"发现 {len(tasks)} 个新任务，开始处理...")
            for href_task in tasks:
                if len(processed_hrefs) >= RECORDS_TO_PROCESS: break
                
                success = False
                for attempt in range(MAX_RETRIES):
                    try:
                        print(f"\n--- [ 正在处理总第 {len(processed_hrefs) + 1} 条 (尝试 {attempt + 1}/{MAX_RETRIES}) ] ---")
                        
                        button_selector = f"a[href='{href_task}']"
                        button_to_click = WebDriverWait(driver, 10).until(EC.presence_of_element_located((By.CSS_SELECTOR, button_selector)))
                        driver.execute_script("arguments[0].click();", button_to_click)
                        
                        WebDriverWait(driver, 10).until(EC.number_of_windows_to_be(2))
                        new_window_handle = [h for h in driver.window_handles if h != main_window_handle][0]
                        driver.switch_to.window(new_window_handle)
                        
                        wait = WebDriverWait(driver, 15)
                        first_element = wait.until(EC.any_of(
                            EC.presence_of_element_located((By.NAME, "submitBtn")),
                            EC.presence_of_element_located((By.CSS_SELECTOR, "iframe[src*='challenges.cloudflare.com']"))
                        ))

                        if first_element.get_attribute("name") == "submitBtn":
                            print("检测到'提交'按钮，直接点击。")
                            time.sleep(10)
                            submit_button = WebDriverWait(driver, 5).until(EC.element_to_be_clickable((By.NAME, "submitBtn")))
                            submit_button.click()
                        else:
                            print("检测到Cloudflare，开始处理验证...")
                            handle_cloudflare(driver)
                            print("Cloudflare已处理，现在点击'提交'按钮...")
                            submit_button = WebDriverWait(driver, 20).until(EC.element_to_be_clickable((By.NAME, "submitBtn")))
                            submit_button.click()
                        print("✅ 提交按钮已点击。")

                        rating_xpath = "//td[text()='Rating']/following-sibling::td"
                        matches_xpath = "//td[text()='Matches/total']/following-sibling::td"
                        rating_element = WebDriverWait(driver, 20).until(EC.presence_of_element_located((By.XPATH, rating_xpath)))
                        matches_element = WebDriverWait(driver, 20).until(EC.presence_of_element_located((By.XPATH, matches_xpath)))
                        WebDriverWait(driver, 15).until(lambda d: rating_element.get_attribute('textContent').strip() != "")
                        WebDriverWait(driver, 15).until(lambda d: matches_element.get_attribute('textContent').strip() != "")
                        murl=driver.current_url
                        gameurl=decode_mjai_url(href_task)
                        
                        rating_text = rating_element.get_attribute('textContent')
                        matches_text = matches_element.get_attribute('textContent')
                        
                        rating_value = float(rating_text)
                        total_value = int(matches_text.split('/')[1].split('=')[0].strip())
                        matches_percentage = matches_text.split('=')[1].strip()
                        
                        sheet.append([gameurl, rating_value, matches_percentage, total_value, murl])
                        print(f"✅ 数据已暂存: Rating={rating_value}, Total={total_value}")
                        success = True # 标记为成功
                        
                    except Exception as e:
                        print(f"处理此条记录时发生错误 (尝试 {attempt + 1}/{MAX_RETRIES}): {type(e).__name__}")
                    
                    # === 【核心改动】引入 finally 模块 ===
                    finally:
                        # 无论本次尝试成功或失败，都确保关闭窗口并切回主页
                        if len(driver.window_handles) > 1:
                            driver.close()
                        driver.switch_to.window(main_window_handle)
                        time.sleep(1)

                    if success:
                        processed_hrefs.add(href_task) # 成功后才加入记忆
                        break # 跳出重试循环
                
                # 如果所有重试都失败了，将任务标记为已处理，防止无限循环
                if not success:
                    print(f"记录 {href_task} 重试 {MAX_RETRIES} 次后仍然失败，将永久跳过。")
                    processed_hrefs.add(href_task)

                if len(processed_hrefs) >= RECORDS_TO_PROCESS: break
        
        if len(processed_hrefs) >= RECORDS_TO_PROCESS: break
        driver.execute_script("window.scrollBy(0, window.innerHeight);")
    
    # --- 5. 最终保存 ---
    print(f"\n--- 共处理 {len(processed_hrefs)} 条记录，正在一次性保存到Excel文件... ---")
    workbook.save(EXCEL_FILENAME)
    print(f"✅ 文件已成功保存到 {EXCEL_FILENAME}")
    
    print(f"\n🎉🎉🎉 恭喜,我们完成了！")
    input("请按 Enter 键关闭浏览器...")

except Exception as e:
    print(f"脚本执行出错: {type(e).__name__} - {e}")
    input("脚本出错，请检查浏览器当前页面状态，然后按 Enter 键退出...")
finally:
    driver.quit()
    print("浏览器已关闭。")
