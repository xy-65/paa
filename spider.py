
from Ctrip_Spider import BrowserInitializer
from Ctrip_Spider.logger import Logger
from Ctrip_Spider.click_simulator import ClickSimulator
from Ctrip_Spider.data_crawler import DataCrawler
from Ctrip_Spider.concurrent_crawler import ConcurrentCrawler
from Ctrip_Spider.request_optimizer import RequestOptimizer
from Ctrip_Spider.scraper import Scraper
from selenium.webdriver.support import expected_conditions as ec
from selenium.webdriver.common.by import By
from selenium.common import StaleElementReferenceException
import pandas as pd
import os
import re

# 定义一个函数来过滤非法字符
def remove_illegal_characters(text):
    # 使用正则表达式过滤掉不可见的控制字符
    illegal_chars = re.compile(r'[\x00-\x1F\x7F]')
    return illegal_chars.sub('', text)

# 指定要爬取的景点页面 URL
sight_url = 'https://you.ctrip.com/sight/wuhan145/1739990.html?scene=onlinesearch'
driver_path = r'D:\Scripts\chromedriver.exe'
tourist_path = r'D:\Scripts\xiecheng\data'
logger_dir = r'D:\Scripts\xiecheng\data\crawl_logs'

proxies_list = []

# 初始化浏览器
driver_initializer = BrowserInitializer(driver_path)
# 初始化浏览器驱动
driver = driver_initializer.init_chrome_driver()
# 创建等待对象
wait = driver_initializer.create_wait_object(driver)



# 创建Logger实例
# 初始化日志，指定tourist_name
tourist_name = "武汉园博园"
logger = Logger(tourist_name, logger_dir)
logger.init_logging()

scraper = Scraper(logger)

# 创建ClickSimulator实例
click_simulator = ClickSimulator(driver, wait, logger)

# 创建RequestOptimizer实例
request_optimizer = RequestOptimizer(delay_range=(1, 3), proxies=proxies_list)

# 爬取数据
logger.log_message(f'{tourist_name} 爬虫开始运行')

# 创建DataCrawler实例
crawler = DataCrawler(sight_url, driver, wait, logger)
# 创建ConcurrentCrawler实例
concurrent_crawler = ConcurrentCrawler(driver_initializer, click_simulator, crawler)

# 打开指定页面
# 确保访问的为正确页面
retries = 0
success = False
while not success:
    retries += 1
    driver.get(sight_url)
    if driver.current_url != sight_url:
        logger.log_message(f"当前URL不是期望的URL，第{retries}次重试：{sight_url}")
        success = False
    else:
        success = True

try:
    wait.until(ec.presence_of_element_located((By.CSS_SELECTOR, '.sightItemCard_box__2FUEj')))
    logger.log_message(f"成功加载景点页面")
except Exception as e:
    logger.log_error(f"加载景点页面失败", tourist_name, e)

# 获取动态页面源代码
dynamic_page_source = crawler.get_dynamic_page_source()
# 解析页面源代码
soup = crawler.parse_html(dynamic_page_source)
# 获取景点数据
tourist_name = crawler.crawl_attraction_data(soup)[0]
tourist_data = crawler.crawl_attraction_data(soup)[1]
logger.log_message(f'{sight_url}:{tourist_name} 数据爬取完成')
print(tourist_name)
# 保存景点数据
file_headers = ['attraction_name', 'attraction_grade', 'attraction_heat', 'attraction_score',
                'attraction_address', 'comments_total', 'positive_comments',
                'after_consumption_comments', 'negative_comments']
# 保存景点数据
print(tourist_data)
df_attraction = pd.DataFrame([tourist_data], columns=file_headers)
# 创建景点数据保存的文件夹
attraction_folder = os.path.dirname(f'{tourist_path}/tourist_attraction_data.xlsx')
if not os.path.exists(attraction_folder):
    os.makedirs(attraction_folder)
df_attraction.to_excel(f'{tourist_path}/tourist_attraction_data.xlsx', index=False)

# (5.7) 爬取评论数据
for button_text in ['好评', '消费后评价', '差评']:
    type_dict = {'好评': 'positive_comments', '消费后评价': 'after_consumption_comments', '差评': 'negative_comments'}
    click_text = type_dict.get(button_text)
    # 模拟点击，定位到指定类型评论
    logger.log_message(f'开始爬取{button_text}数据...')
    designed_page_source = click_simulator.click_designed_button(button_text)
    designed_page_soup = crawler.parse_html(designed_page_source)
    # 获取指定类型评论的总数
    designed_total_comments = tourist_data.get(click_text)
    # 判断指定类型评论总数是否为空
    if designed_total_comments is None:
        designed_total_comments = 0
    designed_page_count = crawler.get_total_pages(int(designed_total_comments))
    print(f'{button_text}:{designed_page_count}页')
    logger.log_message(f'评论页数：{designed_page_count}')

    # 判断评论页数是否为0，如果为0直接跳过，加快执行速度
    if designed_page_count == 0:
        logger.log_message(f'{button_text}评论数据为空')
    else:
        # 爬取评论数据
        page_counter = 0
        for j in range(1, designed_page_count + 1):
            page_counter += 1
            # 设置延时
            # request_optimizer.log_delay()
            # 模拟点击下一页,获取动态页面源代码
            next_page_source = click_simulator.click_next_page_button()
            page_soup = crawler.parse_html(next_page_source)
            # 爬取评论数据
            comments_data = crawler.crawl_comments_data(page_soup)

            # 清理评论内容中的非法字符
            for comment in comments_data:
                comment['comment_content'] = remove_illegal_characters(comment['comment_content'])

            print(f'{button_text}第{j}页评论数据:{comments_data}')
            logger.log_scrape_info(sight_url, tourist_name, button_text, j, len(comments_data))
            # (5.8-4)保存评论数据
            # 设置评论评论excel文件表头
            tourist_comment_data_headers = ['username', 'comment_score', 'comment_grade', 'comment_content',
                                            'comment_time', 'user_ip']
            # 保存评论数据
            df_comments = pd.DataFrame(comments_data, columns=tourist_comment_data_headers)
            # 创建评论数据保存的文件夹（如果不存在）
            comment_folder = os.path.dirname(f'{tourist_path}/{tourist_name}/{tourist_name}_{button_text}.xlsx')
            if not os.path.exists(comment_folder):
                os.makedirs(comment_folder)

            # 使用 ExcelWriter 实现追加写入
            file_path = f'{tourist_path}/{tourist_name}/{tourist_name}_{button_text}.xlsx'
            if os.path.exists(file_path):
                from openpyxl import load_workbook

                book = load_workbook(file_path)
                writer = pd.ExcelWriter(file_path, engine='openpyxl')
                writer.book = book
                writer.sheets = {ws.title: ws for ws in book.worksheets}
                startrow = writer.sheets['Sheet1'].max_row if 'Sheet1' in writer.sheets else 0
                df_comments.to_excel(writer, index=False, header=not os.path.exists(file_path),
                                     startrow=startrow)
            else:
                writer = pd.ExcelWriter(file_path, engine='openpyxl')
                df_comments.to_excel(writer, index=False, header=not os.path.exists(file_path))
            writer.save()

            if page_counter % 100 == 0:
                input(f"已处理完{button_text}的第{j}页，按回车键继续...")

logger.log_message(f'{tourist_name} 爬虫运行结束')

# 关闭浏览器
driver.quit()