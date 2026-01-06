from DrissionPage import ChromiumPage, ChromiumOptions
import pandas as pd
import time
import random


def scrape_cde_data(max_pages=1422):
    # 恢复为您最初的简单初始化方式
    # --- 核心修复配置开始 ---
    co = ChromiumOptions()

    # 1. 如果你的 Chrome 安装在非默认路径，请取消下面这行的注释并修改路径
    co.set_browser_path(r"C:\Program Files\Google\Chrome\Application\chrome.exe")

    # 2. 设置一个独立的端口，避免冲突
    co.set_local_port(9333)

    # 3. 设置一个新的临时用户文件夹 (防止和正在运行的浏览器冲突)
    # 这一步能解决大部分 BrowserConnectError
    co.set_user_data_path(r'D:\cde_temp_profile2')

    # 4. (可选) 如果你想静默运行(不弹窗)，可以取消下面这行注释
    # co.headless(True)

    # 初始化浏览器
    page = ChromiumPage(co)
    # --- 核心修复配置结束 ---

    url = "https://www.cde.org.cn/hymlj/listpage/9cd8db3b7530c6fa0c86485e563f93c7"
    page.get(url)

    all_data = []

    try:
        print("正在打开网页，请稍候...")
        page.get(url)
        # 必须等待，给瑞数系统计算 Cookie 的时间
        time.sleep(6)

        # --- 第一步：自适应锁定数据容器（主页或 Iframe） ---
        target = None
        # 先查主页面有没有表格
        if page.ele('tag:table'):
            target = page
            print("在主页面找到数据。")
        else:
            # 如果主页没有，遍历所有可能的框架索引（0 或 1）
            for idx in [0, 1]:
                try:
                    f = page.get_frame(idx)
                    if f.ele('tag:table'):
                        target = f
                        print(f"在第 {idx} 个框架(Frame)中找到数据。")
                        break
                except:
                    continue

        if not target:
            print("错误：无法在页面或框架中定位到数据表。请检查页面是否加载成功。")
            return

        # --- 第二步：设置每页条数（如果能点就点，不能点不强求） ---
        try:
            target.scroll.to_bottom()
            size_select = target.ele('.el-select__caret', timeout=2)
            if size_select:
                size_select.click()
                time.sleep(1)
                # 尝试点击 90条 或 50条
                item = target.ele('text:90 条/页') or target.ele('text:50 条/页')
                if item:
                    item.click()
                    print("成功修改每页条数。")
                    time.sleep(5)  # 修改条数后等待刷新
        except:
            print("未能修改条数，按默认 10 条抓取。")

        all_data = []

        # --- 第三步：循环抓取 ---
        for p in range(1056, 1060):
            print(f"--- 正在处理第 {p} 页 ---")

            # 等待表格加载完成
            target.wait.ele_displayed('tag:table', timeout=10)

            # 抓取数据
            rows = target.eles('tag:tr')[1:]  # 过滤表头
            for row in rows:
                cols = row.eles('tag:td')
                if len(cols) >= 9:
                    all_data.append({
                        "序号": cols[0].text,
                        "批准文号/注册证号": cols[1].text,
                        "药品名称": cols[2].text,
                        "剂型": cols[3].text,
                        "规格": cols[4].text,
                        "参比制剂": cols[5].text,
                        "批准日期": cols[6].text,
                        "生产厂商": cols[7].text,
                        "上市许可持有人": cols[8].text
                    })

            # --- 第四步：改进的翻页逻辑 ---
            if p < max_pages:
                try:
                    target.scroll.to_bottom()
                    time.sleep(1)

                    # 找到页码输入框（value='1'的那个输入框）
                    page_inputs = target.eles('tag:input')
                    jump_input = None

                    # 找到值为当前页码的输入框
                    for inp in page_inputs:
                        if inp.attr('value') == str(p):
                            jump_input = inp
                            break

                    # 如果没找到，尝试最后一个输入框
                    if not jump_input:
                        jump_input = page_inputs[-1]

                    # 找到"确定"按钮
                    confirm_btn = target.ele('.layui-laypage-btn', timeout=2)

                    if jump_input and confirm_btn:
                        next_p = p + 1
                        print(f"输入页码 {next_p} 并点击确定...")

                        # 清空并输入新页码
                        jump_input.clear()
                        time.sleep(0.5)
                        jump_input.input(str(next_p))
                        time.sleep(0.5)

                        # 点击确定按钮
                        confirm_btn.click()
                        print(f"已翻到第 {next_p} 页")

                        # 等待页面加载
                        time.sleep(random.uniform(5, 7))
                    else:
                        print("找不到翻页控件，抓取结束。")
                        break

                except Exception as e:
                    print(f"翻页失败，停止抓取。错误: {e}")
                    break

    except Exception as e:
        print(f"发生错误: {e}")
    finally:
        if all_data:
            df = pd.DataFrame(all_data)
            # 去重：防止翻页未响应导致抓到重复数据
            df.drop_duplicates(subset=['批准文号/注册证号'], inplace=True)
            df.to_excel("CDE药品数据抓取7.xlsx", index=False)
            print(f"成功！已保存 {len(df)} 条数据到 Excel。")
        page.quit()


if __name__ == "__main__":
    scrape_cde_data(max_pages=1422)