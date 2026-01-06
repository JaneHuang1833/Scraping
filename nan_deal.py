from DrissionPage import ChromiumPage, ChromiumOptions
import pandas as pd
import time
import random

# --- 全局配置 ---
INPUT_FILE = "CDE药品数据_补全后2.xlsx"  # 你缺失数据的Excel文件
OUTPUT_FILE = "CDE药品数据_补全后3.xlsx"  # 输出文件
BASE_URL = "https://www.cde.org.cn/hymlj/listpage/9cd8db3b7530c6fa0c86485e563f93c7"


def get_missing_map(file_path):
    """
    计算缺失的序号和对应的页码
    注意：这里按网页默认的 10条/页 计算，以确保定位精准，不需要在网页上切换显示条数
    """
    print(f"正在读取 {file_path} 分析缺失行...")
    try:
        df = pd.read_excel(file_path)
        # 清洗序号列，确保是数字
        df['序号'] = pd.to_numeric(df['序号'], errors='coerce')
        df.dropna(subset=['序号'], inplace=True)
        df['序号'] = df['序号'].astype(int)

        existing_ids = set(df['序号'])
        if not existing_ids:
            return {}, df

        max_id = max(existing_ids)  # 或者手动指定 14217
        all_ids = set(range(1, max_id + 1))
        missing_ids = sorted(list(all_ids - existing_ids))

        if not missing_ids:
            print("数据完整，无需补漏。")
            return {}, df

        print(f"共发现 {len(missing_ids)} 条缺失数据。")

        # 生成 页码 -> [缺失序号列表] 的映射
        # 公式：(序号 - 1) // 10 + 1
        page_map = {}
        for mid in missing_ids:
            pg = (mid - 1) // 10 + 1
            if pg not in page_map:
                page_map[pg] = []
            page_map[pg].append(str(mid))

        return page_map, df
    except Exception as e:
        print(f"读取Excel出错: {e}")
        return {}, None


def run_patch():
    # 1. 获取缺失页码表
    missing_map, original_df = get_missing_map(INPUT_FILE)
    if not missing_map:
        return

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

    new_data = []

    try:
        print("正在打开网页...")
        page.get(BASE_URL)
        time.sleep(6)  # 必须等待，给瑞数系统计算 Cookie 的时间 (保留你的设置)

        # --- 第一步：自适应锁定数据容器 (保留你的逻辑) ---
        target = None
        if page.ele('tag:table'):
            target = page
            print("在主页面找到数据。")
        else:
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
            print("错误：无法定位数据表。")
            return

        # --- 重要：补漏时不要去修改每页条数！保持默认10条，这样页码计算最稳 ---
        # 如果去点击修改条数，反而容易因为DOM变化导致脚本崩溃
        # 我们直接开始翻页抓取

        # 将需要抓取的页码排序
        target_pages = sorted(missing_map.keys())
        print(f"需要修补的页码列表: {target_pages}")

        # 记录浏览器当前所在的页码 (刚打开时是第1页)
        current_browser_page = 1

        for p_index, target_p_num in enumerate(target_pages):
            ids_to_find = missing_map[target_p_num]
            print(f"--- [{p_index + 1}/{len(target_pages)}] 正在跳转到第 {target_p_num} 页，补全序号: {ids_to_find} ---")

            # 如果当前页不是目标页，执行翻页
            if current_browser_page != target_p_num:
                try:
                    target.scroll.to_bottom()

                    # === 严格恢复你的翻页逻辑 (Start) ===
                    # 找到所有 input
                    page_inputs = target.eles('tag:input')
                    jump_input = None

                    # 找到值为 "当前浏览器页码" 的输入框
                    # 比如浏览器现在在第1页，就找 value="1" 的框；在第100页，就找 value="100" 的框
                    for inp in page_inputs:
                        if inp.attr('value') == str(current_browser_page):
                            jump_input = inp
                            break

                    # 兜底：如果没找到，尝试最后一个 (你代码里的逻辑)
                    if not jump_input and page_inputs:
                        jump_input = page_inputs[-1]

                    confirm_btn = target.ele('.layui-laypage-btn', timeout=2)

                    if jump_input and confirm_btn:
                        print(f"找到输入框，输入页码 {target_p_num} 并点击确定...")

                        jump_input.clear()
                        time.sleep(0.5)
                        jump_input.input(str(target_p_num))
                        time.sleep(0.5)
                        confirm_btn.click()

                        # 更新当前浏览器页码状态
                        current_browser_page = target_p_num

                        # 等待页面加载 (保留你的随机等待)
                        time.sleep(random.uniform(5, 7))
                    else:
                        print("错误：找不到翻页控件(Input或Btn)，无法翻页。")
                        continue
                    # === 严格恢复你的翻页逻辑 (End) ===

                except Exception as e:
                    print(f"翻页动作异常: {e}")
                    continue

            # --- 抓取当前页数据 (保留你的逻辑) ---
            try:
                target.wait.ele_displayed('tag:table', timeout=10)
                rows = target.eles('tag:tr')[1:]

                for row in rows:
                    cols = row.eles('tag:td')
                    if len(cols) >= 9:
                        seq_text = cols[0].text
                        # 只有当这个序号属于缺失列表时，才保存
                        if seq_text in ids_to_find:
                            print(f"  >>> 抓取到缺失数据: {seq_text}")
                            new_data.append({
                                "序号": seq_text,
                                "批准文号/注册证号": cols[1].text,
                                "药品名称": cols[2].text,
                                "剂型": cols[3].text,
                                "规格": cols[4].text,
                                "参比制剂": cols[5].text,
                                "批准日期": cols[6].text,
                                "生产厂商": cols[7].text,
                                "上市许可持有人": cols[8].text
                            })
            except Exception as e:
                print(f"抓取数据异常: {e}")

    except Exception as e:
        print(f"主程序异常: {e}")
    finally:
        page.quit()

        # --- 保存合并数据 ---
        if new_data:
            print(f"正在保存... 补回了 {len(new_data)} 条数据。")
            new_df = pd.DataFrame(new_data)
            # 合并
            final_df = pd.concat([original_df, new_df], ignore_index=True)
            # 类型转换以便排序
            final_df['序号'] = final_df['序号'].astype(int)
            final_df.sort_values(by='序号', inplace=True)
            # 去重
            final_df.drop_duplicates(subset=['批准文号/注册证号'], inplace=True)

            final_df.to_excel(OUTPUT_FILE, index=False)
            print(f"成功！完整文件已保存为: {OUTPUT_FILE}")
        else:
            print("未抓取到新数据。")


if __name__ == "__main__":
    run_patch()