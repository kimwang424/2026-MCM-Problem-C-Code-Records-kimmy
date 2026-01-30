# 2026-MCM-Problem-C-Code-Records-kimmy
import pandas as pd
import re
from datetime import datetime

def clean_dwts_data(file_path):
    # 读取Excel文件
    df = pd.read_excel(file_path, sheet_name='Sheet1')
    
    # 创建新的数据结构
    cleaned_data = []
    
    # 定义标准的列名
    columns = [
        'Season', 'Episode_No', 'Episode_Title', 'Air_Date', 'Timeslot_ET',
        'Rating_18_49', 'Share_18_49', 'Viewers_Millions', 'Episode_Type'
    ]
    
    current_season = None
    current_episode_no = None
    
    for index, row in df.iterrows():
        # 跳过空行
        if pd.isna(row.iloc[0]) or row.iloc[0] == '':
            continue
            
        # 处理季节信息
        if isinstance(row.iloc[0], (int, float)) and not pd.isna(row.iloc[0]):
            current_season = int(row.iloc[0])
            
            # 检查第二列是否是集数
            if len(row) > 1 and isinstance(row.iloc[1], (int, float)) and not pd.isna(row.iloc[1]):
                current_episode_no = int(row.iloc[1])
                
                # 提取基本信息
                episode_data = {
                    'Season': current_season,
                    'Episode_No': current_episode_no,
                    'Episode_Title': '',
                    'Air_Date': '',
                    'Timeslot_ET': '',
                    'Rating_18_49': '',
                    'Share_18_49': '',
                    'Viewers_Millions': '',
                    'Episode_Type': 'Regular'
                }
                
                # 提取标题
                if len(row) > 2 and isinstance(row.iloc[2], str):
                    episode_data['Episode_Title'] = row.iloc[2].strip('"')
                
                # 提取日期
                if len(row) > 3 and isinstance(row.iloc[3], str):
                    episode_data['Air_Date'] = parse_date(row.iloc[3])
                
                # 提取时间段
                if len(row) > 4 and isinstance(row.iloc[4], str):
                    episode_data['Timeslot_ET'] = row.iloc[4]
                
                # 提取收视率数据
                if len(row) > 5 and isinstance(row.iloc[5], str):
                    rating_share = parse_rating_share(row.iloc[5])
                    if rating_share:
                        episode_data['Rating_18_49'], episode_data['Share_18_49'] = rating_share
                
                # 提取观众人数
                if len(row) > 6 and isinstance(row.iloc[6], (int, float)) and not pd.isna(row.iloc[6]):
                    episode_data['Viewers_Millions'] = row.iloc[6]
                elif len(row) > 6 and isinstance(row.iloc[6], str):
                    viewers = parse_viewers(row.iloc[6])
                    if viewers:
                        episode_data['Viewers_Millions'] = viewers
                
                # 判断是否为特殊集数
                if 'Special' in str(row.iloc[2]) or 'Result' in str(row.iloc[2]):
                    episode_data['Episode_Type'] = 'Special'
                
                cleaned_data.append(episode_data)
    
    # 创建新的DataFrame
    cleaned_df = pd.DataFrame(cleaned_data, columns=columns)
    
    # 保存整理后的数据
    output_file = file_path.replace('.xlsx', '_cleaned.xlsx')
    cleaned_df.to_excel(output_file, index=False)
    
    print(f"数据整理完成！共处理 {len(cleaned_data)} 条记录")
    print(f"保存为: {output_file}")
    
    return cleaned_df

def parse_date(date_str):
    """解析日期字符串"""
    if not isinstance(date_str, str):
        return date_str
    
    # 处理常见的日期格式
    try:
        # 尝试解析 "Month Day, Year" 格式
        date_obj = datetime.strptime(date_str, '%B %d, %Y')
        return date_obj.strftime('%Y-%m-%d')
    except ValueError:
        pass
    
    try:
        # 尝试解析 "Month Day, Year" 格式（可能有空格问题）
        date_str_clean = re.sub(r'\s+', ' ', date_str.strip())
        date_obj = datetime.strptime(date_str_clean, '%B %d, %Y')
        return date_obj.strftime('%Y-%m-%d')
    except ValueError:
        pass
    
    return date_str

def parse_rating_share(rating_str):
    """解析收视率/份额数据"""
    if not isinstance(rating_str, str):
        return None, None
    
    match = re.match(r'(\d+\.?\d*)/(\d+)', rating_str)
    if match:
        return float(match.group(1)), int(match.group(2))
    
    return None, None

def parse_viewers(viewers_str):
    """解析观众人数"""
    if not isinstance(viewers_str, str):
        return None
    
    # 提取数字
    match = re.search(r'(\d+\.?\d*)', viewers_str)
    if match:
        return float(match.group(1))
    
    return None

# 更高级的版本：处理特殊情况和缺失数据
def advanced_clean_dwts_data(file_path):
    df = pd.read_excel(file_path, sheet_name='Sheet1')
    
    cleaned_data = []
    current_season = None
    
    for index, row in df.iterrows():
        # 跳过完全空的行
        if row.isna().all():
            continue
            
        row_data = []
        for cell in row:
            if pd.isna(cell):
                row_data.append('')
            else:
                row_data.append(str(cell).strip())
        
        # 查找季节号
        season_match = None
        for i, cell in enumerate(row_data):
            if re.match(r'^\d+$', cell) and cell != '':
                if season_match is None:
                    season_match = (i, int(cell))
                # 如果这是第一个数字且后面有内容，可能就是季节号
                break
        
        if season_match:
            current_season = season_match[1]
            season_index = season_match[0]
            
            # 从季节号位置开始解析后续数据
            episode_data = extract_episode_data(row_data, season_index, current_season)
            if episode_data:
                cleaned_data.extend(episode_data)
    
    # 创建最终的DataFrame
    columns = ['Season', 'Episode_No', 'Episode_Title', 'Air_Date', 
               'Timeslot_ET', 'Rating_18_49', 'Share_18_49', 
               'Viewers_Millions', 'Episode_Type', 'Notes']
    
    final_df = pd.DataFrame(cleaned_data, columns=columns)
    
    # 保存结果
    output_file = file_path.replace('.xlsx', '_advanced_cleaned.xlsx')
    final_df.to_excel(output_file, index=False)
    
    print(f"高级整理完成！共处理 {len(cleaned_data)} 条记录")
    return final_df

def extract_episode_data(row_data, start_index, season):
    """从行数据中提取剧集信息"""
    episodes = []
    i = start_index
    
    while i < len(row_data) - 3:
        # 检查是否有可能的剧集数据模式
        if (re.match(r'^\d+$', row_data[i]) and  # 季节或集数
            i + 1 < len(row_data) and re.match(r'^\d+$', row_data[i + 1]) and  # 集数
            i + 2 < len(row_data) and '"' in row_data[i + 2]):  # 标题包含引号
            
            episode_no = int(row_data[i + 1])
            title = row_data[i + 2].strip('"')
            
            episode = {
                'Season': season,
                'Episode_No': episode_no,
                'Episode_Title': title,
                'Air_Date': '',
                'Timeslot_ET': '',
                'Rating_18_49': '',
                'Share_18_49': '',
                'Viewers_Millions': '',
                'Episode_Type': 'Regular',
                'Notes': ''
            }
            
            # 提取后续信息
            j = i + 3
            date_found = False
            timeslot_found = False
            
            while j < len(row_data):
                cell = row_data[j]
                if cell == '':
                    j += 1
                    continue
                
                # 检查日期
                if not date_found and re.match(r'^[A-Z][a-z]+ \d{1,2}, \d{4}$', cell):
                    episode['Air_Date'] = parse_date(cell)
                    date_found = True
                    j += 1
                    continue
                
                # 检查时间段
                if not timeslot_found and re.match(r'.*[ap]\.m\.$', cell.lower()):
                    episode['Timeslot_ET'] = cell
                    timeslot_found = True
                    j += 1
                    continue
                
                # 检查收视率
                if episode['Rating_18_49'] == '' and re.match(r'^\d+\.?\d*/\d+$', cell):
                    rating, share = parse_rating_share(cell)
                    if rating:
                        episode['Rating_18_49'] = rating
                        episode['Share_18_49'] = share
                    j += 1
                    continue
                
                # 检查观众人数
                if episode['Viewers_Millions'] == '' and re.match(r'^\d+\.?\d*$', cell):
                    try:
                        episode['Viewers_Millions'] = float(cell)
                        j += 1
                        continue
                    except ValueError:
                        pass
                
                j += 1
            
            episodes.append(episode)
            i = j  # 移动到下一个可能的剧集开始位置
        else:
            i += 1
    
    return episodes

# 使用示例
if __name__ == "__main__":
    file_path = "DWTS_All_Seasons_Ratings.xlsx"
    
    try:
        # 尝试基本清理
        print("开始基本数据清理...")
        basic_result = clean_dwts_data(file_path)
        print("\n基本清理完成！")
        
        # 尝试高级清理（如果基本清理不理想）
        print("\n开始高级数据清理...")
        advanced_result = advanced_clean_dwts_data(file_path)
        print("高级清理完成！")
        
        # 显示前几行数据
        print("\n基本清理结果的前5行:")
        print(basic_result.head())
        
        print("\n高级清理结果的前5行:")
        print(advanced_result.head())
        
    except Exception as e:
        print(f"处理过程中出现错误: {e}")
        print("请检查文件路径是否正确，或尝试手动调整数据格式。")
