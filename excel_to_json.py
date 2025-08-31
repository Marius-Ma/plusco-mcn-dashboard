import pandas as pd
import openpyxl
import json
import re

def process_excel_to_json():
    """读取两个Excel文件，生成包含对比数据的JSON"""
    try:
        print("📊 开始读取Excel文件...")
        
        # 读取0806数据
        print("🔍 读取0806数据...")
        wb_0806 = openpyxl.load_workbook('星图机构收集表0806.xlsx', data_only=True)
        ws_0806 = wb_0806.active
        
        # 读取0819数据
        print("🔍 读取0819数据...")
        wb_0819 = openpyxl.load_workbook('最新星图数据表08.19.xlsx', data_only=True)
        ws_0819 = wb_0819.active
        
        print(f"📋 0806 Excel尺寸: {ws_0806.max_row}行 x {ws_0806.max_column}列")
        print(f"📋 0819 Excel尺寸: {ws_0819.max_row}行 x {ws_0819.max_column}列")
        
        # 处理数据
        creators_data = []
        valid_count = 0
        
        for row in range(3, ws_0806.max_row + 1):  # 从第3行开始（数据行）
            if valid_count >= 12:
                break
                
            # 获取账号昵称
            name = ws_0806.cell(row=row, column=1).value
            if not name or pd.isna(name) or str(name).strip() == '':
                continue
                
            print(f"\n🎯 处理达人 {valid_count + 1}: {name}")
            
            # 提取0806基础数据
            creator_data = {
                'name': str(name).strip(),
                'type': '科技数码',
            }
            
            # 🎯 修正：粉丝数在最后一列（列58）
            fans_raw = ws_0806.cell(row=row, column=58).value
            creator_data['fans'] = parse_fans_number(fans_raw)
            print(f"  📈 粉丝数: {creator_data['fans']} (来源: 最后一列)")
            
            # 🎯 修正：播放量改为"近15条视频平均播放量"（列18）
            views_raw = ws_0806.cell(row=row, column=18).value
            creator_data['views'] = parse_number(views_raw)
            print(f"  📺 播放量: {creator_data['views']} (来源: 近15条视频平均播放量)")
            
            # 提取CPM和CPE
            cpm_raw = ws_0806.cell(row=row, column=7).value
            creator_data['cpm'] = float(cpm_raw) if cpm_raw and cpm_raw != '-' else 100
            
            cpe_raw = ws_0806.cell(row=row, column=8).value
            creator_data['cpe'] = float(cpe_raw) if cpe_raw and cpe_raw != '-' else 10
            
            print(f"  💰 CPM: {creator_data['cpm']}, CPE: {creator_data['cpe']}")
            
            # 🎯 修正：互动率和完播率在星图视频下面
            completion_raw = ws_0806.cell(row=row, column=14).value  # 星图视频完播率
            creator_data['completion'] = parse_percentage(completion_raw)
            print(f"  📊 完播率: {creator_data['completion']*100:.2f}% (星图视频)")
            
            engagement_raw = ws_0806.cell(row=row, column=15).value  # 星图视频互动率
            creator_data['engagement'] = parse_percentage(engagement_raw)
            print(f"  💬 互动率: {creator_data['engagement']*100:.2f}% (星图视频)")
            
            # 🎯 重点：提取观众画像数据
            demographics = extract_demographics_from_row(ws_0806, row)
            creator_data['demographics'] = demographics
            
            # 🎯 新增：提取0819对比数据
            trend_data = extract_trend_data(ws_0819, name)
            creator_data['trend_data'] = trend_data
            
            creators_data.append(creator_data)
            valid_count += 1
        
        print(f"\n✅ 成功处理 {len(creators_data)} 个达人数据")
        
        # 生成JSON文件
        output_data = {
            'creators': creators_data,
            'generated_at': pd.Timestamp.now().isoformat(),
            'total_count': len(creators_data),
            'data_source': 'Excel with trend comparison (0806 vs 0819)'
        }
        
        with open('creators_data.json', 'w', encoding='utf-8') as f:
            json.dump(output_data, f, ensure_ascii=False, indent=2)
            
        print(f"🎉 JSON文件已生成: creators_data.json")
        return output_data
        
    except Exception as e:
        print(f"❌ 处理失败: {e}")
        import traceback
        traceback.print_exc()
        return None

def extract_trend_data(ws_0819, name):
    """从0819数据中提取趋势对比数据"""
    trend_data = {
        'fans': 0,
        'views': 0,
        'completion': 0,
        'engagement': 0,
        'cpm': 0,
        'cpe': 0
    }
    
    # 在0819数据中查找对应的达人
    for row in range(3, ws_0819.max_row + 1):
        name_0819 = ws_0819.cell(row=row, column=1).value
        if name_0819 and str(name_0819).strip() == name:
            print(f"    📊 找到0819对比数据")
            
            # 提取粉丝数（最后一列）
            fans_raw = ws_0819.cell(row=row, column=ws_0819.max_column).value
            trend_data['fans'] = parse_fans_number(fans_raw)
            
            # 提取播放量（近15条视频平均播放量）
            views_raw = ws_0819.cell(row=row, column=18).value
            trend_data['views'] = parse_number(views_raw)
            
            # 提取完播率和互动率（星图视频下）
            completion_raw = ws_0819.cell(row=row, column=14).value
            trend_data['completion'] = parse_percentage(completion_raw)
            
            engagement_raw = ws_0819.cell(row=row, column=15).value
            trend_data['engagement'] = parse_percentage(engagement_raw)
            
            # 提取CPM和CPE
            cpm_raw = ws_0819.cell(row=row, column=7).value
            trend_data['cpm'] = float(cpm_raw) if cpm_raw and cpm_raw != '-' else 0
            
            cpe_raw = ws_0819.cell(row=row, column=8).value
            trend_data['cpe'] = float(cpe_raw) if cpe_raw and cpe_raw != '-' else 0
            
            print(f"    📈 0819粉丝: {trend_data['fans']}, 播放量: {trend_data['views']}")
            print(f"    📊 0819完播率: {trend_data['completion']*100:.2f}%, 互动率: {trend_data['engagement']*100:.2f}%")
            break
    
    return trend_data

def parse_fans_number(value):
    """解析粉丝数，保留小数点，如22.2w"""
    if pd.isna(value) or value == '-':
        return 0
    
    if isinstance(value, (int, float)):
        return int(value)
    
    value_str = str(value).strip()
    
    # 移除逗号
    value_str = value_str.replace(',', '').replace('，', '')
    
    # 处理万、千等单位，保留小数点
    if '万' in value_str or 'w' in value_str.lower():
        number = float(value_str.replace('万', '').replace('w', '').replace('W', ''))
        return int(number * 10000)
    elif '千' in value_str or 'k' in value_str.lower():
        number = float(value_str.replace('千', '').replace('k', '').replace('K', ''))
        return int(number * 1000)
    else:
        try:
            return int(float(value_str))
        except:
            return 0

def parse_percentage(value):
    """解析百分比数据，如1.50%"""
    if pd.isna(value) or value == '-' or value == '-%':
        return 0
    
    if isinstance(value, (int, float)):
        # 如果数字大于1，假设是百分比
        if value > 1:
            return value / 100
        else:
            return value
    
    value_str = str(value).strip()
    
    # 移除百分号
    value_str = value_str.replace('%', '')
    
    try:
        percentage = float(value_str)
        # 转换为0-1的小数
        return percentage / 100
    except:
        return 0

def extract_demographics_from_row(ws, row):
    """从指定行提取观众画像数据"""
    demographics = {
        'gender': {'male': 0.5, 'female': 0.5},
        'age': {'18-23': 0.2, '24-30': 0.3, '31-40': 0.3, '40+': 0.2},
        'eight_groups': {}  # 新增八大人群数据
    }
    
    # 🎯 提取性别数据（列19-20）
    male_val = ws.cell(row=row, column=19).value
    female_val = ws.cell(row=row, column=20).value
    
    if male_val is not None and female_val is not None:
        try:
            male_ratio = float(male_val)
            female_ratio = float(female_val)
            demographics['gender'] = {
                'male': male_ratio,
                'female': female_ratio
            }
            print(f"  👥 性别数据: 男{male_ratio*100:.1f}% 女{female_ratio*100:.1f}%")
        except:
            print(f"  ⚠️ 性别数据解析失败: {male_val}, {female_val}")
    
    # 🎯 提取年龄数据（列21-25）
    age_data = {}
    
    # 列21: 18-23年龄占比
    age_18_23_raw = ws.cell(row=row, column=21).value
    if age_18_23_raw:
        age_18_23 = parse_age_percentage(age_18_23_raw)
        if age_18_23 > 0:
            age_data['18-23'] = age_18_23
            print(f"  🎂 18-23岁: {age_18_23*100:.1f}%")
    
    # 列22: 24-30年龄占比
    age_24_30_raw = ws.cell(row=row, column=22).value
    if age_24_30_raw:
        age_24_30 = parse_age_percentage(age_24_30_raw)
        if age_24_30 > 0:
            age_data['24-30'] = age_24_30
            print(f"  🎂 24-30岁: {age_24_30*100:.1f}%")
    
    # 列23: 31-40年龄占比
    age_31_40_raw = ws.cell(row=row, column=23).value
    if age_31_40_raw:
        age_31_40 = parse_age_percentage(age_31_40_raw)
        if age_31_40 > 0:
            age_data['31-40'] = age_31_40
            print(f"  🎂 31-40岁: {age_31_40*100:.1f}%")
    
    # 列24: 41-50年龄占比
    age_41_50_raw = ws.cell(row=row, column=24).value
    if age_41_50_raw:
        age_41_50 = parse_age_percentage(age_41_50_raw)
        if age_41_50 > 0:
            age_data['41-50'] = age_41_50
            print(f"  🎂 41-50岁: {age_41_50*100:.1f}%")
    
    # 列25: 50+年龄占比
    age_50_plus_raw = ws.cell(row=row, column=25).value
    if age_50_plus_raw:
        age_50_plus = parse_age_percentage(age_50_plus_raw)
        if age_50_plus > 0:
            age_data['50+'] = age_50_plus
            print(f"  🎂 50+岁: {age_50_plus*100:.1f}%")
    
    # 整理年龄数据
    if age_data:
        demographics['age'] = {
            '18-23': age_data.get('18-23', 0.2),
            '24-30': age_data.get('24-30', 0.3),
            '31-40': age_data.get('31-40', 0.3),
            '40+': age_data.get('41-50', 0) + age_data.get('50+', 0.2)
        }
        print(f"  ✅ 年龄数据提取成功")
    
    # 🎯 新增：提取八大人群数据（列31-38）
    eight_groups_data = {}
    
    # 八大人群列映射
    eight_groups_columns = {
        31: 'Z世代',
        32: '小镇青年', 
        33: '新锐白领',
        34: '都市蓝领',
        35: '资深中产',
        36: '小镇中老年',
        37: '精致妈妈',
        38: '都市银发'
    }
    
    for col, group_name in eight_groups_columns.items():
        group_raw = ws.cell(row=row, column=col).value
        if group_raw:
            group_percentage = parse_age_percentage(group_raw)
            if group_percentage > 0:
                eight_groups_data[group_name] = group_percentage
                print(f"  👥 {group_name}: {group_percentage*100:.1f}%")
    
    if eight_groups_data:
        demographics['eight_groups'] = eight_groups_data
        print(f"  ✅ 八大人群数据提取成功")
    
    return demographics

def parse_age_percentage(value):
    """解析年龄百分比字符串，如'18-23年龄占比31.8%'"""
    if not value:
        return 0
    
    value_str = str(value).strip()
    
    # 使用正则表达式提取百分比数字
    # 匹配模式：数字+小数点+数字+%
    pattern = r'(\d+\.?\d*)%'
    match = re.search(pattern, value_str)
    
    if match:
        try:
            percentage = float(match.group(1))
            # 转换为0-1的小数
            return percentage / 100
        except:
            return 0
    
    # 如果没有找到百分比，尝试直接解析数字
    try:
        # 移除所有非数字字符（除了小数点）
        number_str = re.sub(r'[^\d.]', '', value_str)
        if number_str:
            number = float(number_str)
            # 如果数字大于1，假设是百分比
            if number > 1:
                return number / 100
            else:
                return number
    except:
        pass
    
    return 0

def parse_number(value):
    """解析数字，处理万、千等单位"""
    if pd.isna(value) or value == '-':
        return 0
    
    if isinstance(value, (int, float)):
        return int(value)
    
    value_str = str(value).strip()
    
    # 移除逗号
    value_str = value_str.replace(',', '').replace('，', '')
    
    # 处理万、千等单位
    if '万' in value_str or 'w' in value_str.lower():
        number = float(value_str.replace('万', '').replace('w', '').replace('W', ''))
        return int(number * 10000)
    elif '千' in value_str or 'k' in value_str.lower():
        number = float(value_str.replace('千', '').replace('k', '').replace('K', ''))
        return int(number * 1000)
    else:
        try:
            return int(float(value_str))
        except:
            return 0

if __name__ == "__main__":
    print("🚀 开始读取0806和0819数据对比...")
    result = process_excel_to_json()
    if result:
        print("\n🎉 处理完成！现在可以在JavaScript中使用 creators_data.json 文件了")
    else:
        print("\n❌ 处理失败，请检查Excel文件") 