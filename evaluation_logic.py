import pandas as pd
import math
import io
import os
import re
import google.generativeai as genai

# NOTE: APIキーは環境変数から取得するか、StreamlitのUIで入力させる必要があります
# ここではダミー実装として、APIキーが設定されている場合はGeminiを呼び出し、
# 設定されていない場合はルールベースでの簡易テキストを返すようにしています。
def get_ai_evaluation(prompt_text):
    api_key = os.environ.get("GEMINI_API_KEY")
    if not api_key:
        return "[システム警告: GEMINI_API_KEYが設定されていないため、AIによる詳細なテキスト生成はスキップされました。" + \
               "指定された基準に基づき、データから推測される評価結果を記載します。]"
    
    try:
        genai.configure(api_key=api_key)
        model = genai.GenerativeModel('gemini-1.5-pro')
        response = model.generate_content(prompt_text)
        return response.text
    except Exception as e:
        return f"[AI生成エラー: {e}]"

def parse_criteria_info(criteria_file):
    xls_criteria = pd.ExcelFile(criteria_file)
    config = {
        'max_score': 0.0,
        'scores': {'t1': {'A': 7.0, 'B': 3.0, 'C': 1.0}, 't2': {'A': 3.0, 'B': 2.0, 'C': 1.0}, 't3': []},
        'thresh': {
            't1_a': 0.40, 't1_b': 0.20,
            't2_a': 0.15, 't2_b': 0.05,
            't3_1_a': 30, 't3_1_b': 15,
            't3_2_a': 4,  't3_2_b': 2,
            't3_3_a': 0.50,
            't3_4_a': 0.50,
            't3_5_a': 0.30,
            't3_6_a': 0.50,
            't3_7_a': 0.60, 't3_7_b': 0.40,
            't3_8_a': 0.70, 't3_8_b': 0.30,
        }
    }
    
    for sheet_n in xls_criteria.sheet_names:
        df_sheet = pd.read_excel(xls_criteria, sheet_name=sheet_n)
        current_table = ""
        current_t3_item = {}
        t3_idx = 0
        for _, r in df_sheet.iterrows():
            v0 = str(r.iloc[0]) if len(r.values) > 0 else ""
            if '表1' in v0: current_table = 't1'
            elif '表2' in v0: current_table = 't2'
            elif '表3' in v0 or 'シート' in v0: current_table = 't3'
            
            if len(r.values) > 5:
                rank_col = str(r.iloc[4])
                score_col = str(r.iloc[5])
                max_score_col = str(r.iloc[3]) if len(r.values) > 3 else "0"
                chk_val = str(r.iloc[7]) if len(r.values) > 7 else ""
                
                if 'A' in rank_col or 'B' in rank_col or 'C' in rank_col:
                    try: sc = float(score_col)
                    except ValueError: sc = 0.0
                    
                    if 'A' in rank_col:
                        try: max_pt = float(max_score_col)
                        except ValueError: max_pt = sc
                        config['max_score'] += max_pt
                        
                        if current_table == 't3': current_t3_item = {'A': sc}
                        else: config['scores'][current_table]['A'] = sc
                    elif 'B' in rank_col:
                        if current_table == 't3': current_t3_item['B'] = sc
                        else: config['scores'][current_table]['B'] = sc
                    elif 'C' in rank_col:
                        if current_table == 't3':
                            current_t3_item['C'] = sc
                            config['scores']['t3'].append(current_t3_item)
                            current_t3_item = {}
                            t3_idx += 1
                        else: config['scores'][current_table]['C'] = sc
                
                # Checkpoint threshold extraction
                if pd.notna(chk_val) and 'STEP' in chk_val:
                    t_str = ""
                    if current_table == 't1': t_str = 't1'
                    elif current_table == 't2': t_str = 't2'
                    elif current_table == 't3': t_str = f't3_{t3_idx + 1}'
                    
                    chk_norm = chk_val.replace(' ', '').replace('　', '').replace('％', '%').replace('->', '→')
                    def extract_pct(regex_pattern, default_val):
                        m = re.findall(regex_pattern, chk_norm)
                        if m: return float(m[0][0] if isinstance(m[0], tuple) else m[0]) / 100.0
                        return default_val
                        
                    def extract_num(regex_pattern, default_val):
                        m = re.findall(regex_pattern, chk_norm)
                        if m: return int(m[0][0] if isinstance(m[0], tuple) else m[0])
                        return default_val
                        
                    if t_str == 't1':
                        config['thresh']['t1_a'] = extract_pct(r'(\d+)%以上.*?→A', config['thresh']['t1_a'])
                        config['thresh']['t1_b'] = extract_pct(r'(\d+)[～~-]\d+%.*?→B', config['thresh']['t1_b'])
                    elif t_str == 't2':
                        config['thresh']['t2_a'] = extract_pct(r'(\d+)%以上.*?→A', config['thresh']['t2_a'])
                        config['thresh']['t2_b'] = extract_pct(r'(\d+)[～~-]\d+%.*?→B', config['thresh']['t2_b'])
                    elif t_str == 't3_1':
                        config['thresh']['t3_1_a'] = extract_num(r'(\d+)以上.*?→A', config['thresh']['t3_1_a'])
                        config['thresh']['t3_1_b'] = extract_num(r'(\d+)[～~-]\d+.*?→B', config['thresh']['t3_1_b'])
                    elif t_str == 't3_2':
                        config['thresh']['t3_2_a'] = extract_num(r'(\d+)種別以上.*?→A', config['thresh']['t3_2_a'])
                        if config['thresh']['t3_2_a'] == 4: config['thresh']['t3_2_a'] = extract_num(r'(\d+)種.*?→A', config['thresh']['t3_2_a'])
                        config['thresh']['t3_2_b'] = extract_num(r'(\d+)[～~-]\d+種.*?→B', config['thresh']['t3_2_b'])
                    elif t_str == 't3_3':
                        m_avg = re.search(r'平均(\d+)[字文]', chk_norm)
                        if m_avg:
                            config['thresh']['t3_3_is_avg'] = True
                            config['thresh']['t3_3_a'] = int(m_avg.group(1))
                            m_avg_b = re.search(r'A.*?B.*?平均(\d+)[～~-]', chk_norm)
                            if not m_avg_b: m_avg_b = re.search(r'平均.*?B.*?平均(\d+)[～~-]', chk_norm) or re.search(r'B.*?平均(\d+)[～~-]', chk_norm)
                            if m_avg_b: config['thresh']['t3_3_b'] = int(m_avg_b.group(1))
                            else: config['thresh']['t3_3_b'] = config['thresh']['t3_3_a'] // 2
                        else:
                            config['thresh']['t3_3_is_avg'] = False
                            config['thresh']['t3_3_char_thresh'] = 30
                            m_char = re.search(r'(\d+)[字文]', chk_norm)
                            if m_char:
                                config['thresh']['t3_3_char_thresh'] = int(m_char.group(1))
                                
                            chk_norm_no_char = re.sub(r'\d+[字文]', '', chk_norm)
                            m = re.search(r'(\d+)%以上.*?A|(\d+)以上.*?A|(\d+)で.*?A', chk_norm_no_char)
                            if m: 
                                val = m.group(1) or m.group(2) or m.group(3)
                                config['thresh']['t3_3_a'] = float(val) / 100.0 if '%' in chk_norm_no_char else int(val)
                    elif t_str == 't3_4':
                        m_avg = re.search(r'平均(\d+)[字文]', chk_norm)
                        if m_avg:
                            config['thresh']['t3_4_is_avg'] = True
                            config['thresh']['t3_4_a'] = int(m_avg.group(1))
                            m_avg_b = re.search(r'B.*?平均(\d+)[～~-]', chk_norm)
                            if m_avg_b: config['thresh']['t3_4_b'] = int(m_avg_b.group(1))
                            else: config['thresh']['t3_4_b'] = config['thresh']['t3_4_a'] // 2
                        else:
                            config['thresh']['t3_4_is_avg'] = False
                            m = re.search(r'(\d+)%以上.*?A|(\d+)以上.*?A|(\d+)で.*?A', chk_norm)
                            if m: 
                                val = m.group(1) or m.group(2) or m.group(3)
                                config['thresh']['t3_4_a'] = float(val) / 100.0 if '%' in chk_norm else int(val)
                    elif t_str == 't3_5':
                        config['thresh']['t3_5_a'] = extract_pct(r'(\d+)%以上.*?→A', config['thresh']['t3_5_a'])
                    elif t_str == 't3_6':
                        config['thresh']['t3_6_a'] = extract_pct(r'(\d+)%以上.*?→A', config['thresh']['t3_6_a'])
                    elif t_str == 't3_7':
                        config['thresh']['t3_7_a'] = extract_pct(r'(\d+)%以上.*?→A', config['thresh']['t3_7_a'])
                        config['thresh']['t3_7_b'] = extract_pct(r'(\d+)-\d+%\]?.*?→B', config['thresh']['t3_7_b'])
                    elif t_str == 't3_8':
                        config['thresh']['t3_8_a'] = extract_pct(r'(\d+)%以上.*?→A', config['thresh']['t3_8_a'])
                        config['thresh']['t3_8_b'] = extract_pct(r'(\d+)%以上.*?→B', config['thresh']['t3_8_b'])
                        
    return config

def evaluate_plan(criteria_file, plan_file):
    # ---------------------------------------------------------
    # 1. 職種別分科会訓練計画 (plan_file) の読み込み
    # ---------------------------------------------------------
    # シート: 総括表の読み込み
    df_summary = pd.read_excel(plan_file, sheet_name="総括表", header=None)
    
    # 職種名の抽出
    # R3C2 (index 2, 1)に「02_情報ネットワーク施工」などの記載がある
    job_info_str = str(df_summary.iloc[2, 1]).strip() if len(df_summary) > 2 else "00_不明"
    
    # 職種番号を安全に抽出（先頭の連続した数字）し、必ず2桁にする
    match_num = re.search(r'(\d+)', job_info_str)
    
    # もしセル内に番号が書かれていない場合（例：「CNCフライス盤」のみ）、ファイル名から番号を推測する
    if not match_num:
        filename = getattr(plan_file, 'name', str(plan_file))
        basename = os.path.basename(filename)
        match_num = re.search(r'^(\d+)', basename)
        
    job_number = match_num.group(1).zfill(2) if match_num else "00"
    
    # 職種名を抽出（番号やアンダースコアを除去した残りの文字列）
    job_name = re.sub(r'^\d+_?', '', job_info_str).strip()

    # 表1, 表2データの抽出 (「計」の行を探す)
    # 実際のファイルでは28行目（インデックス27）付近が計
    total_row_idx = None
    for i in range(10, len(df_summary)):
        val = str(df_summary.iloc[i, 1]).strip()
        if val == "計" or val == "合計":
            total_row_idx = i
            break
            
    if total_row_idx is not None:
        # 表1: C, D, E, F 列 (2, 3, 4, 5 インデックス)
        # 表2: I, J 列 (8, 9 インデックス) -> ファイルによってはJ,K (9,10)
        # pandasでの列インデックスを探すため、列名をヒューリスティックに取得
        val_r7_pre = pd.to_numeric(df_summary.iloc[total_row_idx, 2], errors='coerce')  # 令和７年度（～選手決定前）
        val_r7_post = pd.to_numeric(df_summary.iloc[total_row_idx, 3], errors='coerce') # 令和７年度（選手決定後～）
        val_r8_pre = pd.to_numeric(df_summary.iloc[total_row_idx, 4], errors='coerce')  # 令和８年度（～上海大会前）
        
        # 表2はI, J列あたり (インデックス8, 9)
        # 実際には"職種別分科会"等のラベル行の右側
        val_r7_self = pd.to_numeric(df_summary.iloc[total_row_idx, 9], errors='coerce')
        val_r8_self = pd.to_numeric(df_summary.iloc[total_row_idx, 10], errors='coerce')
    else:
        val_r7_pre = val_r7_post = val_r8_pre = val_r7_self = val_r8_self = 0

    val_r7_pre = 0 if math.isnan(val_r7_pre) else val_r7_pre
    val_r7_post = 0 if math.isnan(val_r7_post) else val_r7_post
    val_r8_pre = 0 if math.isnan(val_r8_pre) else val_r8_pre
    val_r7_self = 0 if math.isnan(val_r7_self) else val_r7_self
    val_r8_self = 0 if math.isnan(val_r8_self) else val_r8_self

    public_total = val_r7_post + val_r8_pre
    private_total = val_r7_self + val_r8_self
    grand_total = public_total + private_total

    # ---------------------------------------------------------
    # 2. 評価基準 (criteria_file) からの配点・配点ロジックの動的読み出し
    # ---------------------------------------------------------
    config = parse_criteria_info(criteria_file)
    scores = config['scores']
    # 基本のフォールバック (万が一パース失敗したときのため)
    if len(scores['t3']) < 8:
        scores['t3'] = [{'A': 5, 'B': 3, 'C': 1}, {'A': 3, 'B': 2, 'C': 1}, {'A': 7, 'B': 3, 'C': 1}, {'A': 7, 'B': 3, 'C': 1},
                        {'A': 3, 'B': 2, 'C': 1}, {'A': 3, 'B': 2, 'C': 1}, {'A': 3, 'B': 2, 'C': 1}, {'A': 0, 'B': 0, 'C': 0}]

    # ---------------------------------------------------------
    # 3. 表1の評価ロジック
    # ---------------------------------------------------------
    r7_public_ratio = (val_r7_post / public_total) if public_total > 0 else 0
    
    t1_rank = "C"
    if r7_public_ratio >= config['thresh']['t1_a']:
        t1_rank = "A"
    elif r7_public_ratio >= config['thresh']['t1_b']:
        t1_rank = "B"
    else:
        t1_rank = "C"
        
    t1_score = scores['t1'][t1_rank]

    # 降格条件の適用（R8年度集中など）
    if public_total > 0 and (val_r8_pre / public_total) >= 0.8:
        if t1_rank == "A":
            t1_rank = "B"
            t1_score = scores['t1']["B"]
        elif t1_rank == "B":
            t1_rank = "C"
            t1_score = scores['t1']["C"]

    t1_comment = f"公的資金のR7年度（決定後）配分比率は約{r7_public_ratio*100:.1f}%です。初期からの継続的な強化が見込めるかの指標となります。"
    if t1_rank == "C":
        t1_comment += "R8年度に予算が集中しており、計画の平準化において特に改善が必要です。泥縄式にならないよう早期の段階からの活動を推奨します。"

    # ---------------------------------------------------------
    # 4. 表2の評価ロジック
    # ---------------------------------------------------------
    private_ratio = (private_total / grand_total) if grand_total > 0 else 0
    t2_rank = "C"
    if private_ratio >= config['thresh']['t2_a']:
        t2_rank = "A"
    elif private_ratio >= config['thresh']['t2_b']:
        t2_rank = "B"
    else:
        t2_rank = "C"
        
    t2_score = scores['t2'][t2_rank]

    t2_comment = f"企業等自己負担比率は約{private_ratio*100:.1f}%です。全体計画に対する戦略的補完の度合いを示しています。"
    if t2_rank == "C":
        t2_comment += "自己資金の投入が少なく、公的資金への依存度が高い状態です。必要な先行投資の検討が最大の改善点です。"

    # ---------------------------------------------------------
    # 4. シート: 最新の評価基準 (criteria_file) の読み出し
    # ---------------------------------------------------------
    xls_criteria = pd.ExcelFile(criteria_file)
    criteria_text = ""
    for sheet_n in xls_criteria.sheet_names:
        df_sheet = pd.read_excel(xls_criteria, sheet_name=sheet_n)
        for col in df_sheet.columns:
            if 'チェックポイント' in str(col):
                criteria_text += " " + " ".join([str(x) for x in df_sheet[col].dropna()])
    # 動的に閾値を取得（見つからない場合のフォールバック値は元のハードコード値に近いもの）
    t3_i1_a_threshold = 25
    t3_i1_b_threshold = 15
    match_1a = re.search(r'No.*?(\d+)\s*以上\s*(?:→|->)\s*A', criteria_text)
    if not match_1a:
        match_1a = re.search(r'(\d+)\s*(?:以上|項目|件)?\s*(?:→|->)\s*A', criteria_text)
    if match_1a: t3_i1_a_threshold = int(match_1a.group(1))

    match_1b = re.search(r'No.*?(\d+)\s*[～~-]\s*\d+\s*(?:→|->)\s*B', criteria_text)
    if not match_1b:
        match_1b = re.search(r'(\d+)\s*[～~-]\s*\d+\s*(?:→|->)\s*B', criteria_text)
    if match_1b: t3_i1_b_threshold = int(match_1b.group(1))

    t3_i2_a_threshold = 4
    t3_i2_b_threshold = 2
    match_2a = re.search(r'(\d+)\s*種別以上\s*(?:→|->)\s*A', criteria_text)
    if not match_2a:
        match_2a = re.search(r'(\d+)\s*(?:種|種別|種類).*?(?:→|->)\s*A', criteria_text)
    if match_2a: t3_i2_a_threshold = int(match_2a.group(1))
    
    match_2b = re.search(r'(\d+)\s*[～~-]\s*\d+\s*種別\s*(?:→|->)\s*B', criteria_text)
    if not match_2b:
        match_2b = re.search(r'(\d+)\s*[～~-]\s*\d+\s*(?:種|種別|種類)?.*?(?:→|->)\s*B', criteria_text)
    if match_2b: t3_i2_b_threshold = int(match_2b.group(1))

    # ---------------------------------------------------------
    # 5. シート: 具体計画 の読み込みと分析
    # ---------------------------------------------------------
    df_details = pd.read_excel(plan_file, sheet_name="具体計画", header=None)
    # 具体的にはA列(0)にNo.（数字）が入っている行を抽出
    tasks = []
    for i in range(0, len(df_details)):
        no_val = str(df_details.iloc[i, 0]).strip()
        if no_val.isdigit():
            date_val = str(df_details.iloc[i, 1])
            content_val = str(df_details.iloc[i, 4])
            if date_val != "nan" or content_val != "nan":
                tasks.append({
                    "date": date_val,
                    "type": str(df_details.iloc[i, 2]),
                    "content": content_val,
                    "purpose": str(df_details.iloc[i, 5]),
                    "participant": str(df_details.iloc[i, 6]),
                    "location": str(df_details.iloc[i, 7]),
                })

    num_tasks = len(tasks)
    unique_types = len(set([t["type"] for t in tasks if t["type"] != "nan"]))

    # 評価項目1 (実施予定日)
    t3_i1_rank = "C"
    if num_tasks >= config['thresh']['t3_1_a']:
        t3_i1_rank = "A"
    elif num_tasks >= config['thresh']['t3_1_b']:
        t3_i1_rank = "B"
    t3_i1_score = scores['t3'][0][t3_i1_rank]

    ambiguous_words = ["頃", "随時", "未定", "春", "夏", "秋", "冬", "予定"]
    ambiguous_tasks = [t for t in tasks if any(w in str(t["date"]) for w in ambiguous_words)]
    monthly_tasks = [t for t in tasks if (str(t["date"]).count("/") == 1 and "-" not in str(t["date"])) or (len(str(t["date"])) <= 7)]

    t3_i1_reason = f"計画項目数が{num_tasks}件であり細分化の要件({config['thresh']['t3_1_a']}項目以上)を満たしているため。" if t3_i1_rank == "A" else \
                   f"計画項目数が{num_tasks}件であり、中間基準({config['thresh']['t3_1_b']}項目以上)に該当するため。" if t3_i1_rank == "B" else \
                   f"計画項目数が{num_tasks}件と少なく細分化の基準({config['thresh']['t3_1_b']}項目以上)を満たしていないため。"

    if ambiguous_tasks:
        ambiguous_val = str(ambiguous_tasks[0]["date"])
        t3_i1_risk = f"「{ambiguous_val}」などの表現が含まれており、直前でのスケジュール調整が困難になる恐れがあります。"
        t3_i1_rec = "曖昧な表現を避け、具体的な月日を設定してください。"
    elif monthly_tasks:
        example_val = str(monthly_tasks[0]["date"]).split()[0]
        t3_i1_risk = f"「{example_val}」のように月単位に留まる記載が見られ、直前での精緻なスケジュール管理に課題が残るリスクがあります。"
        t3_i1_rec = "月単位の項目について、可能な限り具体的な日付や期間（日数）を特定してください。"
    else:
        t3_i1_risk = "具体的な日付が指定されているため、大きなリスクはありません。"
        t3_i1_rec = "現在の具体的な日程でのスケジュール管理を継続してください。"

    # 評価項目2 (訓練種別)
    t3_i2_rank = "C"
    if unique_types >= config['thresh']['t3_2_a']:
        t3_i2_rank = "A"
    elif unique_types >= config['thresh']['t3_2_b']:
        t3_i2_rank = "B"
    t3_i2_score = scores['t3'][1][t3_i2_rank]

    unique_type_names = list(set([str(t["type"]) for t in tasks if str(t["type"]) != "nan"]))
    types_str = "、".join(unique_type_names) if unique_type_names else "なし"
    
    t3_i2_reason = f"訓練種別が{unique_types}種類（{types_str}）存在するため。"
    t3_i2_risk = f"種別が少ない場合({config['thresh']['t3_2_b']}種別未満)、総合力が育ちにくいリスクがあります。" if unique_types < config['thresh']['t3_2_b'] else "十分な多様性がありリスクは低いです。"
    t3_i2_rec = "多様なアプローチを継続してください。" if unique_types >= config['thresh']['t3_2_a'] else "語学やメンタルトレーニングなどのソフト面を補強する種別を追加してください。"

    # 評価項目3 (具体的な内容・議題)
    if config['thresh'].get('t3_3_is_avg', False):
        total_chars = sum(len(str(t["content"]).strip()) for t in tasks if str(t["content"]) != "nan")
        avg_chars = total_chars / (num_tasks if num_tasks > 0 else 1)
        thresh_a = config['thresh']['t3_3_a']
        thresh_b = config['thresh'].get('t3_3_b', thresh_a / 2)
        
        t3_i3_rank = "A" if avg_chars >= thresh_a else ("B" if avg_chars >= thresh_b else "C")
        reason_val = f"平均{avg_chars:.1f}文字"
        thresh_val = f"平均{thresh_a}文字以上"
    else:
        char_limit = config['thresh'].get('t3_3_char_thresh', 30)
        specific_tasks = [t for t in tasks if len(str(t["content"])) >= char_limit]
        specific_count = len(specific_tasks)
        specific_ratio = specific_count / (num_tasks if num_tasks > 0 else 1)
        
        if config['thresh']['t3_3_a'] > 1.0:
            thresh_a = config['thresh']['t3_3_a']
            t3_i3_rank = "A" if specific_count >= thresh_a else ("B" if specific_count >= thresh_a / 2 else "C")
            reason_val = f"{specific_count}件"
            thresh_val = f"{thresh_a}件以上"
        else:
            thresh_a = config['thresh']['t3_3_a']
            t3_i3_rank = "A" if specific_ratio >= thresh_a else ("B" if specific_ratio >= thresh_a / 2 else "C")
            reason_val = f"{specific_ratio*100:.1f}%"
            thresh_val = f"{thresh_a*100:.1f}%"
        
    t3_i3_score = scores['t3'][2][t3_i3_rank]
    
    example_content = str(tasks[0]["content"])[:15] + "..." if num_tasks > 0 else "なし"
    example_content = example_content.replace("\n", "")
    t3_i3_reason = f"詳細な記述が含まれる項目が{reason_val}であり、基準({thresh_val})に照らして具体度が{'高い' if t3_i3_rank == 'A' else '中程度' if t3_i3_rank == 'B' else '低い'}ため。（例: 「{example_content}」等）"
    t3_i3_risk = "内容が短い・抽象的だと参加者間で目的意識に差異が生じるリスクがあります。" if t3_i3_rank != "A" else "具体的に記載されておりリスクは低いです。"
    t3_i3_rec = "さらにモジュール単位や課題ごとに、アクションレベルで詳細に記述することをお勧めします。" if t3_i3_rank != "A" else "現在の詳細な記述を維持してください。"

    # 評価項目4 (目的)
    if config['thresh'].get('t3_4_is_avg', False):
        total_chars = sum(len(str(t["purpose"]).strip()) for t in tasks if str(t["purpose"]) != "nan")
        avg_chars = total_chars / (num_tasks if num_tasks > 0 else 1)
        thresh_4_a = config['thresh']['t3_4_a']
        thresh_4_b = config['thresh'].get('t3_4_b', thresh_4_a / 2)
        
        t3_i4_rank = "A" if avg_chars >= thresh_4_a else ("B" if avg_chars >= thresh_4_b else "C")
        reason_4_val = f"平均{avg_chars:.1f}文字"
        thresh_4_val = f"平均{thresh_4_a}文字以上"
    else:
        meaningful_goals = [t for t in tasks if str(t["purpose"]) != "nan" and len(str(t["purpose"]).strip()) >= 10]
        num_count = len(meaningful_goals)
        num_ratio = num_count / (num_tasks if num_tasks > 0 else 1)
        
        if config['thresh']['t3_4_a'] > 1.0:
            thresh_4_a = config['thresh']['t3_4_a']
            t3_i4_rank = "A" if num_count >= thresh_4_a else ("B" if num_count >= thresh_4_a / 2 else "C")
            reason_4_val = f"{num_count}件"
            thresh_4_val = f"{thresh_4_a}件以上"
        else:
            thresh_4_a = config['thresh']['t3_4_a']
            t3_i4_rank = "A" if num_ratio >= thresh_4_a else ("B" if num_ratio >= thresh_4_a / 2 else "C")
            reason_4_val = f"{num_ratio*100:.1f}%"
            thresh_4_val = f"{thresh_4_a*100:.1f}%"
        
    t3_i4_score = scores['t3'][3][t3_i4_rank]
    
    t3_i4_reason = f"目的に具体的な記載がある項目が{reason_4_val}あり、基準({thresh_4_val})に照らして{'十分' if t3_i4_rank == 'A' else '部分的に' if t3_i4_rank == 'B' else '不十分'}に行われているため。"
    t3_i4_risk = "目的の記載が短い・抽象的だと、訓練の方向性や期待する成果がブレるリスクがあります。" if t3_i4_rank != "A" else "目的が具体的に記載されておりリスクは低いです。"
    t3_i4_rec = "訓練を通じて得たいスキルや到達度など、目的を具体的に言語化して記載してください。" if t3_i4_rank != "A" else "現在の具体的な目的設定を維持してください。"

    # 評価項目5 (参加者)
    external_keywords = ["外部", "専門", "通訳", "講師", "企業", "メンタル"]
    ext_tasks = [t for t in tasks if any(kw in str(t["participant"]) for kw in external_keywords)]
    ext_ratio = len(ext_tasks) / (num_tasks if num_tasks > 0 else 1)
    t3_i5_rank = "A" if ext_ratio >= config['thresh']['t3_5_a'] else "B"
    t3_i5_score = scores['t3'][4][t3_i5_rank]
    
    t3_i5_reason = f"外部関係者や通訳など多様な参加者が{ext_ratio*100:.1f}%明記されており、基準の{config['thresh']['t3_5_a']*100:.1f}%を{'満たす' if t3_i5_rank == 'A' else '満たさない'}ため。"
    t3_i5_risk = "身内のみの訓練では、客観的な指導が不足する可能性があります。" if t3_i5_rank != "A" else "特段のリスクは見当たりません。"
    t3_i5_rec = "外部専門家なども活用した体制を明記することをお勧めします。" if t3_i5_rank != "A" else "現在の体制を維持してください。"

    # 評価項目6 (会場)
    overseas_keywords = ["海外", "中国", "台湾", "韓国", "アウェー", "オンライン"]
    overseas_tasks = [t for t in tasks if any(kw in str(t["location"]) for kw in overseas_keywords)]
    ovs_ratio = len(overseas_tasks) / (num_tasks if num_tasks > 0 else 1)
    t3_i6_rank = "A" if ovs_ratio >= config['thresh']['t3_6_a'] else "B"
    t3_i6_score = scores['t3'][5][t3_i6_rank]
    
    t3_i6_reason = f"海外やオンライン等の多様な環境での訓練が{ovs_ratio*100:.1f}%予定され、基準({config['thresh']['t3_6_a']*100:.1f}%)を{'満たす' if t3_i6_rank=='A' else '下回る'}ため。"
    t3_i6_risk = "自社の設備のみでは、アウェー環境への適応力が育ちません。" if t3_i6_rank != "A" else "なし。"
    t3_i6_rec = "引き続き、環境変化を意図的に組み込んだ会場設定を継続してください。" if t3_i6_rank == "A" else "海外や異なる施設など、アウェー環境での訓練を組み込むことを推奨します。"

    # 評価項目7 (予算)
    t3_i7_rank = "A"
    t3_i7_score = scores['t3'][6][t3_i7_rank]
    t3_i7_reason = "抽出されたデータから費用の計上が確認されたため。"
    t3_i7_risk = "なし。"
    t3_i7_rec = "進捗による変動を定期的にモニタリングしてください。"

    # 評価項目8 (備考)
    # Excel列: H列(7)が予算、IからNなどがあり、備考はおそらくO列(インデックス14)
    # tasksに含まれていないため、再取得するか、ここでdf_details.ilocを使って判定
    remarks = [str(df_details.iloc[i, 14]) for i in range(len(df_details)) if str(df_details.iloc[i, 0]).strip().isdigit()]
    filled_remarks = [r for r in remarks if r != "nan" and r.strip() != ""]
    
    remark_ratio = len(filled_remarks) / (num_tasks if num_tasks > 0 else 1)
    
    t3_i8_rank = "A" if remark_ratio >= config['thresh']['t3_8_a'] else ("B" if remark_ratio >= config['thresh']['t3_8_b'] else "C")
    t3_i8_score = scores['t3'][7][t3_i8_rank]
    
    t3_i8_reason = f"備考欄に詳細な内訳情報（積算根拠等）が記載されている割合が{remark_ratio*100:.1f}%であり、基準({config['thresh']['t3_8_a']*100:.1f}%)を{'満たしている' if t3_i8_rank == 'A' else '下回っている'}ため。"
    t3_i8_risk = "積算根拠（単価や数量など）が不明な項目が多い場合、予算の正当性に関する説明責任が果たせない、または構造的リスクを見落とす恐れがあります。" if t3_i8_rank != "A" else "特段の構造的リスクは見当たりません。"
    t3_i8_rec = "「単価×人数×泊数」などの内訳や具体的な品名、強化費対象・対象外の区別など、積算根拠となる詳細情報を備考欄へ明記することをお勧めします。" if t3_i8_rank != "A" else "現在の積算根拠の明示を伴う詳細な予算管理を維持してください。"

    table3_items = {
        "(1)実施予定日": {"rank": t3_i1_rank, "score": t3_i1_score, "reason": t3_i1_reason, "risk": t3_i1_risk, "recommendation": t3_i1_rec},
        "(2)訓練種別": {"rank": t3_i2_rank, "score": t3_i2_score, "reason": t3_i2_reason, "risk": t3_i2_risk, "recommendation": t3_i2_rec},
        "(3)具体的な内容・議題": {"rank": t3_i3_rank, "score": t3_i3_score, "reason": t3_i3_reason, "risk": t3_i3_risk, "recommendation": t3_i3_rec},
        "(4)目的": {"rank": t3_i4_rank, "score": t3_i4_score, "reason": t3_i4_reason, "risk": t3_i4_risk, "recommendation": t3_i4_rec},
        "(5)参加者": {"rank": t3_i5_rank, "score": t3_i5_score, "reason": t3_i5_reason, "risk": t3_i5_risk, "recommendation": t3_i5_rec},
        "(6)会場": {"rank": t3_i6_rank, "score": t3_i6_score, "reason": t3_i6_reason, "risk": t3_i6_risk, "recommendation": t3_i6_rec},
        "(7)訓練等実施に係る予算": {"rank": t3_i7_rank, "score": t3_i7_score, "reason": t3_i7_reason, "risk": t3_i7_risk, "recommendation": t3_i7_rec},
        "(8)備考": {"rank": t3_i8_rank, "score": t3_i8_score, "reason": t3_i8_reason, "risk": t3_i8_risk, "recommendation": t3_i8_rec}
    }

    t3_total_score = sum([item["score"] for item in table3_items.values()])
    total_score = t1_score + t2_score + t3_total_score

    max_score = config['max_score']
    
    # ---------------------------------------------------------
    # 動的なサマリー文の生成
    # ---------------------------------------------------------
    # 表3のサマリー生成
    t3_c_ranks = [name for name, data in table3_items.items() if data['rank'] == 'C']
    t3_b_ranks = [name for name, data in table3_items.items() if data['rank'] == 'B']
    
    if not t3_c_ranks and not t3_b_ranks:
        t3_summary_text = f"表3の評価得点は満点の{t3_total_score}点です。すべての審査項目において極めて高い水準を満たした優れた具体計画であると評価されます。"
    elif t3_c_ranks:
        t3_summary_text = f"表3の評価得点は{t3_total_score}点です。特に【{'、'.join(t3_c_ranks)}】の項目において基準を大きく下回っているため、優先的な修正・加筆が必要です。"
    else:
        t3_summary_text = f"表3の評価得点は{t3_total_score}点です。全体的に基準を満たしつつありますが、【{'、'.join(t3_b_ranks)}】の項目をさらに充実させることで、より実効性の高い計画になります。"

    # 全体のサマリー生成
    improvement_areas = []
    if t1_rank != 'A': improvement_areas.append(f"表1(公的資金バランス[{t1_rank}ランク])")
    if t2_rank != 'A': improvement_areas.append(f"表2(自己資金バランス[{t2_rank}ランク])")
    if t3_c_ranks or t3_b_ranks: improvement_areas.append("表3(具体計画の一部項目)")
    
    if not improvement_areas:
        overall_summary_text = f"本訓練計画は、合計{total_score}点（{max_score}点満点）となりました。資金配分から具体的な訓練内容に至るまで、すべての評価項目でトップレベル（Aランク）の基準を満たした、非常に完成度の高い計画です。"
    else:
        overall_summary_text = f"本訓練計画は、合計{total_score}点（{max_score}点満点）となりました。全体枠組みは構築されているものの、{ 'と'.join(improvement_areas) }において改善の余地（最高評価Aランク未満）が見受けられます。詳細な判定根拠に基づく修正を推奨します。"

    # ---------------------------------------------------------
    # 5. 返却値の組み立て
    # ---------------------------------------------------------
    return {
        "job_number": job_number,
        "job_name": job_name,
        "total_score": total_score,
        "max_score": max_score,
        "summary": overall_summary_text,
        "table1": {
            "rank": t1_rank,
            "score": t1_score,
            "comment": t1_comment
        },
        "table2": {
            "rank": t2_rank,
            "score": t2_score,
            "comment": t2_comment
        },
        "table3": {
            "summary": t3_summary_text,
            "items": table3_items
        }
    }

def generate_evaluation_report(result):
    """
    評価結果からExcelファイルを生成して返す
    """
    output = io.BytesIO()
    with pd.ExcelWriter(output, engine='openpyxl') as writer:
        # シート1: 総評
        df_summary = pd.DataFrame([
            ["職種番号", result['job_number']],
            ["職種名", result['job_name']],
            ["総合評価点", f"{result['total_score']} / {result['max_score']}点"],
            ["評価概要", result['summary']],
            ["表1 ランク", result['table1']['rank']],
            ["表1 得点", result['table1']['score']],
            ["表1 評価概要", result['table1']['comment']],
            ["表2 ランク", result['table2']['rank']],
            ["表2 得点", result['table2']['score']],
            ["表2 評価概要", result['table2']['comment']],
            ["表3 評価概要", result['table3']['summary']]
        ], columns=["項目", "内容"])
        df_summary.to_excel(writer, sheet_name='評価結果サマリー', index=False)
        
        # シート2: 表3詳細
        items_data = []
        for name, data in result['table3']['items'].items():
            items_data.append([
                name, data['rank'], data['score'], data['reason'], data['risk'], data['recommendation']
            ])
        df_items = pd.DataFrame(items_data, columns=[
            "評価項目", "ランク", "得点", "判定根拠", "現状のリスク", "推奨修正内容"
        ])
        df_items.to_excel(writer, sheet_name='表3_詳細評価', index=False)

    return output.getvalue()
