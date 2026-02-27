import streamlit as st
import pandas as pd
import io
import os
from evaluation_logic import evaluate_plan, generate_evaluation_report

st.set_page_config(page_title="技能五輪訓練計画 評価システム", layout="wide")

def check_password():
    """Returns `True` if the user had the correct password."""
    # パスワードの設定: 環境変数 STREAMLIT_PASSWORD または st.secrets["password"] を優先し、デフォルトは "shanghai" とする
    EXPECTED_PASSWORD = os.environ.get("STREAMLIT_PASSWORD", "shanghai")
    
    def password_entered():
        if st.session_state["password"] == EXPECTED_PASSWORD:
            st.session_state["password_correct"] = True
            del st.session_state["password"]  # don't store password
        else:
            st.session_state["password_correct"] = False

    if "password_correct" not in st.session_state:
        st.text_input("パスワードを入力してください", type="password", key="password", on_change=password_entered)
        return False
    elif not st.session_state["password_correct"]:
        st.text_input("パスワードを入力してください", type="password", key="password", on_change=password_entered)
        st.error("パスワードが間違っています。正しいパスワードを入力してください。")
        return False
    else:
        return True

if not check_password():
    st.stop()

st.title("技能五輪国際大会上海大会 訓練計画自動評価システム")

st.markdown("""
このシステムは、各職種の訓練計画（Excel）と評価基準（Excel）をアップロードし、自動評価を行うWebアプリです。
""")

col1, col2 = st.columns(2)
with col1:
    criteria_file = st.file_uploader("1. [評価基準] ファイルをアップロード", type=['xls', 'xlsx'])
with col2:
    plan_file = st.file_uploader("2. [職種別分科会訓練計画] ファイルをアップロード", type=['xls', 'xlsx'])

if criteria_file:
    try:
        from evaluation_logic import parse_criteria_info
        config = parse_criteria_info(criteria_file)
        with st.expander("⚙️ 読み込まれた評価基準の設定値を確認する", expanded=False):
            st.markdown(f"**算出された総合満点**: {config['max_score']}点")
            st.markdown("**(各項目のAランク合格ライン)**")
            st.markdown(f"- 表1(公的資金比率): {config['thresh']['t1_a']*100:.0f}% 以上")
            st.markdown(f"- 表2(自己資金比率): {config['thresh']['t2_a']*100:.0f}% 以上")
            st.markdown(f"- 表3(1) 項目数: {config['thresh']['t3_1_a']}件 以上")
            st.markdown(f"- 表3(2) 訓練種別数: {config['thresh']['t3_2_a']}種 以上")
            # 表3(3) 内容の具体性
            if config['thresh'].get('t3_3_is_avg', False):
                t3_3_str = f"全タスクの平均 {config['thresh']['t3_3_a']}文字 以上"
            else:
                t3_3_char = config['thresh'].get('t3_3_char_thresh', 30)
                t3_3_a = config['thresh']['t3_3_a']
                if t3_3_a == 0.50 and t3_3_char != 30:
                    t3_3_str = f"1件あたり {t3_3_char}字 以上"
                else:
                    ratio_str = f"{t3_3_a}件 以上" if t3_3_a > 1.0 else f"{t3_3_a*100:.0f}% 以上"
                    t3_3_str = f"{ratio_str} （評価条件: 1件あたり {t3_3_char}文字以上）"
            st.markdown(f"- 表3(3) 内容の具体性: {t3_3_str}")
            
            # 表3(4) 目的の明記
            if config['thresh'].get('t3_4_is_avg', False):
                t3_4_str = f"全タスクの平均 {config['thresh']['t3_4_a']}文字 以上"
            else:
                t3_4_a = config['thresh']['t3_4_a']
                t3_4_str = f"{t3_4_a}件 以上" if t3_4_a > 1.0 else f"{t3_4_a*100:.0f}% 以上"
            st.markdown(f"- 表3(4) 目的の明記: {t3_4_str}")
            st.markdown(f"- 表3(5) 外部関係者参加割合: {config['thresh']['t3_5_a']*100:.0f}% 以上")
            st.markdown(f"- 表3(6) アウェー環境割合: {config['thresh']['t3_6_a']*100:.0f}% 以上")
            st.info("※これらの数値が表中のテキストから自動抽出され、評価の採点時に使用されます。想定と異なる場合は、Excel「評価基準」ファイルのチェックポイント欄（『◯◯件以上』などの記載）を修正して再度アップロードしてください。")
        # Ensure we reset the file pointer for later reading during evaluate_plan
        criteria_file.seek(0)
    except Exception as e:
        st.warning(f"評価基準の読み取りプレビューに失敗しました（評価実行時には再試行されます）: {e}")

if criteria_file and plan_file:
    if st.button("評価を実行"):
        with st.spinner("評価中..."):
            try:
                # 評価の実行
                result = evaluate_plan(criteria_file, plan_file)
                
                # 評価結果の表示
                st.subheader("評価結果: " + result['job_name'])
                st.write(f"**職種番号**: {result['job_number']}")
                st.write(f"**総合評価点**: {result['total_score']} / {result['max_score']}点")
                
                st.markdown("### 評価概要 (全体)")
                st.info(result['summary'])
                
                # 表レベルの評価
                col_t1, col_t2 = st.columns(2)
                with col_t1:
                    st.markdown("#### 表1 (公的資金バランス)")
                    st.write(f"**ランク**: {result['table1']['rank']} / **得点**: {result['table1']['score']}")
                    st.write(result['table1']['comment'])
                with col_t2:
                    st.markdown("#### 表2 (自己資金バランス)")
                    st.write(f"**ランク**: {result['table2']['rank']} / **得点**: {result['table2']['score']}")
                    st.write(result['table2']['comment'])
                
                # 表3の評価
                st.markdown("### 表3 (具体計画) 評価概要")
                st.write(result['table3']['summary'])
                
                st.markdown("#### 評価項目別の詳細")
                for item_name, item_res in result['table3']['items'].items():
                    with st.expander(f"{item_name} (ランク: {item_res['rank']}, 得点: {item_res['score']})"):
                        st.markdown(f"**判定の根拠**: {item_res['reason']}")
                        st.markdown(f"**現状のリスク**: {item_res['risk']}")
                        st.markdown(f"**推奨修正内容**: {item_res['recommendation']}")
                
                # 出力Excelのエクスポート
                st.success("評価が完了しました。以下のボタンから評価結果（Excel）をダウンロードできます。")
                excel_data = generate_evaluation_report(result)
                st.download_button(
                    label="評価結果をダウンロード (.xlsx)",
                    data=excel_data,
                    file_name=f"評価結果_{result['job_number']}_{result['job_name']}.xlsx",
                    mime="application/vnd.openxmlformats-officedocument.spreadsheetml.sheet"
                )

            except Exception as e:
                st.error(f"エラーが発生しました: {e}")
                st.exception(e)
