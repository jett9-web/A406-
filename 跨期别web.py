import streamlit as st
import pandas as pd
import openpyxl
import io

st.set_page_config(page_title="跨期别审核", page_icon="📊", layout="wide")

st.title("跨期别审核小程序网页版")
st.caption("国家统计局铜仁调查队")

def process_files(uploaded_file):
    """
    处理上传的 Excel 文件（包含两个工作表：上季度、本季度），
    返回处理后的 Excel 文件的 bytes 对象。
    """
    # 读取两个工作表
    df1 = pd.read_excel(uploaded_file, sheet_name='上季度', engine='openpyxl')
    df2 = pd.read_excel(uploaded_file, sheet_name='本季度', engine='openpyxl')

    # 创建内存缓冲区
    output_buffer = io.BytesIO()
    with pd.ExcelWriter(output_buffer, engine='openpyxl') as writer:
        # ---------- 猪 ----------
        df2['猪跨期别'] = df1['猪畜禽存栏量（头/只）'] - df2['猪畜禽出栏量（头/只）']
        pig_filtered = df2[(df2['猪跨期别'] < 0) & (df2['猪跨期别'].notna())]
        if not pig_filtered.empty:
            pig_filtered = pig_filtered[['序号', '市(州)', '县(区、市)', '乡(镇、街道)', '村(据、社区)',
                                         '行政区划代码', '期别(年)', '状态', '猪跨期别']]
            pd.DataFrame(['猪跨期别异常数据（上期存栏 - 本期出栏）']).to_excel(
                writer, sheet_name='猪跨期别异常', index=False, header=False, startrow=0
            )
            pig_filtered.to_excel(writer, sheet_name='猪跨期别异常', index=False, startrow=1)
        else:
            pd.DataFrame().to_excel(writer, sheet_name='猪无异常数据', index=False)

        # ---------- 牛 ----------
        df2['牛跨期别'] = df1['牛畜禽存栏量（头/只）'] - df2['牛畜禽出栏量（头/只）']
        cow_filtered = df2[(df2['牛跨期别'] < 0) & (df2['牛跨期别'].notna())]
        if not cow_filtered.empty:
            cow_filtered = cow_filtered[['序号', '市(州)', '县(区、市)', '乡(镇、街道)', '村(据、社区)',
                                         '行政区划代码', '期别(年)', '状态', '牛跨期别']]
            pd.DataFrame(['牛跨期别异常数据（上期存栏 - 本期出栏）']).to_excel(
                writer, sheet_name='牛跨期别异常', index=False, header=False, startrow=0
            )
            cow_filtered.to_excel(writer, sheet_name='牛跨期别异常', index=False, startrow=1)
        else:
            pd.DataFrame().to_excel(writer, sheet_name='牛无异常数据', index=False)

        # ---------- 羊 ----------
        df2['羊跨期别'] = df1['羊畜禽存栏量（头/只）'] - df2['羊畜禽出栏量（头/只）']
        sheep_filtered = df2[(df2['羊跨期别'] < 0) & (df2['羊跨期别'].notna())]
        if not sheep_filtered.empty:
            sheep_filtered = sheep_filtered[['序号', '市(州)', '县(区、市)', '乡(镇、街道)', '村(据、社区)',
                                             '行政区划代码', '期别(年)', '状态', '羊跨期别']]
            pd.DataFrame(['羊跨期别异常数据（上期存栏 - 本期出栏）']).to_excel(
                writer, sheet_name='羊跨期别异常', index=False, header=False, startrow=0
            )
            sheep_filtered.to_excel(writer, sheet_name='羊跨期别异常', index=False, startrow=1)
        else:
            pd.DataFrame().to_excel(writer, sheet_name='羊无异常数据', index=False)

        # ---------- 活家禽 ----------
        df2['活家禽跨期别'] = df1['活家禽畜禽存栏量（头/只）'] - df2['活家禽畜禽出栏量（头/只）']
        bird_filtered = df2[(df2['活家禽跨期别'] < 0) & (df2['活家禽跨期别'].notna())]
        if not bird_filtered.empty:
            bird_filtered = bird_filtered[['序号', '市(州)', '县(区、市)', '乡(镇、街道)', '村(据、社区)',
                                           '行政区划代码', '期别(年)', '状态', '活家禽跨期别']]
            pd.DataFrame(['活家禽跨期别异常数据（上期存栏 - 本期出栏）']).to_excel(
                writer, sheet_name='活家禽跨期别异常', index=False, header=False, startrow=0
            )
            bird_filtered.to_excel(writer, sheet_name='活家禽跨期别异常', index=False, startrow=1)
        else:
            pd.DataFrame().to_excel(writer, sheet_name='活家禽无异常数据', index=False)

    output_buffer.seek(0)
    return output_buffer.getvalue()


# Streamlit 界面
uploaded_file = st.file_uploader("请选择包含【上季度】和【本季度】工作表的 Excel 文件", type=['xlsx', 'xls'])

if uploaded_file is not None:
    st.write(f"已上传：{uploaded_file.name}")

    if st.button("开始审核"):
        with st.spinner("正在处理数据，请稍候..."):
            try:
                result_bytes = process_files(uploaded_file)

                st.download_button(
                    label="下载审核结果",
                    data=result_bytes,
                    file_name="跨期别审核结果.xlsx",
                    mime="application/vnd.openxmlformats-officedocument.spreadsheetml.sheet"
                )
                st.success("处理完成！点击上方按钮下载结果。")
            except Exception as e:
                st.error(f"处理过程中发生错误：{e}")
                st.stop()