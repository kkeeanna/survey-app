from flask import Flask, request, render_template, jsonify, send_file
import json
import os
import uuid
from datetime import datetime
from openpyxl import Workbook
from openpyxl.styles import Font, PatternFill, Alignment, Border, Side
import threading

app = Flask(__name__)
# 优先读取环境变量，否则使用默认路径
DATA_DIR = os.environ.get("SURVEY_DATA_DIR") or os.path.join(os.path.dirname(__file__), "data")
os.makedirs(DATA_DIR, exist_ok=True)
lock = threading.Lock()

def load_submissions():
    path = os.path.join(DATA_DIR, "submissions.json")
    if os.path.exists(path):
        with open(path, "r", encoding="utf-8") as f:
            return json.load(f)
    return []

def save_submissions(data):
    path = os.path.join(DATA_DIR, "submissions.json")
    with lock:
        with open(path, "w", encoding="utf-8") as f:
            json.dump(data, f, ensure_ascii=False, indent=2)

@app.route("/")
def index():
    return render_template("index.html")

@app.route("/submit", methods=["POST"])
def submit():
    try:
        form = request.form
        submission = {
            "id": str(uuid.uuid4())[:8],
            "submit_time": datetime.now().strftime("%Y-%m-%d %H:%M:%S"),
            "q1_usage_duration": form.get("q1"),
            "q2_house_size": form.get("q2"),
            "q3_pet_owner": form.get("q3"),
            "q4_house_type": form.get("q4"),
            "q4_1_multi_house": form.get("q4_1") if form.get("q4_1") else "",
            "q5_usage_freq": form.get("q5"),
            "q6_pay_price": form.get("q6"),
            "q7_price_perception": form.get("q7"),
            "q8_next_budget": form.get("q8"),
            "q8_1_premium_accept": form.get("q8_1") if form.get("q8_1") else "",
            "q8_2_downgrade_will": form.get("q8_2") if form.get("q8_2") else "",
            "q9_priority_func": request.form.getlist("q9"),
            "q10_satisfied_func": form.get("q10"),
            "q11_pain_points": request.form.getlist("q11"),
            "q12_hair_tangle": form.get("q12"),
            "q12_1_tangle_type": form.get("q12_1") if form.get("q12_1") else "",
            "q13_nps": form.get("q13"),
            "q14_low_score_reason": form.get("q14") if form.get("q14") else "",
            "q15_repurchase": form.get("q15"),
            "q15_1_replace_choice": form.get("q15_1") if form.get("q15_1") else "",
            "q16_aftersale_sat": form.get("q16"),
            "q17_upgrade_demand": form.get("q17") if form.get("q17") else "",
            "q18_new_function": form.get("q18") if form.get("q18") else "",
            "q19_mop_clean": form.get("q19"),
        }
        submissions = load_submissions()
        submissions.append(submission)
        save_submissions(submissions)
        return jsonify({"success": True, "msg": "提交成功！感谢您的反馈！"})
    except Exception as e:
        return jsonify({"success": False, "msg": str(e)}), 500

@app.route("/thankyou")
def thankyou():
    return render_template("thankyou.html")

@app.route("/export")
def export_excel():
    """导出所有数据为 Excel"""
    submissions = load_submissions()
    if not submissions:
        return "暂无数据", 404

    wb = Workbook()
    ws = wb.active
    ws.title = "问卷数据"

    headers = [
        "编号", "提交时间",
        "1.使用时长", "2.居住面积", "3.养宠情况",
        "4.住房类型", "4-1.多户型使用",
        "5.使用频率",
        "6.成交价格", "7.定价评价",
        "8.换新预算", "8-1.加价接受度", "8-2.精简版意愿",
        "9.决胜功能(多选)", "10.最满意功能",
        "11.核心痛点(多选)",
        "12.毛发缠绕", "12-1.缠绕类型",
        "13.NPS评分",
        "14.低分原因",
        "15.复购意愿", "15-1.流失去向",
        "16.售后满意度",
        "17.升级需求(文本)", "18.新增功能建议(文本)",
        "19.自动洗拖布(校验)",
    ]
    keys = [
        "id", "submit_time",
        "q1_usage_duration", "q2_house_size", "q3_pet_owner",
        "q4_house_type", "q4_1_multi_house",
        "q5_usage_freq",
        "q6_pay_price", "q7_price_perception",
        "q8_next_budget", "q8_1_premium_accept", "q8_2_downgrade_will",
        "q9_priority_func", "q10_satisfied_func",
        "q11_pain_points",
        "q12_hair_tangle", "q12_1_tangle_type",
        "q13_nps",
        "q14_low_score_reason",
        "q15_repurchase", "q15_1_replace_choice",
        "q16_aftersale_sat",
        "q17_upgrade_demand", "q18_new_function",
        "q19_mop_clean",
    ]

    header_font = Font(bold=True, color="FFFFFF", size=10)
    header_fill = PatternFill(start_color="4472C4", end_color="4472C4", fill_type="solid")
    thin_border = Border(
        left=Side(style="thin"), right=Side(style="thin"),
        top=Side(style="thin"), bottom=Side(style="thin"),
    )

    for ci, h in enumerate(headers, 1):
        c = ws.cell(1, ci, h)
        c.font = header_font
        c.fill = header_fill
        c.alignment = Alignment(horizontal="center", vertical="center", wrap_text=True)
        c.border = thin_border

    for ri, sub in enumerate(submissions, 2):
        for ci, k in enumerate(keys, 1):
            val = sub.get(k, "")
            if isinstance(val, list):
                val = "; ".join(val)
            cell = ws.cell(ri, ci, val)
            cell.alignment = Alignment(horizontal="center", vertical="center", wrap_text=True)
            cell.border = thin_border

    ws.freeze_panes = "A2"
    ws.auto_filter.ref = f"A1:{chr(64+len(headers))}{len(submissions)+1}"

    for i, w in enumerate([10, 20, 16, 14, 12, 18, 12, 16, 14, 20, 18, 18, 18, 30, 20, 30, 18, 18, 10, 20, 18, 24, 18, 30, 30, 16], 1):
        ws.column_dimensions[chr(64+i) if i <= 26 else "A"].width = w

    path = os.path.join(DATA_DIR, f"survey_export_{datetime.now().strftime('%Y%m%d_%H%M%S')}.xlsx")
    wb.save(path)
    return send_file(path, as_attachment=True, download_name="问卷数据.xlsx")

if __name__ == "__main__":
    port = int(os.environ.get("PORT", 5000))
    debug = os.environ.get("FLASK_ENV") == "development"
    print("=" * 50)
    print("石头扫地机器人问卷调查系统")
    print("=" * 50)
    print(f"服务已启动，端口: {port}")
    print(f"数据目录: {DATA_DIR}")
    print("=" * 50)
    app.run(host="0.0.0.0", port=port, debug=debug)
