import win32com.client as win32
import os, time, shutil, tkinter as tk
from tkinter import filedialog, messagebox
from datetime import datetime, timedelta

# =================================================
# 全局：偏移量（由 GUI 控制）
# =================================================
TOA_X_OFFSET   = -1
FINAL_X_OFFSET =  3

# =================================================
# 固定配置
# =================================================

# ===== 4G summary 模板（最多 4 页）=====
SLIDE_TEMPLATE_4G = [
    ["图表 36", "图表 37", "图表 40", "图表 41"],  # 第1页
    ["图表 42", "图表 35", "图表 38", "图表 39"],  # 第2页
    ["图表 44", "图表 45", "图表 34", "图表 43"],  # 第3页
    ["图表 46"],                                  # 第4页
]

# ===== 2G summary 模板（3 页）=====
SLIDE_TEMPLATE_2G = [
    ["图表 34", "图表 35", "图表 36", "图表 37"],  # 第1页
    ["图表 32", "图表 24", "图表 30", "图表 31"],  # 第2页
    ["图表 38", "图表 28", "图表 39", "图表 33"],  # 第3页
]

AXIS_LEFT_PADDING   = 35
AXIS_RIGHT_PADDING = 15

TMP_DIR = r"C:\ppt_tmp_png"

# =================================================
# Excel 日期读取
# =================================================
def read_date_config_from_excel(ws):
    def get_date(cell):
        v = ws.Range(cell).Value
        if isinstance(v, (int, float)):
            base = datetime(1899, 12, 30)
            return base + timedelta(days=int(v))
        elif isinstance(v, datetime):
            return v
        else:
            return datetime.strptime(str(v), "%Y-%m-%d")

    start_date = get_date("BV1")
    end_date   = get_date("BV2")
    toa_date   = get_date("BV3")
    final_days = int(ws.Range("BV4").Value)

    return start_date, end_date, toa_date, final_days

# =================================================
# 工具函数
# =================================================
def find_chart_object(ws, name):
    for co in ws.ChartObjects():
        if co.Name == name:
            return co
    raise Exception(f"Chart not found: {name}")

def find_shape_recursive(shapes, target_name):
    target_name = target_name.lower()
    for shp in shapes:
        try:
            if shp.Name.lower() == target_name:
                return shp
        except:
            pass
        try:
            if shp.Type == 6:   # group
                found = find_shape_recursive(shp.GroupItems, target_name)
                if found:
                    return found
        except:
            pass
    return None

# =================================================
# ⭐ 对齐 + 换图（顺序稳定版）
# =================================================
def full_update(
    slide, ws, chart_names,
    CHART_START_DATE, CHART_END_DATE, TOA_DATE, FINAL_DAYS
):
    # ① 固定坑位顺序
    old_shapes = [s for s in slide.Shapes if s.Type == 13]
    if not old_shapes:
        return

    old_shapes.sort(key=lambda s: (s.Top, s.Left))

    old_positions = []
    for shp in old_shapes:
        old_positions.append({
            "Left": shp.Left, "Top": shp.Top,
            "Width": shp.Width, "Height": shp.Height
        })
        shp.Delete()

    # ② 导出 Excel 图表（保持模板顺序）
    exported_imgs = []
    for cname in chart_names:
        co = find_chart_object(ws, cname)
        co.Activate()
        time.sleep(0.2)
        img_path = os.path.join(
            TMP_DIR, f"slide{slide.SlideIndex}_{cname}.png"
        )
        co.Chart.Export(img_path, "PNG")
        exported_imgs.append(img_path)

    # ③ 插入 PPT
    pasted_shapes = []
    for img_path in exported_imgs:
        shp = slide.Shapes.AddPicture(
            FileName=os.path.abspath(img_path),
            LinkToFile=False,
            SaveWithDocument=True,
            Left=0, Top=0, Width=-1, Height=-1
        )
        pasted_shapes.append(shp)

    # ④ 还原位置
    for shp, pos in zip(pasted_shapes, old_positions):
        shp.Left   = pos["Left"]
        shp.Top    = pos["Top"]
        shp.Width  = pos["Width"]
        shp.Height = pos["Height"]

    # ⑤ Send to Back
    for shp in pasted_shapes:
        shp.ZOrder(1)   # msoSendToBack

    # ⑥ 对齐 TOA / Final
    auto_align_markers_for_column_groups(
        slide, pasted_shapes,
        CHART_START_DATE, CHART_END_DATE, TOA_DATE, FINAL_DAYS
    )

# =================================================
# ⭐ 每列一套标记 + 覆盖上下两张图
# =================================================
def auto_align_markers_for_column_groups(
    slide, chart_shapes,
    CHART_START_DATE, CHART_END_DATE, TOA_DATE, FINAL_DAYS
):
    if len(chart_shapes) < 2:
        return

    charts_sorted = sorted(chart_shapes, key=lambda x: x.Left)
    mid_x = (charts_sorted[0].Left + charts_sorted[-1].Left) / 2

    left_charts  = [c for c in charts_sorted if c.Left <= mid_x]
    right_charts = [c for c in charts_sorted if c.Left >  mid_x]

    def align_group(charts, suffix):
        if not charts:
            return

        toa_line    = find_shape_recursive(slide.Shapes, f"TOA_Line_{suffix}")
        toa_label   = find_shape_recursive(slide.Shapes, f"TOA_Label_{suffix}")
        final_box   = find_shape_recursive(slide.Shapes, f"Final_Box_{suffix}")
        final_label = find_shape_recursive(slide.Shapes, f"Final_Label_{suffix}")

        if not (toa_line and toa_label and final_box and final_label):
            return

        total_days = (CHART_END_DATE - CHART_START_DATE).days
        if total_days <= 0:
            return

        toa_ratio = (TOA_DATE - CHART_START_DATE).days / total_days
        toa_ratio = max(0, min(1, toa_ratio))

        final_start = CHART_END_DATE - timedelta(days=FINAL_DAYS)
        final_ratio = (final_start - CHART_START_DATE).days / total_days
        final_ratio = max(0, min(1, final_ratio))

        axis_lefts, axis_rights = [], []
        for c in charts:
            axis_lefts.append(c.Left + AXIS_LEFT_PADDING)
            axis_rights.append(c.Left + c.Width - AXIS_RIGHT_PADDING)

        col_left  = min(axis_lefts)
        col_right = max(axis_rights)
        col_width = col_right - col_left

        top_y    = min(c.Top for c in charts)
        bottom_y = max(c.Top + c.Height for c in charts)
        raw_top    = top_y
        raw_height = bottom_y - top_y

        # ---- TOA ----
        toa_x = col_left + col_width * toa_ratio + TOA_X_OFFSET
        toa_line.Left   = toa_x
        toa_line.Top    = raw_top
        toa_line.Height = raw_height

        toa_label.Left = toa_x - toa_label.Width / 2
        toa_label.Top  = raw_top - toa_label.Height - 5

        # ---- Final ----
        pixels_per_day = col_width / total_days
        final_left  = col_left + col_width * final_ratio + FINAL_X_OFFSET
        final_width = pixels_per_day * FINAL_DAYS

        final_box.Left   = final_left
        final_box.Top    = raw_top
        final_box.Width  = final_width
        final_box.Height = raw_height

        final_label.Left = final_left + final_width / 2 - final_label.Width / 2
        final_label.Top  = raw_top - final_label.Height - 5

    align_group(left_charts,  "L")
    align_group(right_charts, "R")

# =================================================
# 主执行（Preview / Full）
# =================================================
def run(mode):
    global TOA_X_OFFSET, FINAL_X_OFFSET

    try:
        # ===== 从 GUI 读取参数 =====
        base_slide = int(start_slide_var.get())
        page_count = int(page_count_var.get())
        report_type = report_type_var.get()

        # 根据模式选择 Sheet & 模板
        if report_type == "2G":
            sheet_name = "2G summary"
            slide_template = SLIDE_TEMPLATE_2G
        else:
            sheet_name = "4G summary"
            slide_template = SLIDE_TEMPLATE_4G

        if page_count > len(slide_template):
            messagebox.showerror(
                "Error",
                f"{report_type} summary 最多支持 {len(slide_template)} 页"
            )
            return

        # 选择文件
        excel_file = filedialog.askopenfilename(
            title="Select Excel file",
            filetypes=[("Excel files", "*.xlsx *.xls")]
        )
        if not excel_file:
            return

        ppt_file = filedialog.askopenfilename(
            title="Select PowerPoint file",
            filetypes=[("PowerPoint files", "*.pptx")]
        )
        if not ppt_file:
            return

        # 启动 Excel
        excel = win32.DispatchEx("Excel.Application")
        excel.Visible = True
        time.sleep(1)

        wb = excel.Workbooks.Open(excel_file)
        ws = wb.Worksheets(sheet_name)
        ws.Activate()

        CHART_START_DATE, CHART_END_DATE, TOA_DATE, FINAL_DAYS = \
            read_date_config_from_excel(ws)

        # 打开 PPT
        os.startfile(ppt_file)
        ppt = None
        for _ in range(10):
            try:
                time.sleep(1)
                ppt = win32.GetActiveObject("PowerPoint.Application")
                break
            except:
                pass
        if not ppt:
            raise Exception("Cannot get PowerPoint instance.")

        presentation = ppt.ActivePresentation

        # Full 模式：准备临时目录
        if mode == "full":
            if os.path.exists(TMP_DIR):
                shutil.rmtree(TMP_DIR)
            os.makedirs(TMP_DIR, exist_ok=True)

        # ---- 主循环 ----
        for i in range(page_count):
            chart_names = slide_template[i]
            slide_no = base_slide + i
            slide = presentation.Slides(slide_no)

            if mode == "preview":
                chart_shapes = [s for s in slide.Shapes if s.Type == 13]
                if chart_shapes:
                    auto_align_markers_for_column_groups(
                        slide, chart_shapes,
                        CHART_START_DATE, CHART_END_DATE, TOA_DATE, FINAL_DAYS
                    )
            else:
                full_update(
                    slide, ws, chart_names,
                    CHART_START_DATE, CHART_END_DATE, TOA_DATE, FINAL_DAYS
                )

        presentation.Save()
        wb.Close(False)
        excel.Quit()

        messagebox.showinfo("Done", f"{report_type} {mode.upper()} completed!")

    except Exception as e:
        messagebox.showerror("Error", str(e))

# =================================================
# GUI
# =================================================
root = tk.Tk()
root.title("PPT TOA / Final Tool (4G / 2G Dual Mode)")

frame = tk.Frame(root, padx=15, pady=15)
frame.pack()

# ---- Report Type ----
tk.Label(frame, text="Report Type").grid(row=0, column=0, sticky="w")
report_type_var = tk.StringVar(value="4G")
tk.OptionMenu(frame, report_type_var, "4G", "2G").grid(row=0, column=1, sticky="w")

# ---- Start Slide ----
tk.Label(frame, text="Start Slide").grid(row=1, column=0, sticky="w")
start_slide_var = tk.StringVar(value="18")
tk.Entry(frame, textvariable=start_slide_var, width=10).grid(row=1, column=1, sticky="w")

# ---- Page Count ----
tk.Label(frame, text="Page Count").grid(row=2, column=0, sticky="w")
page_count_var = tk.StringVar(value="4")
tk.OptionMenu(frame, page_count_var, "1", "2", "3", "4").grid(row=2, column=1, sticky="w")

# ---- TOA Offset ----
tk.Label(frame, text="TOA X Offset").grid(row=3, column=0, sticky="w")
toa_scale = tk.Scale(frame, from_=-20, to=20, orient="horizontal", length=250)
toa_scale.set(TOA_X_OFFSET)
toa_scale.grid(row=3, column=1)

# ---- Final Offset ----
tk.Label(frame, text="Final X Offset").grid(row=4, column=0, sticky="w")
final_scale = tk.Scale(frame, from_=-20, to=20, orient="horizontal", length=250)
final_scale.set(FINAL_X_OFFSET)
final_scale.grid(row=4, column=1)

def update_offsets():
    global TOA_X_OFFSET, FINAL_X_OFFSET
    TOA_X_OFFSET   = toa_scale.get()
    FINAL_X_OFFSET = final_scale.get()

# ---- Buttons ----
tk.Button(frame, text="Preview Align",
          command=lambda: (update_offsets(), run("preview"))
          ).grid(row=5, column=0, pady=10)

tk.Button(frame, text="Full Update",
          command=lambda: (update_offsets(), run("full"))
          ).grid(row=5, column=1, pady=10)

root.mainloop()
