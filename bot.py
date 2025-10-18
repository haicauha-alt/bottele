import os
from datetime import datetime
from telegram import Update
from telegram.ext import Application, CommandHandler, ContextTypes
from openpyxl import Workbook, load_workbook

# 🔑 Token bot Telegram
TOKEN = "8139627525:AAGG7BVlEAoisKrTCkZDanpLlOf_UCwbsS4"
FILE_NAME = "ketqua.xlsx"

# 📋 Bảng phân loại hiển thị
PHAN_LOAI_LABELS = {
    1: "Bào",
    2: "Tiềm năng",
    3: "Shark",
    4: "Tự chạy chỉ tiêu"
}

# 🧾 Hàm lưu vào Excel
def save_to_excel(link_fb, tai_khoan, phan_loai):
    thoi_gian = datetime.now().strftime("%Y-%m-%d %H:%M:%S")

    if not os.path.exists(FILE_NAME):
        wb = Workbook()
        ws = wb.active
        ws.title = "Danh sách"
        ws.append(["Thời gian", "Link Facebook", "Tên tài khoản", "Phân loại"])
        wb.save(FILE_NAME)

    wb = load_workbook(FILE_NAME)
    ws = wb.active
    ws.append([thoi_gian, link_fb, tai_khoan, phan_loai])
    wb.save(FILE_NAME)

# /start
async def start(update: Update, context: ContextTypes.DEFAULT_TYPE):
    await update.message.reply_text(
        "👋 Chào bạn!\n\n"
        "📥 **Nhập dữ liệu:**\n"
        "/nhap <LinkFB> <TenTaiKhoan> <PhanLoai>\n"
        "Ví dụ: /nhap https://facebook.com/kunz hiha123 3\n\n"
        "🔍 **Xem thông tin:**\n"
        "/xem <Từ khóa hoặc số loại>\n"
        "Ví dụ:\n"
        "/xem hiha123 → xem tài khoản\n"
        "/xem 2 → xem loại 'Tiềm năng'\n\n"
        "🗑 **Xóa tài khoản:**\n"
        "/xoa <TenTaiKhoan>"
    )

# /nhap
async def nhap(update: Update, context: ContextTypes.DEFAULT_TYPE):
    if len(context.args) < 3:
        await update.message.reply_text("❌ Sai cú pháp!\nVí dụ: /nhap https://facebook.com/kunz hiha123 2")
        return

    link_fb = context.args[0]
    tai_khoan = context.args[1]
    try:
        phan_loai = int(context.args[2])
    except ValueError:
        await update.message.reply_text("❌ Phân loại phải là số (1, 2, 3, hoặc 4)!")
        return

    if phan_loai not in [1, 2, 3, 4]:
        await update.message.reply_text("❌ Phân loại chỉ được là 1, 2, 3 hoặc 4!")
        return

    if os.path.exists(FILE_NAME):
        wb = load_workbook(FILE_NAME)
        ws = wb.active
        for row in ws.iter_rows(min_row=2, values_only=True):
            _, link_old, tk_old, _ = row
            if str(link_old).strip().lower() == link_fb.strip().lower():
                await update.message.reply_text(f"❌ Link Facebook '{link_fb}' đã tồn tại trong danh sách!")
                return
            if str(tk_old).strip().lower() == tai_khoan.strip().lower():
                await update.message.reply_text(f"❌ Tài khoản '{tai_khoan}' đã tồn tại trong danh sách!")
                return

    save_to_excel(link_fb, tai_khoan, phan_loai)
    loai_text = PHAN_LOAI_LABELS.get(phan_loai, "Không xác định")
    await update.message.reply_text(f"✅ Đã lưu: {tai_khoan} - {loai_text}")

# /xem
async def xem(update: Update, context: ContextTypes.DEFAULT_TYPE):
    if len(context.args) < 1:
        await update.message.reply_text(
            "❌ Vui lòng nhập từ khóa cần tìm.\n"
            "Ví dụ:\n"
            "/xem hiha123 → tìm tài khoản\n"
            "/xem 2 → xem nhóm tiềm năng"
        )
        return

    tu_khoa = " ".join(context.args).strip().lower()

    if not os.path.exists(FILE_NAME):
        await update.message.reply_text("❌ Chưa có dữ liệu nào trong ketqua.xlsx.")
        return

    wb = load_workbook(FILE_NAME)
    ws = wb.active

    # Nếu nhập số, coi như tìm theo phân loại
    try:
        so_loai = int(tu_khoa)
    except ValueError:
        so_loai = None

    ket_qua = []
    for row in ws.iter_rows(min_row=2, values_only=True):
        thoi_gian, link, tk, pl = row
        loai_text = PHAN_LOAI_LABELS.get(pl, "")

        if (
            (so_loai is not None and pl == so_loai)
            or tu_khoa in tk.lower()
            or tu_khoa in loai_text.lower()
        ):
            ket_qua.append(
                f"👤 {tk}\n🔗 {link}\n🏷 {loai_text}\n🕓 {thoi_gian}\n"
            )

    if not ket_qua:
        await update.message.reply_text(f"❌ Không tìm thấy kết quả nào chứa '{tu_khoa}'.")
    else:
        msg = f"🔍 Kết quả tìm kiếm cho '{tu_khoa}':\n\n" + "\n".join(ket_qua)
        await update.message.reply_text(msg)

# /xoa
async def xoa(update: Update, context: ContextTypes.DEFAULT_TYPE):
    if len(context.args) < 1:
        await update.message.reply_text("❌ Sai cú pháp!\nVí dụ: /xoa hiha123")
        return

    tk_xoa = context.args[0]
    if not os.path.exists(FILE_NAME):
        await update.message.reply_text("❌ Chưa có dữ liệu nào để xóa.")
        return

    wb = load_workbook(FILE_NAME)
    ws = wb.active
    rows = list(ws.iter_rows(min_row=2, values_only=True))
    rows_giu = [r for r in rows if r[2].strip().lower() != tk_xoa.strip().lower()]
    so_dong_xoa = len(rows) - len(rows_giu)

    if so_dong_xoa == 0:
        await update.message.reply_text(f"❌ Không tìm thấy '{tk_xoa}' trong danh sách.")
        return

    ws.delete_rows(2, ws.max_row)
    for row in rows_giu:
        ws.append(row)
    wb.save(FILE_NAME)
    await update.message.reply_text(f"🗑 Đã xóa toàn bộ dữ liệu của '{tk_xoa}' ({so_dong_xoa} dòng).")

# Main
def main():
    app = Application.builder().token(TOKEN).build()
    app.add_handler(CommandHandler("start", start))
    app.add_handler(CommandHandler("nhap", nhap))
    app.add_handler(CommandHandler("xem", xem))
    app.add_handler(CommandHandler("xoa", xoa))
    app.run_polling()

if __name__ == "__main__":
    main()
