using System.Collections.Generic;

namespace CuscOffice.Services
{
    public static class I18n
    {
        public static string Lang = "en";

        private static readonly Dictionary<string, string> En = new Dictionary<string, string>
        {
            { "file", "File" }, { "home", "Home" }, { "edit", "Edit" }, { "view", "View" },
            { "insert", "Insert" }, { "format", "Format" }, { "styles", "Styles" },
            { "table", "Table" }, { "tools", "Tools" }, { "window", "Window" }, { "help", "Help" },
            { "new", "New" }, { "open", "Open..." }, { "save", "Save" }, { "saveas", "Save As..." },
            { "exportpdf", "Export PDF..." }, { "print", "Print..." }, { "preview", "Print Preview" },
            { "exit", "Exit" }, { "paste", "Paste" }, { "cut", "Cut" }, { "copy", "Copy" },
            { "undo", "Undo" }, { "redo", "Redo" }, { "find", "Find & Replace" },
            { "wordcount", "Word Count" }, { "pic", "Picture" }, { "tbl", "Table" },
            { "portrait", "Portrait" }, { "landscape", "Landscape" }, { "ruler", "Ruler" },
            { "nav", "Navigation" }, { "hub_title", "CUSC OFFICE 2024 — Native Windows Suite" },
            { "hub_sub", "Pure WinForms Desktop Software (Zero WebView / Ultra-Low RAM)" }
        };

        private static readonly Dictionary<string, string> Vi = new Dictionary<string, string>
        {
            { "file", "Tệp" }, { "home", "Trang chủ" }, { "edit", "Chỉnh sửa" }, { "view", "Hiển thị" },
            { "insert", "Chèn" }, { "format", "Định dạng" }, { "styles", "Kiểu mẫu" },
            { "table", "Bảng" }, { "tools", "Công cụ" }, { "window", "Cửa sổ" }, { "help", "Trợ giúp" },
            { "new", "Tạo mới" }, { "open", "Mở tệp..." }, { "save", "Lưu" }, { "saveas", "Lưu thành..." },
            { "exportpdf", "Xuất PDF..." }, { "print", "In..." }, { "preview", "Xem trước khi in" },
            { "exit", "Thoát" }, { "paste", "Dán" }, { "cut", "Cắt" }, { "copy", "Sao chép" },
            { "undo", "Hoàn tác" }, { "redo", "Làm lại" }, { "find", "Tìm & Thay thế" },
            { "wordcount", "Đếm từ" }, { "pic", "Chèn ảnh" }, { "tbl", "Chèn bảng" },
            { "portrait", "Khổ Dọc" }, { "landscape", "Khổ Ngang" }, { "ruler", "Thước đo" },
            { "nav", "Điều hướng" }, { "hub_title", "CUSC OFFICE 2024 — Phần mềm Desktop Thuần" },
            { "hub_sub", "Ứng dụng WinForms thuần túy (Không WebView / Tiết kiệm tối đa RAM)" }
        };

        public static string T(string key)
        {
            var dict = Lang == "vi" ? Vi : En;
            return dict.ContainsKey(key) ? dict[key] : (En.ContainsKey(key) ? En[key] : key);
        }
    }
}
