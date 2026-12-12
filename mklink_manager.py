# -*- coding: utf-8 -*-
"""
Folder Relinker-mklink
A graphical Windows symbolic link management tool
"""

import sys
import tkinter as tk
from tkinter import ttk, filedialog, messagebox
import queue
import threading
import os
import subprocess
import json
import shutil
from datetime import datetime

class MKLinkManager:
    def __init__(self, root):
        self.root = root
        self.root.title("Folder Relinker-mklink")
        self.root.geometry("1000x600")
        self.root.resizable(True, True)

        # Language setting (default: English)
        self.lang = tk.StringVar(value="en")

        # Multilingual texts
        self.texts = {
            "zh": {
                "title": "Folder Relinker-mklink",
                "operation": "操作区域",
                "link_type": "链接类型",
                "from": "源文件夹",
                "from_browse": "浏览...",
                "to": "目标位置",
                "to_browse": "浏览...",
                "transfer": "转移",
                "type_desc": "链接类型说明",
                "desc_j": "/J - 本地文件夹，不支持网络路径，推荐",
                "desc_d": "/D - 本地文件夹，支持网络路径，可能存在权限和兼容性问题",
                "records": "操作记录",
                "col_type": "类型",
                "col_from": "源路径",
                "col_to": "目标路径",
                "col_name": "文件名",
                "add_record": "添加记录",
                "delete_record": "删除记录",
                "clear_records": "清空记录",
                "restore_selected": "恢复选中",
                "restore_all": "一键恢复",
                "select_from": "选择源文件夹",
                "select_to": "选择目标位置",
                "error_from": "请选择源文件夹",
                "error_to": "请选择目标位置",
                "error_from_exist": "源路径不存在",
                "error_to_exist": "目标位置已存在",
                "error_link": "创建链接失败，请确保以管理员身份运行程序。\n文件已恢复到原位置。",
                "success": "转移完成！\n已创建{}链接\n原位置: {}\n新位置: {}",
                "confirm_delete": "确定要删除选中的记录吗？",
                "confirm_clear": "确定要清空所有记录吗？",
                "confirm_restore": "确定要恢复所有链接吗？\n\n这将删除所有符号链接并将文件夹移回原位置。\n此操作不可撤销！",
                "confirm_restore_single": "确定要恢复此链接吗？\n\n源路径: {}\n目标路径: {}\n\n这将删除符号链接并将文件夹移回原位置。",
                "restore_success": "恢复成功！\n已恢复 {} 个链接",
                "restore_success_single": "恢复成功！\n已恢复链接\n源路径: {}\n目标路径: {}",
                "restore_failed": "恢复失败：\n{}",
                "restore_partial": "部分恢复成功\n成功: {}\n失败: {}",
                "warning_select": "请先选择要删除的记录",
                "warning_select_restore": "请先选择要恢复的记录",
                "error_source_not_link": "源路径不是符号链接或目录",
                "error_target_not_found": "目标路径不存在",
                "error_source_exists": "源路径已存在非链接文件，无法恢复",
                "dialog_title": "添加记录",
                "dialog_link_type": "链接类型:",
                "dialog_from": "源路径 (链接位置):",
                "dialog_to": "目标路径 (实际位置):",
                "dialog_confirm": "确认添加",
                "dialog_error": "请填写完整信息",
                "manual_link": "手动建链",
                "manual_title": "手动添加链接（目标已手工复制）",
                "manual_hint": "适用于已手工复制完成的场景：只做“改名 + 建链接”，不复制任何数据。",
                "manual_from": "源路径（将被替换为链接的文件夹）：",
                "manual_to": "目标路径（已复制好的文件夹，填完整路径）：",
                "manual_start": "开始建链",
                "manual_cancel": "取消",
                "manual_delete_tmp": "建链成功后删除源备份（可释放空间）",
                "manual_need_path": "源路径和目标路径都必须填写",
                "manual_src_missing": "源路径不存在：",
                "manual_src_notdir": "源路径不是文件夹：",
                "manual_src_islink": "源路径已经是链接，无需重复处理：",
                "manual_dst_missing": "目标路径不存在，请确认复制已完成：",
                "manual_dst_notdir": "目标路径不是文件夹：",
                "manual_same": "源路径和目标路径不能相同",
                "manual_nested": "两个路径不能相互包含",
                "manual_empty_dst": "目标文件夹是空的，已中止。请确认复制是否完成。",
                "manual_unc": "/J 不支持网络路径，请改用 /D",
                "manual_mismatch": "源与目标内容不一致，复制可能不完整：\n\n源：{} 个文件 / {} 字节\n目标：{} 个文件 / {} 字节\n\n继续可能存在数据丢失风险，是否仍要继续？",
                "manual_confirm": "即将执行：\n\n源：{}\n目标：{}\n类型：{}\n\n源文件夹会先改名为 _relink_tmp，再在原位置创建链接。\n确认继续？",
                "manual_counting": "正在比对源与目标的文件数量和大小，请稍候...",
                "manual_ok": "建链完成！\n\n链接：{}\n指向：{}",
                "manual_ok_keep": "建链完成！\n\n链接：{}\n指向：{}\n\n源备份保留在：\n{}",
                "manual_fail": "建链失败：\n{}",
                "manual_rename_fail": "源文件夹改名失败，目标位置未做任何改动：\n\n路径：{}\n原因：{}\n\n这通常说明该目录正被某个程序打开。请先关闭 Chrome（含后台进程）、暂停杀毒软件实时防护，或停止 Windows 搜索索引后再试。",
                "manual_temp_busy": "临时路径被占用，已中止：\n\n{}\n\n请检查是否有程序正在使用该目录。",
                "manual_verify_fail": "链接已创建但校验未通过，已自动回滚为原文件夹：\n\n{}",
            },
            "en": {
                "title": "Folder Relinker-mklink",
                "operation": "Operation",
                "link_type": "Link Type",
                "from": "From",
                "from_browse": "Browse...",
                "to": "To",
                "to_browse": "Browse...",
                "transfer": "Transfer",
                "type_desc": "Link Type Description",
                "desc_j": "/J - Local folders only, no network paths, recommended",
                "desc_d": "/D - Local folders, supports network paths, may have permission/compatibility issues",
                "records": "Operation Records",
                "col_type": "Type",
                "col_from": "From",
                "col_to": "To",
                "col_name": "Name",
                "add_record": "Add Record",
                "delete_record": "Delete Record",
                "clear_records": "Clear All",
                "restore_selected": "Restore Selected",
                "restore_all": "Restore All",
                "select_from": "Select Source Folder",
                "select_to": "Select Target Location",
                "error_from": "Please select source folder",
                "error_to": "Please select target location",
                "error_from_exist": "Source path does not exist",
                "error_to_exist": "Target already exists",
                "error_link": "Failed to create link. Please run as Administrator.\nFile restored to original location.",
                "success": "Transfer complete!\nCreated {} link\nOriginal: {}\nNew location: {}",
                "confirm_delete": "Delete selected record(s)?",
                "confirm_clear": "Clear all records?",
                "confirm_restore": "Are you sure you want to restore all links?\n\nThis will remove all symbolic links and move folders back to original locations.\nThis action cannot be undone!",
                "confirm_restore_single": "Restore this link?\n\nSource: {}\nTarget: {}\n\nThis will remove the symbolic link and move folder back to original location.",
                "restore_success": "Restore successful!\nRestored {} links",
                "restore_success_single": "Restore successful!\nSource: {}\nTarget: {}",
                "restore_failed": "Restore failed:\n{}",
                "restore_partial": "Partial restore\nSuccess: {}\nFailed: {}",
                "warning_select": "Please select record(s) to delete",
                "warning_select_restore": "Please select a record to restore",
                "error_source_not_link": "Source path is not a symbolic link or directory",
                "error_target_not_found": "Target path does not exist",
                "error_source_exists": "Source path already exists as non-link, cannot restore",
                "dialog_title": "Add Record",
                "dialog_link_type": "Link Type:",
                "dialog_from": "Source Path (Link Location):",
                "dialog_to": "Target Path (Actual Location):",
                "dialog_confirm": "Confirm",
                "dialog_error": "Please fill in all fields",
                "manual_link": "Manual Link",
                "manual_title": "Add Link Manually (target already copied)",
                "manual_hint": "For folders already copied by hand: renames the source and creates the link only, no copying.",
                "manual_from": "Source path (folder to be replaced by a link):",
                "manual_to": "Target path (already copied folder, full path):",
                "manual_start": "Create Link",
                "manual_cancel": "Cancel",
                "manual_delete_tmp": "Delete source backup after linking (frees space)",
                "manual_need_path": "Both source and target paths are required",
                "manual_src_missing": "Source path does not exist: ",
                "manual_src_notdir": "Source path is not a folder: ",
                "manual_src_islink": "Source is already a link, nothing to do: ",
                "manual_dst_missing": "Target path does not exist, confirm the copy finished: ",
                "manual_dst_notdir": "Target path is not a folder: ",
                "manual_same": "Source and target must be different",
                "manual_nested": "Paths must not contain each other",
                "manual_empty_dst": "Target folder is empty, aborted. Please confirm the copy.",
                "manual_unc": "/J does not support network paths, use /D instead",
                "manual_mismatch": "Source and target differ, the copy may be incomplete:\n\nSource: {} files / {} bytes\nTarget: {} files / {} bytes\n\nContinue anyway? Data loss risk.",
                "manual_confirm": "About to run:\n\nSource: {}\nTarget: {}\nType: {}\n\nThe source folder will be renamed to _relink_tmp, then a link is created in place.\nContinue?",
                "manual_counting": "Comparing source and target, please wait...",
                "manual_ok": "Link created!\n\nLink: {}\nPoints to: {}",
                "manual_ok_keep": "Link created!\n\nLink: {}\nPoints to: {}\n\nSource backup kept at:\n{}",
                "manual_fail": "Link creation failed:\n{}",
                "manual_rename_fail": "Failed to rename the source folder, nothing was changed:\n\nPath: {}\nReason: {}\n\nThis usually means the folder is open in another program. Close Chrome (including background processes), pause real-time protection, or stop Windows Search indexing, then retry.",
                "manual_temp_busy": "The temp path is in use, aborted:\n\n{}\n\nCheck whether another program is using that folder.",
                "manual_verify_fail": "The link was created but verification failed, source has been rolled back:\n\n{}",
            }
        }

        # Records file path
        # When packaged as EXE, use the directory of the executable
        if getattr(sys, 'frozen', False):
            base_dir = os.path.dirname(sys.executable)
        else:
            base_dir = os.path.dirname(os.path.abspath(__file__))
        self.records_file = os.path.join(base_dir, "records.json")
        self.records = []

        # Load records
        self.load_records()

        # Create UI
        self.create_widgets()

    def t(self, key):
        """Get text in current language"""
        return self.texts[self.lang.get()].get(key, key)

    def create_widgets(self):
        # Top language switch
        lang_frame = ttk.Frame(self.root)
        lang_frame.pack(fill=tk.X, padx=10, pady=5)

        ttk.Label(lang_frame, text="Language:").pack(side=tk.LEFT)
        ttk.Button(lang_frame, text="EN", width=6, command=lambda: self.switch_lang("en")).pack(side=tk.LEFT, padx=2)
        ttk.Button(lang_frame, text="中文", width=6, command=lambda: self.switch_lang("zh")).pack(side=tk.LEFT, padx=2)

        # Main frame
        main_frame = ttk.Frame(self.root, padding="10")
        main_frame.pack(fill=tk.BOTH, expand=True)

        # Configure grid weights for 1:3 ratio
        main_frame.columnconfigure(0, weight=1)  # Left side
        main_frame.columnconfigure(1, weight=3)  # Right side
        main_frame.rowconfigure(0, weight=1)

        # Left operation area
        self.left_frame = ttk.LabelFrame(main_frame, text=self.t("operation"), padding="10")
        self.left_frame.grid(row=0, column=0, sticky="nsew", padx=(0, 5))

        # Link type selection
        self.type_frame = ttk.LabelFrame(self.left_frame, text=self.t("link_type"), padding="10")
        self.type_frame.pack(fill=tk.X, pady=(0, 10))

        self.link_type = tk.StringVar(value="/J")

        self.rb_j = ttk.Radiobutton(self.type_frame, text="/J", variable=self.link_type, value="/J")
        self.rb_j.pack(anchor=tk.W)
        self.rb_d = ttk.Radiobutton(self.type_frame, text="/D", variable=self.link_type, value="/D")
        self.rb_d.pack(anchor=tk.W)

        # Source folder selection
        self.from_frame = ttk.LabelFrame(self.left_frame, text=self.t("from"), padding="10")
        self.from_frame.pack(fill=tk.X, pady=(0, 10))

        self.from_path = tk.StringVar()
        self.from_entry = ttk.Entry(self.from_frame, textvariable=self.from_path, width=40)
        self.from_entry.pack(side=tk.LEFT, fill=tk.X, expand=True, padx=(0, 5))
        self.from_btn = ttk.Button(self.from_frame, text=self.t("from_browse"), command=self.browse_from)
        self.from_btn.pack(side=tk.RIGHT)

        # Target location selection
        self.to_frame = ttk.LabelFrame(self.left_frame, text=self.t("to"), padding="10")
        self.to_frame.pack(fill=tk.X, pady=(0, 10))

        self.to_path = tk.StringVar()
        self.to_entry = ttk.Entry(self.to_frame, textvariable=self.to_path, width=40)
        self.to_entry.pack(side=tk.LEFT, fill=tk.X, expand=True, padx=(0, 5))
        self.to_btn = ttk.Button(self.to_frame, text=self.t("to_browse"), command=self.browse_to)
        self.to_btn.pack(side=tk.RIGHT)

        # Transfer button
        self.transfer_btn = ttk.Button(self.left_frame, text=self.t("transfer"), command=self.execute_transfer)
        self.transfer_btn.pack(fill=tk.X, pady=(10, 5))

        # Manual link button (target folder already copied by hand)
        self.manual_btn = ttk.Button(self.left_frame, text=self.t("manual_link"), command=self.manual_link_dialog)
        self.manual_btn.pack(fill=tk.X, pady=(0, 10))

        # Description area
        self.desc_frame = ttk.LabelFrame(self.left_frame, text=self.t("type_desc"), padding="10")
        self.desc_frame.pack(fill=tk.X, pady=(10, 0))

        self.desc_j_label = ttk.Label(self.desc_frame, text=self.t("desc_j"), wraplength=350)
        self.desc_j_label.pack(anchor=tk.W, pady=2)
        self.desc_d_label = ttk.Label(self.desc_frame, text=self.t("desc_d"), wraplength=350)
        self.desc_d_label.pack(anchor=tk.W, pady=2)

        # Log area
        self.log_frame = ttk.LabelFrame(self.left_frame, text="Log", padding="5")
        self.log_frame.pack(fill=tk.BOTH, expand=True, pady=(10, 0))

        self.log_text = tk.Text(self.log_frame, height=8, wrap=tk.WORD, state=tk.DISABLED,
                                font=("Consolas", 9))
        log_scroll = ttk.Scrollbar(self.log_frame, orient=tk.VERTICAL, command=self.log_text.yview)
        self.log_text.configure(yscrollcommand=log_scroll.set)

        self.log_text.pack(side=tk.LEFT, fill=tk.BOTH, expand=True)
        log_scroll.pack(side=tk.RIGHT, fill=tk.Y)

        # Right records area (wider, 1:3 ratio)
        self.right_frame = ttk.LabelFrame(main_frame, text=self.t("records"), padding="10")
        self.right_frame.grid(row=0, column=1, sticky="nsew", padx=(5, 0))

        # Create Treeview for table display with tree structure
        list_frame = ttk.Frame(self.right_frame)
        list_frame.pack(fill=tk.BOTH, expand=True)

        # Define columns: time+type header, path detail
        columns = ("label", "path")
        self.tree = ttk.Treeview(list_frame, columns=columns, show="headings", selectmode="extended")

        # Configure columns
        self.tree.heading("label", text=self.t("col_name") + " / " + self.t("col_type"))
        self.tree.heading("path", text=self.t("col_from") + " / " + self.t("col_to"))

        self.tree.column("label", width=180, minwidth=150, stretch=False)
        self.tree.column("path", width=500, minwidth=300, stretch=True)

        # Scrollbars
        y_scroll = ttk.Scrollbar(list_frame, orient=tk.VERTICAL, command=self.tree.yview)
        x_scroll = ttk.Scrollbar(list_frame, orient=tk.HORIZONTAL, command=self.tree.xview)
        self.tree.configure(yscrollcommand=y_scroll.set, xscrollcommand=x_scroll.set)

        # Grid layout for tree and scrollbars
        self.tree.grid(row=0, column=0, sticky="nsew")
        y_scroll.grid(row=0, column=1, sticky="ns")
        x_scroll.grid(row=1, column=0, sticky="ew")

        list_frame.columnconfigure(0, weight=1)
        list_frame.rowconfigure(0, weight=1)

        # Button area at bottom right
        btn_frame = ttk.Frame(self.right_frame)
        btn_frame.pack(fill=tk.X, pady=(10, 0))

        self.add_btn = ttk.Button(btn_frame, text=self.t("add_record"), command=self.add_record_dialog)
        self.add_btn.pack(side=tk.LEFT, padx=(0, 5))
        self.del_btn = ttk.Button(btn_frame, text=self.t("delete_record"), command=self.delete_record)
        self.del_btn.pack(side=tk.LEFT, padx=(0, 5))
        self.clear_btn = ttk.Button(btn_frame, text=self.t("clear_records"), command=self.clear_records)
        self.clear_btn.pack(side=tk.LEFT, padx=(0, 5))

        # Restore Selected button at bottom right
        self.restore_selected_btn = ttk.Button(btn_frame, text=self.t("restore_selected"), command=self.restore_selected)
        self.restore_selected_btn.pack(side=tk.RIGHT, padx=(0, 0))

        # Refresh records display
        self.refresh_records()

    def switch_lang(self, lang):
        """Switch language"""
        self.lang.set(lang)
        self.update_ui_text()

    def update_ui_text(self):
        """Update UI text"""
        self.root.title(self.t("title"))

        # Update left side
        self.left_frame.config(text=self.t("operation"))
        self.type_frame.config(text=self.t("link_type"))
        self.from_frame.config(text=self.t("from"))
        self.to_frame.config(text=self.t("to"))

        self.from_btn.config(text=self.t("from_browse"))
        self.to_btn.config(text=self.t("to_browse"))
        self.transfer_btn.config(text=self.t("transfer"))
        self.manual_btn.config(text=self.t("manual_link"))

        self.desc_frame.config(text=self.t("type_desc"))
        self.desc_j_label.config(text=self.t("desc_j"))
        self.desc_d_label.config(text=self.t("desc_d"))

        # Update right side
        self.right_frame.config(text=self.t("records"))

        # Update tree headings
        self.tree.heading("label", text=self.t("col_name") + " / " + self.t("col_type"))
        self.tree.heading("path", text=self.t("col_from") + " / " + self.t("col_to"))

        self.add_btn.config(text=self.t("add_record"))
        self.del_btn.config(text=self.t("delete_record"))
        self.clear_btn.config(text=self.t("clear_records"))
        self.restore_selected_btn.config(text=self.t("restore_selected"))

        # Refresh records to update language
        self.refresh_records()

    def log(self, msg):
        """Append a line to the log widget and auto-scroll"""
        self.log_text.configure(state=tk.NORMAL)
        self.log_text.insert(tk.END, msg + "\n")
        self.log_text.see(tk.END)
        self.log_text.configure(state=tk.DISABLED)
        self.root.update_idletasks()

    def clear_log(self):
        """Clear the log widget"""
        self.log_text.configure(state=tk.NORMAL)
        self.log_text.delete("1.0", tk.END)
        self.log_text.configure(state=tk.DISABLED)

    def browse_from(self):
        """Browse source folder"""
        path = filedialog.askdirectory(title=self.t("select_from"))
        if path:
            self.from_path.set(path)

    def browse_to(self):
        """Browse target location"""
        path = filedialog.askdirectory(title=self.t("select_to"))
        if path:
            self.to_path.set(path)


    def _copy_worker_inline(self, src, dst_full, log_queue):
        src = os.path.abspath(src)
        dst_full = os.path.abspath(dst_full)

        dst_parent = os.path.dirname(dst_full)
        if not os.path.exists(dst_parent):
            try:
                os.makedirs(dst_parent)
            except OSError as e:
                log_queue.put(("error", f"Cannot create destination directory: {e}"))
                return

        log_queue.put(("log", f"Scanning: {src}"))
        total_files = 0
        total_size = 0
        for root, dirs, files in os.walk(src, followlinks=False):
            for f in files:
                fp = os.path.join(root, f)
                if os.path.islink(fp):
                    continue  # symlink/junction 文件跳过
                total_files += 1
                try:
                    total_size += os.path.getsize(fp)
                except OSError:
                    pass

        log_queue.put(("log", f"Total: {total_files:,} files, {total_size:,} bytes ({total_size / 1024 / 1024:.1f} MB)"))
        log_queue.put(("log", "Copying files..."))

        errors = []
        copied_files = 0
        copied_size = 0
        last_progress = -1

        try:
            for root, dirs, files in os.walk(src, followlinks=False):
                rel_path = os.path.relpath(root, src)
                if rel_path == ".":
                    dst_dir = dst_full
                else:
                    dst_dir = os.path.join(dst_full, rel_path)

                if not os.path.exists(dst_dir):
                    try:
                        os.makedirs(dst_dir)
                    except OSError as e:
                        errors.append(f"Create dir failed: {rel_path}: {e}")
                        continue

                for f in files:
                    src_file = os.path.join(root, f)
                    dst_file = os.path.join(dst_dir, f)
                    try:
                        # 跳过 symlink/junction 文件，避免因链接损坏导致复制失败
                        if os.path.islink(src_file):
                            log_queue.put(("log", f"  Skip symlink: {os.path.join(rel_path, f)}"))
                            continue
                        shutil.copy2(src_file, dst_file)
                        copied_files += 1
                        try:
                            copied_size += os.path.getsize(dst_file)
                        except OSError:
                            pass
                    except Exception as e:
                        errors.append(f"{os.path.join(rel_path, f)}: {e}")

                    if total_files > 0:
                        progress = int(copied_files * 100 / total_files)
                        if progress >= last_progress + 5:
                            log_queue.put(("log", f"  Progress: {copied_files:,}/{total_files:,} files ({progress}%)"))
                            last_progress = progress

            log_queue.put(("log", f"Copy done: {copied_files:,}/{total_files:,} files, {copied_size:,} bytes ({copied_size / 1024 / 1024:.1f} MB)"))

            if errors:
                log_queue.put(("log", f"WARNING: {len(errors)} files failed to copy:"))
                for err in errors[:30]:
                    log_queue.put(("log", f"  FAIL: {err}"))
                if len(errors) > 30:
                    log_queue.put(("log", f"  ... and {len(errors) - 30} more errors"))
                log_queue.put(("result", (False, f"Copied {copied_files}/{total_files} files. {len(errors)} failed.")))
            else:
                log_queue.put(("result", (True, None)))

        except Exception as e:
            log_queue.put(("log", f"Copy exception: {e}"))
            log_queue.put(("result", (False, str(e))))

    def _count_files_and_size_inline(self, path):
        file_count = 0
        total_size = 0
        try:
            for root, dirs, files in os.walk(path, followlinks=False):
                for f in files:
                    fp = os.path.join(root, f)
                    if os.path.islink(fp):
                        continue  # symlink/junction 不计入，与复制行为一致
                    file_count += 1
                    try:
                        total_size += os.path.getsize(fp)
                    except OSError:
                        pass
        except Exception:
            pass
        return file_count, total_size

    def _poll_transfer_queue(self, log_queue, transfer_thread, from_path, to_full, link_type):
        try:
            while True:
                msg = log_queue.get_nowait()
                msg_type, data = msg

                if msg_type == "log":
                    self.log(data)
                elif msg_type == "copy_failed":
                    self.log(f"Copy FAILED: {data}")
                    messagebox.showerror("Error", f"Copy failed:\n{data}")
                    self._finish_transfer()
                    return
                elif msg_type == "verify_failed":
                    msg = "Copy verification failed!\n" + data + "\n\nTransfer aborted - source has NOT been deleted."
                    messagebox.showerror("Verification Failed", msg)
                    self._finish_transfer()
                    return
                elif msg_type == "done":
                    record = {
                        "type": link_type,
                        "from": from_path,
                        "to": to_full,
                        "time": datetime.now().strftime("%Y-%m-%d %H:%M:%S")
                    }
                    self.records.append(record)
                    self.save_records()
                    self.refresh_records()
                    messagebox.showinfo("Success", self.t("success").format(link_type, from_path, to_full))
                    self.from_path.set("")
                    self.to_path.set("")
                    self._finish_transfer()
                    return
                elif msg_type == "link_failed":
                    messagebox.showerror("Error",
                        self.t("error_link") + f"\n{data}" +
                        f"\n\nSource folder has been deleted. The copied data is at:\n{to_full}" +
                        f"\nYou may need to manually create the link or move the data back.")
                    self._finish_transfer()
                    return
        except queue.Empty:
            pass

        if transfer_thread.is_alive():
            self.root.after(100, self._poll_transfer_queue, log_queue, transfer_thread, from_path, to_full, link_type)
        else:
            self._finish_transfer()

    def _finish_transfer(self):
        self.transfer_btn.config(state="normal")
        self.root.config(cursor="")

    def copy_folder_with_dialog(self, src, dst_full):
        pass

    def verify_copy(self, src, dst):
        src_info = self._count_files_and_size(src)
        dst_info = self._count_files_and_size(dst)

        if src_info == dst_info:
            return True, f"Verified: {src_info[0]} files, {src_info[1]:,} bytes"

        details = f"Mismatch! Source: {src_info[0]} files / {src_info[1]:,} bytes, Target: {dst_info[0]} files / {dst_info[1]:,} bytes"
        return False, details

    def _count_files_and_size(self, path):
        file_count = 0
        total_size = 0
        try:
            for root, dirs, files in os.walk(path, followlinks=False):
                file_count += len(files)
                for f in files:
                    try:
                        total_size += os.path.getsize(os.path.join(root, f))
                    except OSError:
                        pass
        except Exception:
            pass
        return file_count, total_size

    def execute_transfer(self):
        from_path = self.from_path.get()
        to_path = self.to_path.get()
        link_type = self.link_type.get()

        if not from_path:
            messagebox.showerror("Error", self.t("error_from"))
            return

        if not to_path:
            messagebox.showerror("Error", self.t("error_to"))
            return

        if not os.path.exists(from_path):
            messagebox.showerror("Error", self.t("error_from_exist"))
            return

        from_name = os.path.basename(from_path)
        to_full = os.path.join(to_path, from_name)

        if os.path.exists(to_full):
            messagebox.showerror("Error", self.t("error_to_exist") + f"\n{to_full}")
            return

        self.transfer_btn.config(state="disabled")
        self.root.config(cursor="watch")
        self.clear_log()
        self.log(f"{'='*60}")
        self.log(f"Transfer started: {datetime.now().strftime('%Y-%m-%d %H:%M:%S')}")
        self.log(f"Source:  {from_path}")
        self.log(f"Target:  {to_full}")
        self.log(f"Link type: {link_type}")
        self.log(f"{'='*60}")
        self.root.update()

        log_queue = queue.Queue()
        transfer_thread = threading.Thread(
            target=self._transfer_worker,
            args=(from_path, to_full, link_type, log_queue),
            daemon=True
        )
        transfer_thread.start()
        self.root.after(100, self._poll_transfer_queue, log_queue, transfer_thread, from_path, to_full, link_type)

    def _transfer_worker(self, from_path, to_full, link_type, log_queue):
        from_path = os.path.abspath(from_path)
        to_full = os.path.abspath(to_full)

        # Step 1: Copy
        log_queue.put(("log", "--- Step 1: Copy ---"))
        self._copy_worker_inline(from_path, to_full, log_queue)

        # Drain queue to get the copy result
        copy_ok = False
        copy_error = None
        pending = []
        while True:
            try:
                msg = log_queue.get_nowait()
                if msg[0] == "result":
                    copy_ok, copy_error = msg[1]
                elif msg[0] == "log":
                    pending.append(msg)
                elif msg[0] == "error":
                    copy_ok = False
                    copy_error = msg[1]
            except queue.Empty:
                break

        # Re-queue pending log messages
        for p in pending:
            log_queue.put(p)

        if not copy_ok:
            self._cleanup_target(to_full, log_queue)
            log_queue.put(("copy_failed", copy_error))
            return

        # Step 2: Rename source, then create mklink
        log_queue.put(("log", "--- Step 2: Create mklink ---"))
        from_name = os.path.basename(from_path)
        from_parent = os.path.dirname(from_path)
        temp_path = os.path.join(from_parent, from_name + "_relink_tmp")

        # Rename source folder to temporary name
        try:
            os.rename(from_path, temp_path)
            log_queue.put(("log", f"Source renamed to: {temp_path}"))
        except Exception as e:
            log_queue.put(("log", f"Rename source FAILED: {e}"))
            self._cleanup_target(to_full, log_queue)
            log_queue.put(("copy_failed", f"Failed to rename source folder: {e}"))
            return

        # Create mklink at original source position
        if link_type == "/D":
            cmd = f'mklink /D "{from_path}" "{to_full}"'
        else:
            cmd = f'mklink /J "{from_path}" "{to_full}"'

        result = subprocess.run(cmd, capture_output=True, text=True, shell=True)

        if result.returncode != 0:
            log_queue.put(("log", f"Link creation FAILED: {result.stderr}"))
            # Restore source folder from temp
            try:
                os.rename(temp_path, from_path)
                log_queue.put(("log", "Source restored from temp"))
            except:
                log_queue.put(("log", "CRITICAL: Failed to restore source from temp!"))
            self._cleanup_target(to_full, log_queue)
            log_queue.put(("link_failed", result.stderr))
            return

        log_queue.put(("log", f"Link created: {from_path} -> {to_full}"))

        # Step 3: Verify (via the newly created link)
        log_queue.put(("log", "--- Step 3: Verify ---"))
        src_info = self._count_files_and_size_inline(from_path)
        dst_info = self._count_files_and_size_inline(to_full)

        if src_info == dst_info:
            log_queue.put(("log", f"Verification PASSED: {src_info[0]} files, {src_info[1]:,} bytes"))
        else:
            details = f"Mismatch! Source: {src_info[0]} files / {src_info[1]:,} bytes, Target: {dst_info[0]} files / {dst_info[1]:,} bytes"
            log_queue.put(("log", f"Verification FAILED: {details}"))
            # Remove the mklink
            try:
                subprocess.run(f'rmdir "{from_path}"', shell=True, capture_output=True, text=True,
                               creationflags=subprocess.CREATE_NO_WINDOW)
                log_queue.put(("log", "Removed failed link"))
            except:
                log_queue.put(("log", "Failed to remove link"))
            # Restore source from temp
            try:
                os.rename(temp_path, from_path)
                log_queue.put(("log", "Source restored from temp"))
            except:
                log_queue.put(("log", "CRITICAL: Failed to restore source from temp!"))
            self._cleanup_target(to_full, log_queue)
            log_queue.put(("verify_failed", details))
            return

        # Step 4: Delete original source (now at temp location)
        log_queue.put(("log", "--- Step 4: Delete original source ---"))
        try:
            subprocess.run(f'rmdir /S /Q "{temp_path}"', shell=True, capture_output=True, text=True,
                           creationflags=subprocess.CREATE_NO_WINDOW)
            log_queue.put(("log", "Original source deleted"))
        except:
            log_queue.put(("log", "Delete source failed (non-fatal)"))

        log_queue.put(("done", None))

    def _cleanup_target(self, target_path, log_queue):
        """清理已复制但无效的目标文件夹"""
        if os.path.exists(target_path):
            log_queue.put(("log", "Cleaning up incomplete target..."))
            try:
                # 第一次尝试：rmdir /S /Q
                subprocess.run(f'rmdir /S /Q "{target_path}"', shell=True, capture_output=True, text=True,
                               creationflags=subprocess.CREATE_NO_WINDOW)
                # 检查是否还残留
                if os.path.exists(target_path):
                    # 可能部分文件被锁定，重试一次
                    import time
                    time.sleep(0.5)
                    subprocess.run(f'rmdir /S /Q "{target_path}"', shell=True, capture_output=True, text=True,
                                   creationflags=subprocess.CREATE_NO_WINDOW)

                if os.path.exists(target_path):
                    log_queue.put(("log", "WARNING: Target not fully cleaned, some files may be locked"))
                else:
                    log_queue.put(("log", "Target cleaned up"))
            except Exception as e:
                log_queue.put(("log", f"Cleanup warning: {e}"))

    def get_link_target(self, path):
        """Get the target of a symbolic link or junction"""
        try:
            # Use os.readlink for symbolic links
            if os.path.islink(path):
                return os.readlink(path)
            # For junctions, use fsutil command
            result = subprocess.run(['fsutil', 'reparsepoint', 'query', path],
                                   capture_output=True, text=True, creationflags=subprocess.CREATE_NO_WINDOW)
            if result.returncode == 0:
                # Parse the output to find the target path
                for line in result.stdout.split('\n'):
                    if 'Print Name:' in line:
                        # Extract the path from "Print Name: X:\path"
                        target = line.split(':', 1)[1].strip()
                        if target:
                            return target
            return None
        except:
            return None

    # ------------------------------------------------------------------
    # Manual link mode
    # The target folder has already been copied by hand, so only the
    # rename + mklink steps are executed (no copy, no delete of target).
    # ------------------------------------------------------------------

    def _is_reparse(self, path):
        """True if path is a junction or symlink (reparse point)"""
        try:
            st = os.stat(path, follow_symlinks=False)
            attrs = getattr(st, "st_file_attributes", 0)
            return bool(attrs & 0x400)
        except OSError:
            try:
                return os.path.islink(path)
            except OSError:
                return False

    def _remove_dir_quiet(self, path):
        """Best-effort recursive directory removal"""
        try:
            subprocess.run(["cmd", "/c", "rmdir", "/S", "/Q", path],
                           capture_output=True, text=True, errors="replace",
                           creationflags=subprocess.CREATE_NO_WINDOW)
        except Exception:
            pass
        if os.path.exists(path):
            try:
                shutil.rmtree(path, ignore_errors=True)
            except Exception:
                pass

    def _pick_dir_into(self, var):
        """Browse for a folder and store it into the given StringVar"""
        path = filedialog.askdirectory(parent=self.root)
        if path:
            var.set(os.path.normpath(path))

    def _precheck_manual(self, src, dst, link_type):
        """Validate source / target before touching anything"""
        if not src or not dst:
            messagebox.showerror("Error", self.t("manual_need_path"))
            return False
        if not os.path.exists(src):
            messagebox.showerror("Error", self.t("manual_src_missing") + src)
            return False
        if not os.path.isdir(src):
            messagebox.showerror("Error", self.t("manual_src_notdir") + src)
            return False
        if self._is_reparse(src):
            messagebox.showerror("Error", self.t("manual_src_islink") + src)
            return False
        if not os.path.exists(dst):
            messagebox.showerror("Error", self.t("manual_dst_missing") + dst)
            return False
        if not os.path.isdir(dst):
            messagebox.showerror("Error", self.t("manual_dst_notdir") + dst)
            return False

        src_a = os.path.abspath(src)
        dst_a = os.path.abspath(dst)
        n_src = os.path.normcase(src_a).rstrip("\\")
        n_dst = os.path.normcase(dst_a).rstrip("\\")

        if n_src == n_dst:
            messagebox.showerror("Error", self.t("manual_same"))
            return False
        if n_dst.startswith(n_src + "\\") or n_src.startswith(n_dst + "\\"):
            messagebox.showerror("Error", self.t("manual_nested"))
            return False
        if link_type == "/J" and dst_a.startswith("\\\\"):
            messagebox.showerror("Error", self.t("manual_unc"))
            return False
        return True

    def manual_link_dialog(self):
        """Dialog: create a link for a folder that is already copied"""
        dialog = tk.Toplevel(self.root)
        dialog.title(self.t("manual_title"))
        dialog.transient(self.root)
        dialog.grab_set()

        ttk.Label(dialog, text=self.t("manual_hint"), wraplength=640).pack(
            anchor=tk.W, padx=20, pady=(15, 10))

        ttk.Label(dialog, text=self.t("dialog_link_type")).pack(anchor=tk.W, padx=20)
        type_var = tk.StringVar(value="/J")
        tf = ttk.Frame(dialog)
        tf.pack(fill=tk.X, padx=20, pady=(2, 10))
        ttk.Radiobutton(tf, text="/J", variable=type_var, value="/J").pack(side=tk.LEFT)
        ttk.Radiobutton(tf, text="/D", variable=type_var, value="/D").pack(side=tk.LEFT, padx=(15, 0))

        ttk.Label(dialog, text=self.t("manual_from")).pack(anchor=tk.W, padx=20)
        from_var = tk.StringVar()
        fr = ttk.Frame(dialog)
        fr.pack(fill=tk.X, padx=20, pady=(2, 10))
        ttk.Entry(fr, textvariable=from_var, width=64).pack(side=tk.LEFT, fill=tk.X, expand=True)
        ttk.Button(fr, text=self.t("from_browse"), width=8,
                   command=lambda: self._pick_dir_into(from_var)).pack(side=tk.LEFT, padx=(5, 0))

        ttk.Label(dialog, text=self.t("manual_to")).pack(anchor=tk.W, padx=20)
        to_var = tk.StringVar()
        tr = ttk.Frame(dialog)
        tr.pack(fill=tk.X, padx=20, pady=(2, 10))
        ttk.Entry(tr, textvariable=to_var, width=64).pack(side=tk.LEFT, fill=tk.X, expand=True)
        ttk.Button(tr, text=self.t("to_browse"), width=8,
                   command=lambda: self._pick_dir_into(to_var)).pack(side=tk.LEFT, padx=(5, 0))

        del_var = tk.BooleanVar(value=True)
        ttk.Checkbutton(dialog, text=self.t("manual_delete_tmp"), variable=del_var).pack(
            anchor=tk.W, padx=20, pady=(4, 12))

        bf = ttk.Frame(dialog)
        bf.pack(pady=(0, 15))

        def start():
            src = from_var.get().strip().strip('"')
            dst = to_var.get().strip().strip('"')
            if not self._precheck_manual(src, dst, type_var.get()):
                return

            # Compare before doing anything: an incomplete copy must not replace the source
            self.root.config(cursor="watch")
            self.root.update_idletasks()
            src_info = self._count_files_and_size_inline(src)
            dst_info = self._count_files_and_size_inline(dst)
            self.root.config(cursor="")

            if dst_info[0] == 0:
                messagebox.showerror("Error", self.t("manual_empty_dst"))
                return

            if src_info != dst_info:
                msg = self.t("manual_mismatch").format(
                    src_info[0], f"{src_info[1]:,}", dst_info[0], f"{dst_info[1]:,}")
                if not messagebox.askyesno("Warning", msg, icon="warning", default="no"):
                    return

            if not messagebox.askyesno("Confirm",
                                       self.t("manual_confirm").format(src, dst, type_var.get())):
                return

            dialog.destroy()
            self._start_manual_link(src, dst, type_var.get(), del_var.get())

        ttk.Button(bf, text=self.t("manual_start"), command=start).pack(side=tk.LEFT, padx=8)
        ttk.Button(bf, text=self.t("manual_cancel"), command=dialog.destroy).pack(side=tk.LEFT, padx=8)

        dialog.update_idletasks()
        dialog.geometry(f"+{self.root.winfo_x() + 60}+{self.root.winfo_y() + 60}")

    def _start_manual_link(self, src, dst, link_type, delete_tmp):
        """Kick off the manual link job in a worker thread"""
        self._ml_ctx = (src, dst, link_type)
        self.manual_btn.config(state="disabled")
        self.transfer_btn.config(state="disabled")
        self.root.config(cursor="watch")

        self.log("=" * 60)
        self.log(f"Manual link started: {datetime.now().strftime('%Y-%m-%d %H:%M:%S')}")
        self.log(f"Source: {src}")
        self.log(f"Target: {dst}")
        self.log(f"Type:   {link_type}")
        self.log("=" * 60)

        t = threading.Thread(target=self._manual_link_worker,
                             args=(src, dst, link_type, delete_tmp), daemon=True)
        t.start()

    def _manual_link_worker(self, src, dst, link_type, delete_tmp):
        def ui(msg):
            self.root.after(0, self.log, msg)

        src = os.path.abspath(src)
        dst = os.path.abspath(dst)
        temp = os.path.join(os.path.dirname(src), os.path.basename(src) + "_relink_tmp")

        ui("--- Step 1: Rename source ---")
        if os.path.exists(temp):
            ui(f"Temp path exists, cleaning: {temp}")
            self._remove_dir_quiet(temp)
        if os.path.exists(temp):
            ui("Cannot free the temp path, aborted")
            self.root.after(0, self._manual_link_end, False,
                            self.t("manual_temp_busy").format(temp), None)
            return

        try:
            os.rename(src, temp)
            ui(f"Source renamed to: {temp}")
        except Exception as e:
            ui(f"Rename FAILED: {e}")
            detail = getattr(e, "strerror", None) or str(e)
            self.root.after(0, self._manual_link_end, False,
                            self.t("manual_rename_fail").format(src, detail), None)
            return

        ui("--- Step 2: Create link ---")
        try:
            r = subprocess.run(["cmd", "/c", "mklink", link_type, src, dst],
                               capture_output=True, text=True, errors="replace",
                               creationflags=subprocess.CREATE_NO_WINDOW)
            out = ((r.stdout or "") + (r.stderr or "")).strip()
            code = r.returncode
        except Exception as e:
            out, code = str(e), 1

        if code != 0:
            ui(f"Link creation FAILED: {out}")
            try:
                os.rename(temp, src)
                ui("Source restored")
            except Exception as e2:
                ui(f"CRITICAL: restore failed: {e2}")
            self.root.after(0, self._manual_link_end, False, out, None)
            return

        ui(f"Link created: {src} -> {dst}")

        ui("--- Step 3: Verify ---")
        if not (self._is_reparse(src) and os.path.exists(src)):
            ui("Verification FAILED: link is not usable")
            self._remove_dir_quiet(src)
            try:
                os.rename(temp, src)
                ui("Source restored")
            except Exception as e2:
                ui(f"CRITICAL: restore failed: {e2}")
            self.root.after(0, self._manual_link_end, False,
                            self.t("manual_verify_fail").format(src), None)
            return
        ui("Verification PASSED")

        kept = None
        if delete_tmp:
            ui("--- Step 4: Delete source backup ---")
            self._remove_dir_quiet(temp)
            if os.path.exists(temp):
                kept = temp
                ui(f"Backup not fully removed, kept at: {temp}")
            else:
                ui("Source backup deleted")
        else:
            kept = temp
            ui(f"Source backup kept at: {temp}")

        self.root.after(0, self._manual_link_end, True, None, kept)

    def _manual_link_end(self, ok, err, kept):
        """Finalize the manual link job on the UI thread"""
        try:
            src, dst, link_type = self._ml_ctx
        except Exception:
            src, dst, link_type = "", "", "/J"

        self.manual_btn.config(state="normal")
        self.transfer_btn.config(state="normal")
        self.root.config(cursor="")

        if ok:
            record = {
                "type": link_type,
                "from": src,
                "to": dst,
                "time": datetime.now().strftime("%Y-%m-%d %H:%M:%S")
            }
            self.records.append(record)
            self.save_records()
            self.refresh_records()
            if kept:
                messagebox.showinfo("Success", self.t("manual_ok_keep").format(src, dst, kept))
            else:
                messagebox.showinfo("Success", self.t("manual_ok").format(src, dst))
        else:
            messagebox.showerror("Error", self.t("manual_fail").format(err))

    def add_record_dialog(self):
        """Add record dialog"""
        dialog = tk.Toplevel(self.root)
        dialog.title(self.t("dialog_title"))
        dialog.resizable(True, False)
        dialog.transient(self.root)
        dialog.grab_set()

        # Link type
        ttk.Label(dialog, text=self.t("dialog_link_type")).pack(anchor=tk.W, padx=20, pady=(20, 5))
        type_var = tk.StringVar(value="/J")
        type_frame = ttk.Frame(dialog)
        type_frame.pack(fill=tk.X, padx=20)
        ttk.Radiobutton(type_frame, text="/J", variable=type_var, value="/J").pack(side=tk.LEFT)
        ttk.Radiobutton(type_frame, text="/D", variable=type_var, value="/D").pack(side=tk.LEFT)

        # Source path (manual input only, no browse button)
        ttk.Label(dialog, text=self.t("dialog_from")).pack(anchor=tk.W, padx=20, pady=(10, 5))
        from_var = tk.StringVar()
        from_entry = ttk.Entry(dialog, textvariable=from_var, width=70)
        from_entry.pack(fill=tk.X, padx=20)

        # Target path (manual input only, no browse button)
        ttk.Label(dialog, text=self.t("dialog_to")).pack(anchor=tk.W, padx=20, pady=(10, 5))
        to_var = tk.StringVar()
        to_entry = ttk.Entry(dialog, textvariable=to_var, width=70)
        to_entry.pack(fill=tk.X, padx=20)

        # Button frame for Confirm and Cancel
        btn_frame = ttk.Frame(dialog)
        btn_frame.pack(pady=20)

        def confirm():
            if not from_var.get() or not to_var.get():
                messagebox.showerror("Error", self.t("dialog_error"))
                return

            record = {
                "type": type_var.get(),
                "from": from_var.get(),
                "to": to_var.get(),
                "time": datetime.now().strftime("%Y-%m-%d %H:%M:%S")
            }
            self.records.append(record)
            self.save_records()
            self.refresh_records()
            dialog.destroy()

        # Confirm button
        ttk.Button(btn_frame, text=self.t("dialog_confirm"), command=confirm).pack(side=tk.LEFT, padx=10)
        # Cancel button
        cancel_text = "Cancel" if self.lang.get() == "en" else "取消"
        ttk.Button(btn_frame, text=cancel_text, command=dialog.destroy).pack(side=tk.LEFT, padx=10)

        # Auto-size dialog after all widgets are packed
        dialog.update_idletasks()
        dialog.geometry(f"{dialog.winfo_reqwidth() + 40}x{dialog.winfo_reqheight() + 20}")

        # Center dialog relative to parent
        dialog.update_idletasks()
        pw = self.root.winfo_x() + self.root.winfo_width() // 2
        ph = self.root.winfo_y() + self.root.winfo_height() // 2
        dw = dialog.winfo_width()
        dh = dialog.winfo_height()
        dialog.geometry(f"+{pw - dw // 2}+{ph - dh // 2}")

    def delete_record(self):
        """Delete selected record"""
        selected = self.tree.selection()
        if not selected:
            messagebox.showwarning("Warning", self.t("warning_select"))
            return

        if messagebox.askyesno("Confirm", self.t("confirm_delete")):
            # Collect record indices to delete (from item tags)
            indices_to_delete = set()
            for item in selected:
                tags = self.tree.item(item, "tags")
                for tag in tags:
                    if tag.startswith("rec_"):
                        indices_to_delete.add(int(tag[4:]))
            # Delete in reverse order
            for idx in sorted(indices_to_delete, reverse=True):
                if idx < len(self.records):
                    self.records.pop(idx)
            self.save_records()
            self.refresh_records()

    def clear_records(self):
        """Clear all records"""
        if messagebox.askyesno("Confirm", self.t("confirm_clear")):
            self.records.clear()
            self.save_records()
            self.refresh_records()

    def restore_single_record(self, record):
        """Restore a single record - returns (success, error_message)"""
        from_path = record.get("from", "")
        to_path = record.get("to", "")

        # Check if target exists
        if not os.path.exists(to_path):
            # Target doesn't exist, check source status
            from_is_link = os.path.islink(from_path)
            from_is_dir = os.path.isdir(from_path) and not from_is_link
            from_exists = os.path.exists(from_path)

            # If source also doesn't exist, the record is stale - mark as success to remove it
            if not from_exists:
                return True, None # Record is stale, just remove it

            # Source exists but target doesn't - can't restore
            return False, self.t("error_target_not_found") + f"\n{to_path}"

        # Check source status
        from_is_link = os.path.islink(from_path)
        from_is_dir = os.path.isdir(from_path) and not from_is_link
        from_exists = os.path.exists(from_path)

        # If source exists but is not a link/junction, we can't restore
        if from_exists and not from_is_link and not from_is_dir:
            # It's a file, not a directory/link
            return False, self.t("error_source_exists") + f"\n{from_path}"

        try:
            # Remove the symbolic link/junction at source if it exists
            if from_is_link:
                # For symbolic links, os.rmdir works
                os.rmdir(from_path)
            elif from_is_dir:
                # For junctions, need to use rmdir command
                subprocess.run(f'rmdir "{from_path}"', shell=True, check=True)
            # If source doesn't exist, that's fine - we'll just move the target

            # Move target folder back to source location
            shutil.move(to_path, from_path)
            return True, None

        except Exception as e:
            return False, str(e)

    def restore_selected(self):
        """Restore selected record(s)"""
        selected = self.tree.selection()
        if not selected:
            messagebox.showwarning("Warning", self.t("warning_select_restore"))
            return
        
        # Get unique record indices from selection
        indices_to_restore = set()
        for item in selected:
            tags = self.tree.item(item, "tags")
            for tag in tags:
                if tag.startswith("rec_"):
                    indices_to_restore.add(int(tag[4:]))
        
        if not indices_to_restore:
            messagebox.showwarning("Warning", self.t("warning_select_restore"))
            return
        
        # If only one record selected, show detailed confirmation
        if len(indices_to_restore) == 1:
            idx = list(indices_to_restore)[0]
            if idx >= len(self.records):
                return
            record = self.records[idx]
            from_path = record.get("from", "")
            to_path = record.get("to", "")

            if not messagebox.askyesno("Confirm", self.t("confirm_restore_single").format(from_path, to_path)):
                return

            # Restore single record
            success, error = self.restore_single_record(record)

            if success:
                self.records.pop(idx)
                self.save_records()
                self.refresh_records()
                messagebox.showinfo("Success", self.t("restore_success_single").format(from_path, to_path))
            else:
                messagebox.showerror("Error", self.t("restore_failed").format(error))
        else:
            # Multiple records selected - confirm and restore all
            if not messagebox.askyesno("Confirm", self.t("confirm_restore")):
                return
            
            success_count = 0
            failed_count = 0
            errors = []
            
            # Sort indices in reverse to remove from list safely
            for idx in sorted(indices_to_restore, reverse=True):
                if idx < len(self.records):
                    record = self.records[idx]
                    success, error = self.restore_single_record(record)
                    
                    if success:
                        self.records.pop(idx)
                        success_count += 1
                    else:
                        failed_count += 1
                        errors.append(f"{record.get('from', '')}: {error}")
            
            self.save_records()
            self.refresh_records()
            
            if failed_count == 0:
                messagebox.showinfo("Success", self.t("restore_success").format(success_count))
            elif success_count == 0:
                messagebox.showerror("Error", self.t("restore_failed").format("\n".join(errors[:5])))
            else:
                messagebox.showinfo("Partial", self.t("restore_partial").format(success_count, failed_count))

    def restore_all(self):
        """Restore all links - remove symbolic links and move folders back"""
        if not self.records:
            messagebox.showinfo("Info", "No records to restore")
            return

        if not messagebox.askyesno("Confirm", self.t("confirm_restore")):
            return

        success_count = 0
        failed_count = 0
        errors = []

        for i in range(len(self.records) - 1, -1, -1):  # Iterate in reverse
            record = self.records[i]
            
            success, error = self.restore_single_record(record)
            
            if success:
                self.records.pop(i)
                success_count += 1
            else:
                failed_count += 1
                errors.append(f"{record.get('from', '')}: {error}")

        # Save updated records
        self.save_records()
        self.refresh_records()

        # Show result
        if failed_count == 0:
            messagebox.showinfo("Success", self.t("restore_success").format(success_count))
        elif success_count == 0:
            messagebox.showerror("Error", self.t("restore_failed").format("\n".join(errors[:5])))
        else:
            messagebox.showinfo("Partial", self.t("restore_partial").format(success_count, failed_count))

    def refresh_records(self):
        """Refresh records display"""
        # Clear existing items
        for item in self.tree.get_children():
            self.tree.delete(item)

        # Add records to tree: each record = 2 rows (source row + target row)
        for i, record in enumerate(self.records):
            link_type = record.get("type", "")
            from_path = record.get("from", "")
            to_path = record.get("to", "")
            rec_time = record.get("time", "")
            tag = f"rec_{i}"
            even_odd = "even" if i % 2 == 0 else "odd"

            # Row 1: name+type | source path
            # Get folder name from source path
            folder_name = os.path.basename(from_path) if from_path else ""
            self.tree.insert("", tk.END, values=(
                f"{folder_name} [{link_type}]",
                f"[F] {from_path}"
            ), tags=(tag, even_odd, "from_row"))

            # Row 2: empty | target path
            self.tree.insert("", tk.END, values=(
                "",
                f"[T] {to_path}"
            ), tags=(tag, even_odd, "to_row"))

        # Style alternating record groups
        self.tree.tag_configure("even", background="#f0f4ff")
        self.tree.tag_configure("odd", background="#ffffff")

    def load_records(self):
        """Load records"""
        try:
            if os.path.exists(self.records_file):
                with open(self.records_file, "r", encoding="utf-8") as f:
                    self.records = json.load(f)
        except Exception as e:
            print(f"Failed to load records: {e}")
            self.records = []

    def save_records(self):
        """Save records"""
        try:
            with open(self.records_file, "w", encoding="utf-8") as f:
                json.dump(self.records, f, ensure_ascii=False, indent=2)
        except Exception as e:
            print(f"Failed to save records: {e}")


def main():
    root = tk.Tk()
    app = MKLinkManager(root)
    root.mainloop()


if __name__ == "__main__":
    main()
