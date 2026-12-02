// ============================================================================
// BatchTitleBlockPanel.dcl - Windows 11 / AutoCAD 2020 图框批量编辑与打印面板
// 编码要求: ANSI / GBK (CP936, 无 BOM), CRLF
// ============================================================================

tb_panel : dialog {
  label = "图框属性批量修改面板 (Win11 / AutoCAD 2020)";
  : boxed_column {
    label = "属性标记对应关系";
    : row {
      : popup_list {
        key = "pop_no";
        label = "图号:";
        edit_width = 16;
      }
      : spacer { width = 1; }
      : popup_list {
        key = "pop_name";
        label = "图名:";
        edit_width = 16;
      }
      : spacer { width = 1; }
      : popup_list {
        key = "pop_proj";
        label = "工程名:";
        edit_width = 16;
      }
    }
    : row {
      : popup_list {
        key = "pop_size";
        label = "图纸规格:";
        edit_width = 16;
      }
      : spacer { width = 1; }
      : popup_list {
        key = "pop_date";
        label = "日期:";
        edit_width = 16;
      }
      : spacer { width = 26; }
    }
  }
  : boxed_column {
    key = "grp_list";
    label = "图框列表 (* 已修改 | 序号 | 图号 | 规格 | 日期 | 图名 | 工程名)";
    : row {
      : list_box {
        key = "blk_list";
        width = 96;
        height = 10;
        fixed_width_font = true;
      }
      : column {
        : button {
          key = "btn_up";
          label = "上移";
          width = 11;
          fixed_width = true;
        }
        : button {
          key = "btn_down";
          label = "下移";
          width = 11;
          fixed_width = true;
        }
        : button {
          key = "btn_sort_no";
          label = "按图号排";
          width = 11;
          fixed_width = true;
        }
        : button {
          key = "btn_sort_pos";
          label = "按位置排";
          width = 11;
          fixed_width = true;
        }
        : button {
          key = "btn_zoom";
          label = "定位查看";
          width = 11;
          fixed_width = true;
        }
        : button {
          key = "btn_reset_cur";
          label = "还原当前";
          width = 11;
          fixed_width = true;
        }
        : button {
          key = "btn_reset";
          label = "还原全部";
          width = 11;
          fixed_width = true;
        }
      }
    }
  }
  : boxed_column {
    label = "编辑当前选中图框 (图名框回车自动跳下一张；支持修改字高及一键批量应用)";
    : row {
      : edit_box {
        key = "edit_no";
        label = "图号:";
        edit_width = 30;
        edit_limit = 120;
      }
      : spacer { width = 2; }
      : button {
        key = "btn_prev";
        label = "上一张";
        width = 12;
        fixed_width = true;
      }
      : button {
        key = "btn_next";
        label = "下一张";
        width = 12;
        fixed_width = true;
      }
    }
    : row {
      : edit_box {
        key = "edit_name";
        label = "图名:";
        edit_width = 58;
        edit_limit = 250;
      }
      : edit_box {
        key = "edit_name_h";
        label = "字高:";
        edit_width = 7;
        edit_limit = 16;
      }
      : button {
        key = "btn_name_h_all";
        label = "字高全用";
        width = 10;
        fixed_width = true;
      }
    }
    : row {
      : edit_box {
        key = "edit_proj";
        label = "工程名:";
        edit_width = 36;
        edit_limit = 250;
      }
      : button {
        key = "btn_proj_all";
        label = "全部应用";
        width = 10;
        fixed_width = true;
      }
      : button {
        key = "btn_proj_from";
        label = "向下应用";
        width = 10;
        fixed_width = true;
      }
      : edit_box {
        key = "edit_proj_h";
        label = "字高:";
        edit_width = 7;
        edit_limit = 16;
      }
      : button {
        key = "btn_proj_h_all";
        label = "字高全用";
        width = 10;
        fixed_width = true;
      }
    }
    : row {
      : edit_box {
        key = "edit_size";
        label = "图纸规格:";
        edit_width = 20;
        edit_limit = 80;
      }
      : popup_list {
        key = "pop_size_pre";
        label = "快捷:";
        edit_width = 12;
      }
      : spacer { width = 1; }
      : button {
        key = "btn_size_all";
        label = "全部应用";
        width = 11;
        fixed_width = true;
      }
      : button {
        key = "btn_size_from";
        label = "向下应用";
        width = 11;
        fixed_width = true;
      }
    }
    : row {
      : edit_box {
        key = "edit_date";
        label = "日期:";
        edit_width = 22;
        edit_limit = 80;
      }
      : button {
        key = "btn_date_now";
        label = "本月(YYYY.MM)";
        width = 15;
        fixed_width = true;
      }
      : spacer { width = 1; }
      : button {
        key = "btn_date_all";
        label = "全部应用";
        width = 11;
        fixed_width = true;
      }
      : button {
        key = "btn_date_from";
        label = "向下应用";
        width = 11;
        fixed_width = true;
      }
    }
  }
  : boxed_row {
    label = "超框自动缩字 (先压缩宽度因子至 0.70，仍超出则按比例调小字高)";
    : toggle {
      key = "tog_name_fit";
      label = "图名缩字";
    }
    : edit_box {
      key = "edit_name_maxw";
      label = "格宽:";
      edit_width = 8;
      edit_limit = 20;
    }
    : button {
      key = "btn_meas_name_w";
      label = "图上量取";
      width = 10;
      fixed_width = true;
    }
    : spacer { width = 2; }
    : toggle {
      key = "tog_proj_fit";
      label = "工程名缩字";
    }
    : edit_box {
      key = "edit_proj_maxw";
      label = "格宽:";
      edit_width = 8;
      edit_limit = 20;
    }
    : button {
      key = "btn_meas_proj_w";
      label = "图上量取";
      width = 10;
      fixed_width = true;
    }
  }
  : boxed_column {
    label = "批量处理工具 (图号递增 / 查找替换)";
    : row {
      : edit_box {
        key = "inc_start";
        label = "起始图号:";
        edit_width = 18;
        edit_limit = 80;
      }
      : edit_box {
        key = "inc_step";
        label = "步长:";
        edit_width = 6;
        edit_limit = 10;
      }
      : button {
        key = "btn_inc_all";
        label = "全部递增";
        width = 12;
        fixed_width = true;
      }
      : button {
        key = "btn_inc_from";
        label = "向下递增";
        width = 12;
        fixed_width = true;
      }
    }
    : row {
      : popup_list {
        key = "pop_fr_field";
        label = "替换范围:";
        edit_width = 10;
      }
      : edit_box {
        key = "edit_fr_find";
        label = "查找:";
        edit_width = 16;
        edit_limit = 120;
      }
      : edit_box {
        key = "edit_fr_repl";
        label = "替换为:";
        edit_width = 16;
        edit_limit = 120;
      }
      : button {
        key = "btn_fr_run";
        label = "全部替换";
        width = 11;
        fixed_width = true;
      }
    }
  }
  : text {
    key = "status_txt";
    label = "提示: 选择列表中的图框即可直接修改各属性。";
    width = 108;
  }
  : row {
    : spacer { width = 18; }
    : button {
      key = "btn_ok";
      label = "更新到图框";
      width = 16;
      fixed_width = true;
    }
    : spacer { width = 3; }
    : button {
      key = "btn_plot";
      label = "批量打印...";
      width = 16;
      fixed_width = true;
    }
    : spacer { width = 3; }
    : button {
      key = "btn_cancel";
      label = "取消";
      width = 14;
      fixed_width = true;
      is_cancel = true;
    }
    : spacer { width = 18; }
  }
}

tb_plot_panel : dialog {
  label = "图框批量打印设置 (Win11 / AutoCAD 2020)";
  : text {
    key = "plt_info";
    label = "已选图框信息";
    width = 90;
  }
  : boxed_column {
    label = "打印前预处理与打印范围";
    : row {
      : toggle {
        key = "tog_plt_save";
        label = "打印前更新图框属性与字号";
      }
      : spacer { width = 2; }
      : popup_list {
        key = "pop_plt_fixfont";
        label = "PDF字体模式:";
        edit_width = 28;
      }
    }
    : row {
      : popup_list {
        key = "pop_plt_scope";
        label = "打印范围:";
        edit_width = 28;
      }
      : spacer { width = 2; }
      : edit_box {
        key = "edit_plt_from";
        label = "起始序号:";
        edit_width = 6;
        edit_limit = 6;
      }
      : edit_box {
        key = "edit_plt_to";
        label = "结束序号:";
        edit_width = 6;
        edit_limit = 6;
      }
    }
  }
  : boxed_column {
    label = "输出设备与纸张设置 (自动读取本机打印机/PC3与纸张列表)";
    : row {
      : popup_list {
        key = "pop_plt_mode";
        label = "输出模式:";
        edit_width = 18;
      }
      : spacer { width = 1; }
      : popup_list {
        key = "pop_plt_dev_pre";
        label = "本机设备:";
        edit_width = 38;
      }
    }
    : edit_box {
      key = "edit_plt_dev";
      label = "设备名称:";
      edit_width = 70;
      edit_limit = 160;
    }
    : row {
      : toggle {
        key = "tog_plt_auto_paper";
        label = "按图纸规格(A0~A4)自动匹配纸张";
      }
      : spacer { width = 2; }
      : popup_list {
        key = "pop_plt_orient";
        label = "打印方向:";
        edit_width = 20;
      }
    }
    : popup_list {
      key = "pop_plt_paper_pre";
      label = "设备纸张:";
      edit_width = 70;
    }
    : edit_box {
      key = "edit_plt_paper";
      label = "默认纸张:";
      edit_width = 70;
      edit_limit = 160;
    }
    : row {
      : popup_list {
        key = "pop_plt_scale";
        label = "打印比例:";
        edit_width = 16;
      }
      : edit_box {
        key = "edit_plt_scale";
        label = "比例值:";
        edit_width = 10;
        edit_limit = 20;
      }
      : spacer { width = 1; }
      : popup_list {
        key = "pop_plt_ctb_pre";
        label = "本机样式:";
        edit_width = 22;
      }
    }
    : row {
      : edit_box {
        key = "edit_plt_ctb";
        label = "打印样式:";
        edit_width = 26;
        edit_limit = 120;
      }
      : spacer { width = 2; }
      : toggle {
        key = "tog_plt_lw";
        label = "按线宽打印";
      }
      : spacer { width = 2; }
      : toggle {
        key = "tog_plt_verbose";
        label = "显示命令行过程";
      }
    }
  }
  : boxed_column {
    label = "PDF 输出路径与命名 (仅导出 PDF 时生效)";
    : row {
      : edit_box {
        key = "edit_plt_dir";
        label = "输出目录:";
        edit_width = 58;
        edit_limit = 260;
      }
      : button {
        key = "btn_plt_browse";
        label = "浏览...";
        width = 10;
        fixed_width = true;
      }
    }
    : row {
      : popup_list {
        key = "pop_plt_name_rule";
        label = "文件命名:";
        edit_width = 20;
      }
      : spacer { width = 1; }
      : toggle {
        key = "tog_plt_overwrite";
        label = "覆盖旧PDF(同批防重名)";
      }
      : spacer { width = 1; }
      : toggle {
        key = "tog_plt_open_dir";
        label = "完成后打开目录";
      }
    }
  }
  : text {
    key = "plt_status";
    label = "提示: 本次待打印图框及规格匹配预览。";
    width = 90;
  }
  : row {
    : button {
      key = "btn_plt_save_cfg";
      label = "保存打印设置";
      width = 16;
      fixed_width = true;
    }
    : button {
      key = "btn_plt_load_cfg";
      label = "按上次打印设置";
      width = 16;
      fixed_width = true;
    }
    : spacer { width = 6; }
    : button {
      key = "btn_plt_run";
      label = "开始批量打印";
      width = 16;
      fixed_width = true;
    }
    : button {
      key = "btn_plt_back";
      label = "返回主面板";
      width = 14;
      fixed_width = true;
      is_cancel = true;
    }
  }
}
