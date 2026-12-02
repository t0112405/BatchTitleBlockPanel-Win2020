;;; ============================================================================
;;; BatchTitleBlockPanel.lsp - Windows 11 / AutoCAD 2020 图框属性批量修改与打印工具
;;; ============================================================================
;;; 运行环境:
;;;   专为 Windows 11 + AutoCAD 2020 (ANSI / GBK CP936) 深度优化，
;;;   全面启用 Visual LISP ActiveX/COM (vl-load-com)，大幅提升响应与出图速度。
;;;
;;; 核心功能:
;;;   1. 批量获取选中图框块的【图号】【图名】【工程名】【图纸规格】【日期】
;;;      （支持框选自动排序或逐个点选），单次遍历缓存属性，响应迅捷。
;;;   2. 原生 Windows 可视化 DCL 面板：
;;;      - 列表采用单行增量刷新 + 自动缩字测宽缓存，上百张图框操作无卡顿；
;;;      - 原生 Windows 复选框 (toggle)，单击即切换；
;;;      - 图名框回车自动保存并跳到下一张；
;;;      - 支持按图号自然排序、按坐标位置排序、上移/下移、定位查看、单行/全部还原；
;;;      - 支持【工程名】【图纸规格】【日期】一键「全部应用」或「向下应用」；
;;;      - 支持【图号批量递增】及全字段/指定字段【批量查找替换】；
;;;      - 支持【图名】【工程名】字高手动修改（单张/全部应用）及【超框自动缩字】
;;;        （先压缩宽度因子最低至 0.70，仍超出再按比例缩字高，支持图上两点量取格宽）。
;;;   3. 内置增强【批量打印】子面板：
;;;      - 通过 ActiveX 动态读取本机真实打印机/PC3、对应纸张列表与 CTB/STB 样式表；
;;;      - 按图纸规格（A0~A4）从本机设备真实纸张中智能匹配，自动识别中英文媒体名；
;;;      - 支持 Windows 原生文件夹浏览选择与打印完成后自动打开输出目录；
;;;      - 打印前自动切换前台同步打印 (BACKGROUNDPLOT=0) 并移除冗余延时，高速稳定出图；
;;;      - 内置 Windows 11 专属 3 档 PDF 字体防乱码引擎，打印后或异常时自动还原原图。
;;;   4. 全部属性与字号修改打包为单个 ActiveX UNDO 编组，支持 Ctrl+Z 一键撤销。
;;;
;;; 编码说明:
;;;   本文件与配套 BatchTitleBlockPanel.dcl 均为 GBK (CP936, 无 BOM) + CRLF，
;;;   并采用 GBK 双字节安全字符串处理，彻底杜绝 AutoCAD 2020 中文乱码。
;;;   即使单独加载本 .lsp 文件，也会自动生成完整中文 GBK 临时 DCL，不降级英文。
;;;
;;; 命令:
;;;   GTBP - 打开图框属性批量修改与打印面板
;;; ============================================================================

(vl-load-com)

;;; -------------------- 用户可自定义默认识别标记 --------------------
(setq *TBP-NO-TAGS*
  '("图号" "图纸编号" "编号" "DWGNO" "DWG_NO" "DRAWING_NO" "DRAWINGNO" "TH" "SHEETNO" "SHEET_NO" "NO")
)
(setq *TBP-NAME-TAGS*
  '("图名" "图纸名称" "图纸标题" "名称" "DWGNAME" "DWG_NAME" "DRAWING_NAME" "DRAWINGNAME" "TITLE" "TM" "SHEETNAME" "NAME")
)
(setq *TBP-PROJ-TAGS*
  '("工程名" "工程名称" "项目名称" "项目名" "工程项目" "PROJECT" "PROJECT_NAME" "PROJECTNAME" "PROJ_NAME" "PROJNAME" "PROJ" "GCMC" "XMMC")
)
(setq *TBP-SIZE-TAGS*
  '("图纸规格" "图幅" "规格" "图纸尺寸" "图幅规格" "图框规格" "纸型" "SIZE" "DWG_SIZE" "DWGSIZE" "PAPER_SIZE" "PAPERSIZE" "SHEET_SIZE" "SHEETSIZE" "FORMAT" "TF" "GG" "TZGG")
)
(setq *TBP-DATE-TAGS*
  '("日期" "出图日期" "设计日期" "制图日期" "版次日期" "年月" "时间" "DATE" "DWG_DATE" "DWGDATE" "ISSUE_DATE" "ISSUEDATE" "PLOT_DATE" "RQ" "CTRQ")
)
;; 常用图纸规格快捷下拉列表（第 0 项为占位提示）
(setq *TBP-SIZE-PRESETS*
  '("(选择图幅)" "A0" "A1" "A2" "A3" "A4" "A0+1/4" "A0+1/2" "A1+1/4" "A1+1/2" "A2+1/4" "A2+1/2")
)
;; 查找替换字段范围下拉列表
(setq *TBP-FR-FIELDS*
  '("全部字段" "图号" "图名" "工程名" "图纸规格" "日期")
)
;; 批量打印兜底预设（运行时会优先从 Windows / AutoCAD 2020 真实枚举替换）
(setq *TBP-PLT-DEV-FALLBACK*
  '("AutoCAD PDF (High Quality Print).pc3"
    "DWG To PDF.pc3"
    "AutoCAD PDF (General Documentation).pc3")
)
(setq *TBP-PLT-PAPER-FALLBACK*
  '("ISO full bleed A3 (420.00 x 297.00 MM)"
    "ISO full bleed A1 (841.00 x 594.00 MM)"
    "ISO full bleed A2 (594.00 x 420.00 MM)"
    "ISO full bleed A4 (297.00 x 210.00 MM)"
    "ISO full bleed A0 (841.00 x 1189.00 MM)"
    "ISO A3 (420.00 x 297.00 MM)"
    "ISO A1 (841.00 x 594.00 MM)"
    "ISO A2 (594.00 x 420.00 MM)"
    "ISO A4 (297.00 x 210.00 MM)"
    "ISO A0 (841.00 x 1189.00 MM)")
)
(setq *TBP-PLT-CTB-FALLBACK*
  '("monochrome.ctb" "acad.ctb")
)
(setq *TBP-PLT-SCALE-PRESETS*
  '("布满图纸(Fit)" "1=1" "1=50" "1=100" "1=200" "自定义")
)
;; 预分配空格串（避免对齐补空格循环多次 strcat）
(setq *TBP-SPACES*
  "                                                                                "
)
;;; ------------------------------------------------------------------


;;; ============================================================================
;;; 会话级参数记忆与缓存变量
;;; ============================================================================
(if (null *TBP-SESS-NAME-FIT*)   (setq *TBP-SESS-NAME-FIT*   "0"))
(if (null *TBP-SESS-NAME-MAXW*)  (setq *TBP-SESS-NAME-MAXW*  0.0))
(if (null *TBP-SESS-PROJ-FIT*)   (setq *TBP-SESS-PROJ-FIT*   "0"))
(if (null *TBP-SESS-PROJ-MAXW*)  (setq *TBP-SESS-PROJ-MAXW*  0.0))
(if (null *TBP-DEV-MEDIA-CACHE*) (setq *TBP-DEV-MEDIA-CACHE* nil))

(if (/= *TBP-CFG-VER* "2026.12.02-win2020-v1")
  (setq *TBP-CFG-VER*        "2026.12.02-win2020-v1"
        *TBP-PLT-SAVE*       "1"
        *TBP-PLT-FIXFONT*    0
        *TBP-PLT-SCOPE*      0
        *TBP-PLT-MODE*       0
        *TBP-PLT-DEV*        "AutoCAD PDF (High Quality Print).pc3"
        *TBP-PLT-AUTO-PAPER* "1"
        *TBP-PLT-PAPER*      "ISO full bleed A3 (420.00 x 297.00 MM)"
        *TBP-PLT-ORIENT*     0
        *TBP-PLT-SCALE-IDX*  0
        *TBP-PLT-SCALE-VAL*  "F"
        *TBP-PLT-CTB*        "monochrome.ctb"
        *TBP-PLT-LW*         "1"
        *TBP-PLT-VERBOSE*    "0"
        *TBP-PLT-NAME-RULE*  0
        *TBP-PLT-OVERWRITE*  "1"
        *TBP-PLT-OPEN-DIR*   "1")
)


;;; ============================================================================
;;; GBK 双字节安全字符串、数字解析、自然排序与路径辅助函数
;;; ============================================================================

;; 高速去除首尾空白 (C 级 vl-string-trim)
(defun tbp:trim (s)
  (if (and s (= (type s) 'STR))
    (vl-string-trim " \t\r\n" s)
    ""
  )
)

(defun tbp:is-digit (ch)
  (and ch (= (strlen ch) 1) (<= 48 (ascii ch) 57))
)

;; 高速子串查找（1-based，区分大小写；未找到返回 nil）
(defun tbp:substr-pos (needle haystack / pos)
  (if (and needle haystack (= (type needle) 'STR) (= (type haystack) 'STR))
    (if (setq pos (vl-string-search needle haystack))
      (1+ pos)
      nil
    )
    nil
  )
)

;; 不区分大小写判断字符串是否以指定后缀结尾
(defun tbp:ends-with-ci (s suffix / slen suflen)
  (if (or (null s) (null suffix))
    nil
    (progn
      (setq slen (strlen s) suflen (strlen suffix))
      (and (>= slen suflen)
           (= (strcase (substr s (1+ (- slen suflen)))) (strcase suffix)))
    )
  )
)

;; 解析带符号整数，非法返回 nil
(defun tbp:parse-int (s / len i ok)
  (setq s   (tbp:trim s)
        len (strlen s))
  (if (= len 0)
    nil
    (progn
      (setq i 1 ok T)
      (if (member (substr s 1 1) '("+" "-"))
        (if (= len 1)
          (setq ok nil)
          (setq i 2)
        )
      )
      (while (and ok (<= i len))
        (if (not (tbp:is-digit (substr s i 1)))
          (setq ok nil)
        )
        (setq i (1+ i))
      )
      (if ok (atoi s) nil)
    )
  )
)

;; 解析正实数（如字高、方框宽度），非法或 <=0 返回 nil
(defun tbp:parse-pos-real (s / len i ch dot-cnt ok v)
  (setq s   (tbp:trim s)
        len (strlen s))
  (if (= len 0)
    nil
    (progn
      (setq i 1 dot-cnt 0 ok T)
      (if (= (substr s 1 1) "+")
        (if (= len 1)
          (setq ok nil)
          (setq i 2)
        )
      )
      (while (and ok (<= i len))
        (setq ch (substr s i 1))
        (cond
          ((tbp:is-digit ch) nil)
          ((= ch ".")
           (setq dot-cnt (1+ dot-cnt))
           (if (> dot-cnt 1) (setq ok nil))
          )
          (T (setq ok nil))
        )
        (setq i (1+ i))
      )
      (if ok
        (progn
          (setq v (atof s))
          (if (> v 0.0) v nil)
        )
        nil
      )
    )
  )
)

;; 实数格式化（最多保留 prec 位小数并去除多余末尾 0）
(defun tbp:fmt-num (v prec / s len)
  (if (or (null v) (not (numberp v)) (<= v 0.0))
    ""
    (progn
      (setq s (rtos (float v) 2 prec))
      (if (vl-string-search "." s)
        (progn
          (setq s (vl-string-right-trim "0" s))
          (if (and (> (setq len (strlen s)) 1) (= (substr s len 1) "."))
            (setq s (substr s 1 (1- len)))
          )
        )
      )
      s
    )
  )
)

;; 整数左侧补零至指定宽度
(defun tbp:pad-int (n width / neg s)
  (if (< n 0)
    (setq neg "-" s (itoa (- n)))
    (setq neg ""  s (itoa n))
  )
  (while (< (strlen s) width)
    (setq s (strcat "0" s))
  )
  (strcat neg s)
)

;; 获取当前系统年月字符串 (YYYY.MM)
(defun tbp:today-ym (/ cdate ds)
  (setq cdate (getvar "CDATE"))
  (if (numberp cdate)
    (progn
      (setq ds (rtos cdate 2 6))
      (if (>= (strlen ds) 6)
        (strcat (substr ds 1 4) "." (substr ds 5 2))
        ""
      )
    )
    ""
  )
)

;; GBK 双字节安全计算等宽字体显示宽度 (CP936: >=129 领字节与次字节合占宽度 2)
(defun tbp:disp-width (s / len i w code)
  (if (or (null s) (= s ""))
    0
    (progn
      (setq len (strlen s) i 1 w 0)
      (while (<= i len)
        (setq code (ascii (substr s i 1)))
        (if (and (>= code 129) (< i len))
          (setq w (+ w 2) i (+ i 2))
          (setq w (1+ w)  i (1+ i))
        )
      )
      w
    )
  )
)

;; 高速右侧补空格对齐（单次切片，避免循环拼接）
(defun tbp:pad-right (s target-w / pad)
  (if (not s) (setq s ""))
  (setq pad (- target-w (tbp:disp-width s)))
  (cond
    ((<= pad 0) s)
    ((<= pad 80) (strcat s (substr *TBP-SPACES* 1 pad)))
    (T
     (while (> pad 80)
       (setq s (strcat s *TBP-SPACES*) pad (- pad 80))
     )
     (if (> pad 0) (strcat s (substr *TBP-SPACES* 1 pad)) s)
    )
  )
)

;; GBK 双字节安全按目标等宽列宽截断（超长加 ".."）或补空格对齐
;; 绝不从 GBK 汉字中间截断，杜绝列表半字乱码
(defun tbp:fit-width (s target-w / cur-w limit len i w cut-end code cw step stopped)
  (if (not s) (setq s ""))
  (setq cur-w (tbp:disp-width s))
  (if (<= cur-w target-w)
    (tbp:pad-right s target-w)
    (progn
      (setq limit   (max 0 (- target-w 2))
            len     (strlen s)
            i       1
            w       0
            cut-end 0
            stopped nil)
      (while (and (<= i len) (not stopped))
        (setq code (ascii (substr s i 1)))
        (if (and (>= code 129) (< i len))
          (setq cw 2 step 2)
          (setq cw 1 step 1)
        )
        (if (<= (+ w cw) limit)
          (setq w       (+ w cw)
                cut-end (+ i step -1)
                i       (+ i step))
          (setq stopped T)
        )
      )
      (tbp:pad-right
        (strcat (if (> cut-end 0) (substr s 1 cut-end) "") "..")
        target-w)
    )
  )
)

;; GBK 双字节安全清洗 Windows 文件名非法字符
;; 跳过 GBK 双字节汉字（防止尾字节为 \ 或 | 的生僻汉字被误替换成乱码）
(defun tbp:sanitize-filename (s / len i code ch res bad)
  (if (or (null s) (= s ""))
    ""
    (progn
      (setq bad '("/" "\\" ":" "*" "?" "\"" "<" ">" "|" "\t" "\r" "\n")
            len (strlen s)
            i   1
            res "")
      (while (<= i len)
        (setq code (ascii (substr s i 1)))
        (if (and (>= code 129) (< i len))
          (setq res (strcat res (substr s i 2))
                i   (+ i 2))
          (progn
            (setq ch (substr s i 1))
            (if (member ch bad)
              (setq res (strcat res "_"))
              (setq res (strcat res ch))
            )
            (setq i (1+ i))
          )
        )
      )
      ;; Windows 文件名不能以空格或英文句点结尾
      (vl-string-right-trim " ." (tbp:trim res))
    )
  )
)

;; GBK 双字节安全全局查找替换，返回 (list new-str replace-count)
(defun tbp:str-replace-all (str old new / len olen i code res cnt)
  (cond
    ((or (null str) (= str "") (null old) (= old ""))
     (list (if str str "") 0))
    ;; C 级快速路径：不包含目标串时零开销返回
    ((null (vl-string-search old str))
     (list str 0))
    (T
     (setq len  (strlen str)
           olen (strlen old)
           i    1
           res  ""
           cnt  0)
     (while (<= i len)
       (if (and (<= (+ i olen -1) len)
                (= (substr str i olen) old))
         (setq res (strcat res new)
               i   (+ i olen)
               cnt (1+ cnt))
         (progn
           (setq code (ascii (substr str i 1)))
           (if (and (>= code 129) (< i len))
             (setq res (strcat res (substr str i 2))
                   i   (+ i 2))
             (setq res (strcat res (substr str i 1))
                   i   (1+ i))
           )
         )
       )
     )
     (list res cnt)
    )
  )
)

;; 解析图号末尾的连续数字段 -> (prefix start-int digit-width suffix) 或 nil
(defun tbp:parse-dwgno (s / len i end-idx start-idx num-len prefix num-str suffix)
  (if (not s)
    nil
    (progn
      (setq len (strlen s)
            i len
            end-idx nil
            start-idx nil)
      (while (and (> i 0) (null end-idx))
        (if (tbp:is-digit (substr s i 1))
          (setq end-idx i)
          (setq i (1- i))
        )
      )
      (if (null end-idx)
        nil
        (progn
          (setq start-idx end-idx
                i (1- end-idx))
          (while (and (> i 0) (tbp:is-digit (substr s i 1)))
            (setq start-idx i
                  i (1- i))
          )
          (setq num-len (1+ (- end-idx start-idx)))
          (if (> num-len 8)
            (setq start-idx (- (1+ end-idx) 8)
                  num-len 8)
          )
          (setq prefix  (if (> start-idx 1) (substr s 1 (1- start-idx)) "")
                num-str (substr s start-idx num-len)
                suffix  (if (< end-idx len) (substr s (1+ end-idx)) ""))
          (list prefix (atoi num-str) (strlen num-str) suffix)
        )
      )
    )
  )
)

(defun tbp:format-dwgno (parsed idx step)
  (strcat
    (nth 0 parsed)
    (tbp:pad-int (+ (nth 1 parsed) (* idx step)) (nth 2 parsed))
    (nth 3 parsed)
  )
)

;; 自然排序键拆分（例如 "A-10" -> ("A-" 10)，保证 A-2 排在 A-10 之前）
(defun tbp:nat-key (s / len i tokens start code ch)
  (if (or (null s) (= s ""))
    (list "")
    (progn
      (setq len (strlen s) i 1 tokens nil)
      (while (<= i len)
        (setq ch (substr s i 1))
        (if (tbp:is-digit ch)
          (progn
            (setq start i)
            (while (and (<= i len) (tbp:is-digit (substr s i 1)))
              (setq i (1+ i))
            )
            (setq tokens (cons (atof (substr s start (- i start))) tokens))
          )
          (progn
            (setq start i)
            (while (and (<= i len) (not (tbp:is-digit (substr s i 1))))
              (setq code (ascii (substr s i 1)))
              (if (and (>= code 129) (< i len))
                (setq i (+ i 2))
                (setq i (1+ i))
              )
            )
            (setq tokens (cons (strcase (substr s start (- i start))) tokens))
          )
        )
      )
      (reverse tokens)
    )
  )
)

;; 自然排序比较器 (ka < kb)
(defun tbp:nat-less-p (ka kb / a b res done)
  (setq res nil done nil)
  (while (and ka kb (not done))
    (setq a (car ka) b (car kb))
    (cond
      ((and (numberp a) (numberp b))
       (if (/= a b) (setq res (< a b) done T))
      )
      ((and (= (type a) 'STR) (= (type b) 'STR))
       (if (/= a b) (setq res (< a b) done T))
      )
      (T
       (setq res (numberp a) done T)
      )
    )
    (setq ka (cdr ka) kb (cdr kb))
  )
  (if done res (and (null ka) (not (null kb))))
)

;; 替换列表指定索引处的元素 (0-based)
(defun tbp:replace-nth (lst idx new-val / i res)
  (setq i 0 res nil)
  (foreach item lst
    (if (= i idx)
      (setq res (cons new-val res))
      (setq res (cons item res))
    )
    (setq i (1+ i))
  )
  (reverse res)
)

;; 交换列表中两个索引处的元素 (0-based)
(defun tbp:swap-nth (lst idx1 idx2 / v1 v2 i res)
  (setq v1 (nth idx1 lst)
        v2 (nth idx2 lst)
        i  0
        res nil)
  (foreach item lst
    (cond
      ((= i idx1) (setq res (cons v2 res)))
      ((= i idx2) (setq res (cons v1 res)))
      (T          (setq res (cons item res)))
    )
    (setq i (1+ i))
  )
  (reverse res)
)

;; 查找字符串在列表中的 0-based 索引（不区分大小写），未找到返回 default-idx
(defun tbp:index-of-str (lst val default-idx / i found up)
  (setq i 0 found nil up (strcase (tbp:trim val)))
  (foreach item lst
    (if (and (null found) (= (strcase (tbp:trim item)) up))
      (setq found i)
    )
    (setq i (1+ i))
  )
  (if found found default-idx)
)

;; Windows 路径规范化（GBK 安全替换 "/" -> "\"，支持展开 %USERPROFILE% 或 ~/）
(defun tbp:norm-win-path (dir / len i code ch res home)
  (setq dir (tbp:trim dir))
  (if (= dir "")
    ""
    (progn
      (if (and (>= (strlen dir) 1) (= (substr dir 1 1) "~"))
        (if (and (setq home (getenv "USERPROFILE")) (/= home ""))
          (cond
            ((= dir "~") (setq dir home))
            ((member (substr dir 2 1) '("/" "\\"))
             (setq dir (strcat home (substr dir 2))))
          )
        )
      )
      (setq len (strlen dir) i 1 res "")
      (while (<= i len)
        (setq code (ascii (substr dir i 1)))
        (if (and (>= code 129) (< i len))
          (setq res (strcat res (substr dir i 2))
                i   (+ i 2))
          (progn
            (setq ch (substr dir i 1))
            (if (= ch "/") (setq ch "\\"))
            (setq res (strcat res ch)
                  i   (1+ i))
          )
        )
      )
      res
    )
  )
)

;; GBK 安全去除路径末尾多余斜杠（保留磁盘根目录如 "C:\"）
(defun tbp:strip-trailing-slash (dir / len i code last-pos last-ch done)
  (setq dir (tbp:norm-win-path dir)
        done nil)
  (while (not done)
    (setq len (strlen dir))
    (cond
      ((<= len 1) (setq done T))
      ;; 保留形如 "C:\" 的根目录
      ((and (= len 3) (= (substr dir 2 2) ":\\")) (setq done T))
      (T
       ;; 扫描到最后一个字符的起点，防止误删 GBK 汉字尾字节的 "\"
       (setq i 1 last-pos 1)
       (while (<= i len)
         (setq last-pos i
               code (ascii (substr dir i 1)))
         (if (and (>= code 129) (< i len))
           (setq i (+ i 2))
           (setq i (1+ i))
         )
       )
       (setq last-ch (substr dir last-pos))
       (if (and (= (strlen last-ch) 1) (= last-ch "\\"))
         (setq dir (substr dir 1 (1- len)))
         (setq done T)
       )
      )
    )
  )
  dir
)

;; Windows 路径拼接（避免出现双反斜杠）
(defun tbp:path-join (dir name / d)
  (setq d (tbp:strip-trailing-slash dir))
  (cond
    ((= d "") name)
    ((and (= (strlen d) 3) (= (substr d 2 2) ":\\")) (strcat d name))
    (T (strcat d "\\" name))
  )
)

;; 确保 Windows 多级目录存在（兼容盘符 C:\... 与网络路径 \\server\share\...）
(defun tbp:ensure-dir (dir / len i code ch cur start-i)
  (setq dir (tbp:strip-trailing-slash dir))
  (cond
    ((= dir "") nil)
    ((vl-file-directory-p dir) T)
    (T
     (setq len (strlen dir))
     ;; 跳过盘符根 "C:\" 或 UNC "\\server\share\"
     (cond
       ((and (>= len 3) (= (substr dir 2 2) ":\\"))
        (setq start-i 4))
       ((and (>= len 2) (= (substr dir 1 2) "\\\\"))
        (setq start-i 3)
        (while (and (<= start-i len) (/= (substr dir start-i 1) "\\"))
          (setq start-i (1+ start-i))
        )
        (setq start-i (1+ start-i))
        (while (and (<= start-i len) (/= (substr dir start-i 1) "\\"))
          (setq start-i (1+ start-i))
        )
        (setq start-i (1+ start-i))
       )
       (T (setq start-i 2))
     )
     (setq i start-i)
     (while (<= i len)
       (setq code (ascii (substr dir i 1)))
       (if (and (>= code 129) (< i len))
         (setq i (+ i 2))
         (progn
           (setq ch (substr dir i 1))
           (if (= ch "\\")
             (progn
               (setq cur (substr dir 1 (1- i)))
               (if (and (/= cur "") (not (vl-file-directory-p cur)))
                 (vl-mkdir cur)
               )
             )
           )
           (setq i (1+ i))
         )
       )
     )
     (if (not (vl-file-directory-p dir))
       (vl-mkdir dir)
     )
     (vl-file-directory-p dir)
    )
  )
)

;; 获取 Windows 默认 PDF 输出目录（当前图纸目录\PDF_Output）
(defun tbp:default-pdf-dir (/ pfx)
  (setq pfx (getvar "DWGPREFIX"))
  (if (or (null pfx) (= (tbp:trim pfx) ""))
    (setq pfx (getenv "USERPROFILE"))
  )
  (if (or (null pfx) (= (tbp:trim pfx) ""))
    (setq pfx (getvar "TEMPPREFIX"))
  )
  (if (or (null pfx) (= (tbp:trim pfx) ""))
    "C:\\Temp\\PDF_Output"
    (tbp:path-join pfx "PDF_Output")
  )
)

;; 调用 Windows 原生文件夹浏览选择对话框 (Shell.Application)
(defun tbp:browse-folder (title / sh folder self path)
  (setq path nil)
  (if (not (vl-catch-all-error-p
             (setq sh (vl-catch-all-apply 'vlax-create-object '("Shell.Application")))))
    (progn
      ;; 81 = BIF_RETURNONLYFSDIRS(1) + BIF_EDITBOX(16) + BIF_NEWDIALOGSTYLE(64)
      (setq folder
        (vl-catch-all-apply 'vlax-invoke-method
          (list sh 'BrowseForFolder 0 title 81 0)))
      (if (and folder (not (vl-catch-all-error-p folder)) (= (type folder) 'VLA-OBJECT))
        (progn
          (setq self (vl-catch-all-apply 'vlax-get-property (list folder 'Self)))
          (if (and self (not (vl-catch-all-error-p self)))
            (setq path (vl-catch-all-apply 'vlax-get-property (list self 'Path)))
          )
          (if (and self (= (type self) 'VLA-OBJECT)) (vlax-release-object self))
          (vlax-release-object folder)
        )
      )
      (vlax-release-object sh)
    )
  )
  (if (and path (= (type path) 'STR) (/= (tbp:trim path) ""))
    (tbp:strip-trailing-slash path)
    nil
  )
)


;;; ============================================================================
;;; 行数据结构辅助函数: row = (blk orig-alist cur-alist att-list cache-alist)
;;; ============================================================================

(defun tbp:alist-get (al key / pair)
  (if (and al (setq pair (assoc key al)) (cdr pair))
    (cdr pair)
    ""
  )
)

(defun tbp:alist-get-num (al key default-v / pair)
  (if (and al (setq pair (assoc key al)) (numberp (cdr pair)))
    (float (cdr pair))
    (float default-v)
  )
)

(defun tbp:alist-set (al key val / pair)
  (if (setq pair (assoc key al))
    (subst (cons key val) pair al)
    (cons (cons key val) al)
  )
)

(defun tbp:row-blk      (r)         (nth 0 r))
(defun tbp:row-orig     (r key)     (tbp:alist-get (nth 1 r) key))
(defun tbp:row-cur      (r key)     (tbp:alist-get (nth 2 r) key))
(defun tbp:row-orig-num (r key def) (tbp:alist-get-num (nth 1 r) key def))
(defun tbp:row-cur-num  (r key def) (tbp:alist-get-num (nth 2 r) key def))
(defun tbp:row-atts     (r)         (nth 3 r))
(defun tbp:row-cache    (r)         (nth 4 r))

(defun tbp:row-set-cur (r key val)
  (list (nth 0 r) (nth 1 r) (tbp:alist-set (nth 2 r) key val) (nth 3 r) (nth 4 r))
)

(defun tbp:row-set-both (r key val)
  (list (nth 0 r)
        (tbp:alist-set (nth 1 r) key val)
        (tbp:alist-set (nth 2 r) key val)
        (nth 3 r)
        (nth 4 r))
)

(defun tbp:row-set-cache (r cache-al)
  (list (nth 0 r) (nth 1 r) (nth 2 r) (nth 3 r) cache-al)
)

(defun tbp:row-reset (r)
  (list (nth 0 r) (nth 1 r) (nth 1 r) (nth 3 r) nil)
)


;;; ============================================================================
;;; 文字实测宽度与超框自动缩字计算 (textbox 真实字体测宽)
;;; ============================================================================

(defun tbp:measure-text-width (text style height wfac oblique / use-sty wf tb)
  (if (or (null text) (= (tbp:trim text) "") (null height) (<= height 0.0))
    0.0
    (progn
      (setq use-sty (if (and style (/= style "") (tblsearch "STYLE" style))
                      style
                      (getvar "TEXTSTYLE"))
            wf (if (and (numberp wfac) (> wfac 0.0)) (float wfac) 1.0))
      (setq tb
        (textbox
          (list
            '(0 . "TEXT")
            (cons 1 text)
            (cons 7 use-sty)
            (cons 40 (float height))
            (cons 41 wf)
            '(50 . 0.0)
            (cons 51 (if (numberp oblique) (float oblique) 0.0))
          )
        )
      )
      (if (and tb (listp (car tb)) (listp (cadr tb)))
        (abs (- (car (cadr tb)) (car (car tb))))
        (* (tbp:disp-width text) 0.55 (float height) wf)
      )
    )
  )
)

;; 先压缩宽度因子（最低至 min-wfac=0.70），若仍超框再按比例调小字高（不低于 base-h * min-h-ratio）
;; 返回: (list eff-h eff-wfac mode-str cur-measured-w)
(defun tbp:calc-autofit (text style base-h base-wfac oblique max-w min-wfac min-h-ratio
                         / target-w cur-w floor-wfac need-wfac w-after need-h min-h new-h)
  (setq base-h    (float base-h)
        base-wfac (if (and (numberp base-wfac) (> base-wfac 0.0)) (float base-wfac) 1.0))
  (if (or (null max-w) (<= max-w 0.0) (<= base-h 0.0) (null text) (= (tbp:trim text) ""))
    (list base-h base-wfac nil 0.0)
    (progn
      ;; 预留 4% 边距避免文字紧贴表格边线
      (setq target-w (* (float max-w) 0.96)
            cur-w    (tbp:measure-text-width text style base-h base-wfac oblique))
      (if (<= cur-w target-w)
        (list base-h base-wfac nil cur-w)
        (progn
          (setq floor-wfac (min base-wfac (float min-wfac))
                need-wfac  (* base-wfac (/ target-w cur-w)))
          (if (>= need-wfac floor-wfac)
            (progn
              (setq need-wfac (/ (float (fix (* need-wfac 100.0))) 100.0))
              (if (< need-wfac floor-wfac) (setq need-wfac floor-wfac))
              (list base-h need-wfac "WFAC" cur-w)
            )
            (progn
              (setq w-after (tbp:measure-text-width text style base-h floor-wfac oblique))
              (if (> w-after target-w)
                (progn
                  (setq min-h  (max 0.01 (* base-h (float min-h-ratio)))
                        need-h (* base-h (/ target-w w-after))
                        new-h  (max min-h need-h)
                        new-h  (/ (float (fix (* new-h 100.0))) 100.0))
                  (if (< new-h min-h) (setq new-h min-h))
                  (list new-h floor-wfac "BOTH" cur-w)
                )
                (list base-h floor-wfac "WFAC" cur-w)
              )
            )
          )
        )
      )
    )
  )
)


;;; ============================================================================
;;; 图框属性单次遍历缓存、精确外框缓存（支持嵌套/动态块）与空间排序
;;; ============================================================================

(defun tbp:has-attribs-p (ent / ed)
  (and ent
       (setq ed (entget ent))
       (= "INSERT" (cdr (assoc 0 ed)))
       (= 1 (cdr (assoc 66 ed)))
  )
)

(defun tbp:get-block-sx (blk-ent / ed sx)
  (setq ed (entget blk-ent)
        sx (if (assoc 41 ed) (abs (float (cdr (assoc 41 ed)))) 1.0))
  (if (<= sx 1e-6) 1.0 sx)
)

;; 单次遍历获取块内全部 ATTRIB: ((att-ent tag-up tag-orig val height wfac style oblique) ...)
(defun tbp:get-attribs (blk-ent / nxt ed etype tag val h wf sty obl res)
  (setq res nil)
  (if (tbp:has-attribs-p blk-ent)
    (progn
      (setq nxt (entnext blk-ent))
      (while (and nxt
                  (setq ed (entget nxt))
                  (/= "SEQEND" (setq etype (cdr (assoc 0 ed)))))
        (if (= "ATTRIB" etype)
          (progn
            (setq tag (cdr (assoc 2 ed))
                  val (cdr (assoc 1 ed))
                  h   (if (assoc 40 ed) (float (cdr (assoc 40 ed))) 0.0)
                  wf  (if (assoc 41 ed) (float (cdr (assoc 41 ed))) 1.0)
                  sty (if (assoc 7 ed)  (cdr (assoc 7 ed)) (getvar "TEXTSTYLE"))
                  obl (if (assoc 51 ed) (float (cdr (assoc 51 ed))) 0.0))
            (if (<= wf 0.0) (setq wf 1.0))
            (setq res (cons (list nxt
                                  (strcase (if tag tag ""))
                                  (if tag tag "")
                                  (if val val "")
                                  h wf sty obl)
                            res))
          )
        )
        (setq nxt (entnext nxt))
      )
    )
  )
  (reverse res)
)

;; 从已缓存的 att-list 查找指定标记的属性信息: (val height wfac style oblique)
(defun tbp:atts-get-info (atts tag / target found)
  (if (or (null tag) (= tag "") (null atts))
    (list "" 0.0 1.0 (getvar "TEXTSTYLE") 0.0)
    (progn
      (setq target (strcase tag)
            found  nil)
      (while (and atts (not found))
        (if (= (nth 1 (car atts)) target)
          (setq found (list (nth 3 (car atts))
                            (nth 4 (car atts))
                            (nth 5 (car atts))
                            (nth 6 (car atts))
                            (nth 7 (car atts))))
        )
        (setq atts (cdr atts))
      )
      (if found found (list "" 0.0 1.0 (getvar "TEXTSTYLE") 0.0))
    )
  )
)

(defun tbp:atts-get-val (atts tag)
  (nth 0 (tbp:atts-get-info atts tag))
)

;; 使用缓存的 att-list 直接修改对应 ATTRIB（零额外 entnext 遍历），返回 'OK / 'LOCKED / 'MISSING
(defun tbp:set-attrib-from-cache (atts tag new-val new-h new-wfac
                                  / target matched updated att-ent ed new-ed has41)
  (if (or (null tag) (= tag "") (null atts))
    'MISSING
    (progn
      (setq target  (strcase tag)
            matched nil
            updated nil)
      (foreach item atts
        (if (= (nth 1 item) target)
          (progn
            (setq matched T
                  att-ent (nth 0 item)
                  ed      (entget att-ent)
                  has41   (not (null (assoc 41 ed)))
                  new-ed  (mapcar
                            '(lambda (pair)
                               (cond
                                 ((and new-val (= (car pair) 1))
                                  (cons 1 new-val))
                                 ((and new-h (> new-h 0.0) (= (car pair) 40))
                                  (cons 40 (float new-h)))
                                 ((and new-wfac (> new-wfac 0.0) (= (car pair) 41))
                                  (cons 41 (float new-wfac)))
                                 (T pair)
                               )
                             )
                            ed
                          ))
            (if (and new-wfac (> new-wfac 0.0) (not has41))
              (setq new-ed (append new-ed (list (cons 41 (float new-wfac)))))
            )
            (if (entmod new-ed)
              (setq updated T)
            )
          )
        )
      )
      (cond
        (updated 'OK)
        (matched 'LOCKED)
        (T       'MISSING)
      )
    )
  )
)

;; 2D 点变换（先减块基点，再缩放、旋转、平移）
(defun tbp:xform-pt2d (pt base sx sy rot ins / lx ly px py c s rx ry)
  (setq lx (- (car pt) (car base))
        ly (- (cadr pt) (cadr base))
        px (* lx sx)
        py (* ly sy)
        c  (cos rot)
        s  (sin rot)
        rx (- (* px c) (* py s))
        ry (+ (* px s) (* py c)))
  (list (+ rx (car ins)) (+ ry (cadr ins)))
)

;; 合并点到 bbox: (minx maxx miny maxy)
(defun tbp:bbox-add-pt (bb x y)
  (if (null bb)
    (list x x y y)
    (list (min (nth 0 bb) x)
          (max (nth 1 bb) x)
          (min (nth 2 bb) y)
          (max (nth 3 bb) y))
  )
)

;; 递归计算块定义的局部外框 (minx maxx miny maxy)，并按块名缓存加速
(defun tbp:block-def-local-bbox (bname depth include-text-p
                                 / ckey cached tbl e eed etype bb sub-name sub-tbl sub-base
                                   sub-bb p r ins sx sy rot c4 vtx ved vtype)
  (if (or (null bname) (> depth 6))
    nil
    (progn
      (setq ckey   (cons (strcase bname) (if include-text-p 1 0))
            cached (assoc ckey *TBP-BBOX-CACHE*))
      (if cached
        (cdr cached)
        (if (null (setq tbl (tblsearch "BLOCK" bname)))
          nil
          (progn
            (setq e  (cdr (assoc -2 tbl))
                  bb nil)
            (while e
              (setq eed   (entget e)
                    etype (cdr (assoc 0 eed)))
              (cond
                ((= etype "LINE")
                 (if (setq p (cdr (assoc 10 eed))) (setq bb (tbp:bbox-add-pt bb (car p) (cadr p))))
                 (if (setq p (cdr (assoc 11 eed))) (setq bb (tbp:bbox-add-pt bb (car p) (cadr p))))
                )
                ((= etype "LWPOLYLINE")
                 (foreach pair eed
                   (if (= (car pair) 10)
                     (setq bb (tbp:bbox-add-pt bb (car (cdr pair)) (cadr (cdr pair))))
                   )
                 )
                )
                ((= etype "POLYLINE")
                 (setq vtx (entnext e))
                 (while (and vtx
                             (setq ved (entget vtx))
                             (/= "SEQEND" (setq vtype (cdr (assoc 0 ved)))))
                   (if (and (= vtype "VERTEX") (setq p (cdr (assoc 10 ved))))
                     (setq bb (tbp:bbox-add-pt bb (car p) (cadr p)))
                   )
                   (setq vtx (entnext vtx))
                 )
                )
                ((or (= etype "CIRCLE") (= etype "ARC"))
                 (setq p (cdr (assoc 10 eed))
                       r (cdr (assoc 40 eed)))
                 (if (and p (numberp r))
                   (progn
                     (setq bb (tbp:bbox-add-pt bb (- (car p) r) (- (cadr p) r)))
                     (setq bb (tbp:bbox-add-pt bb (+ (car p) r) (+ (cadr p) r)))
                   )
                 )
                )
                ((or (= etype "SOLID") (= etype "TRACE") (= etype "3DFACE"))
                 (foreach code '(10 11 12 13)
                   (if (setq p (cdr (assoc code eed)))
                     (setq bb (tbp:bbox-add-pt bb (car p) (cadr p)))
                   )
                 )
                )
                ((= etype "INSERT")
                 (setq sub-name (cdr (assoc 2 eed))
                       sub-bb   (tbp:block-def-local-bbox sub-name (1+ depth) include-text-p))
                 (if sub-bb
                   (progn
                     (setq sub-tbl  (tblsearch "BLOCK" sub-name)
                           sub-base (if (and sub-tbl (assoc 10 sub-tbl))
                                      (cdr (assoc 10 sub-tbl))
                                      '(0.0 0.0 0.0))
                           ins (cdr (assoc 10 eed))
                           sx  (if (assoc 41 eed) (cdr (assoc 41 eed)) 1.0)
                           sy  (if (assoc 42 eed) (cdr (assoc 42 eed)) 1.0)
                           rot (if (assoc 50 eed) (cdr (assoc 50 eed)) 0.0)
                           c4  (list (list (nth 0 sub-bb) (nth 2 sub-bb))
                                     (list (nth 1 sub-bb) (nth 2 sub-bb))
                                     (list (nth 1 sub-bb) (nth 3 sub-bb))
                                     (list (nth 0 sub-bb) (nth 3 sub-bb))))
                     (foreach pt c4
                       (setq p  (tbp:xform-pt2d pt sub-base sx sy rot ins)
                             bb (tbp:bbox-add-pt bb (car p) (cadr p)))
                     )
                   )
                 )
                )
                ((and include-text-p (member etype '("TEXT" "MTEXT" "ATTDEF")))
                 (if (setq p (cdr (assoc 10 eed))) (setq bb (tbp:bbox-add-pt bb (car p) (cadr p))))
                 (if (setq p (cdr (assoc 11 eed))) (setq bb (tbp:bbox-add-pt bb (car p) (cadr p))))
                )
              )
              (setq e (entnext e))
            )
            (setq *TBP-BBOX-CACHE* (cons (cons ckey bb) *TBP-BBOX-CACHE*))
            bb
          )
        )
      )
    )
  )
)

;; 计算图框 INSERT 在当前 UCS 下的精确外框: (list umin-pt umax-pt) 或 nil
;; 优先使用按块名缓存的几何外框（忽略突出文字防打印偏移），若为空则用 ActiveX vla-GetBoundingBox 兜底
(defun tbp:get-block-bbox-ucs (blk-ent / ed bname tbl base ins sx sy rot norm lbb c4 ubb pt ocs wcs ucs vobj pmin pmax)
  (setq ed    (entget blk-ent)
        bname (cdr (assoc 2 ed))
        ins   (cdr (assoc 10 ed))
        sx    (if (assoc 41 ed) (cdr (assoc 41 ed)) 1.0)
        sy    (if (assoc 42 ed) (cdr (assoc 42 ed)) 1.0)
        rot   (if (assoc 50 ed) (cdr (assoc 50 ed)) 0.0)
        norm  (if (assoc 210 ed) (cdr (assoc 210 ed)) '(0.0 0.0 1.0))
        tbl   (if bname (tblsearch "BLOCK" bname) nil)
        base  (if (and tbl (assoc 10 tbl)) (cdr (assoc 10 tbl)) '(0.0 0.0 0.0))
        lbb   (tbp:block-def-local-bbox bname 0 nil))
  (if lbb
    (progn
      (setq c4  (list (list (nth 0 lbb) (nth 2 lbb))
                      (list (nth 1 lbb) (nth 2 lbb))
                      (list (nth 1 lbb) (nth 3 lbb))
                      (list (nth 0 lbb) (nth 3 lbb)))
            ubb nil)
      (foreach pt c4
        (setq ocs (tbp:xform-pt2d pt base sx sy rot ins)
              wcs (trans (list (car ocs) (cadr ocs) (if (caddr ins) (caddr ins) 0.0)) norm 0)
              ucs (trans wcs 0 1)
              ubb (tbp:bbox-add-pt ubb (car ucs) (cadr ucs)))
      )
      (list (list (nth 0 ubb) (nth 2 ubb) 0.0)
            (list (nth 1 ubb) (nth 3 ubb) 0.0))
    )
    ;; 兜底：ActiveX GetBoundingBox（兼容仅含样条/填充/特殊图元的图框块）
    (progn
      (setq vobj (vlax-ename->vla-object blk-ent))
      (if (and vobj
               (not (vl-catch-all-error-p
                      (vl-catch-all-apply 'vla-GetBoundingBox (list vobj 'pmin 'pmax)))))
        (progn
          (setq pmin (trans (vlax-safearray->list pmin) 0 1)
                pmax (trans (vlax-safearray->list pmax) 0 1))
          (list (list (min (car pmin) (car pmax)) (min (cadr pmin) (cadr pmax)) 0.0)
                (list (max (car pmin) (car pmax)) (max (cadr pmin) (cadr pmax)) 0.0))
        )
        nil
      )
    )
  )
)

;; 计算图框外框在 WCS 下的边界（用于 vla-ZoomWindow 快速精准定位）
(defun tbp:get-block-bbox-wcs (blk-ent / ubb p1 p2)
  (setq ubb (tbp:get-block-bbox-ucs blk-ent))
  (if ubb
    (progn
      (setq p1 (trans (car ubb) 1 0)
            p2 (trans (cadr ubb) 1 0))
      (list (list (min (car p1) (car p2)) (min (cadr p1) (cadr p2)) 0.0)
            (list (max (car p1) (car p2)) (max (cadr p1) (cadr p2)) 0.0))
    )
    nil
  )
)

;; 估算单个图框尺寸以获得比例自适应的行列归类容差
(defun tbp:estimate-single-block-tol (blk-ent / bb w h)
  (setq bb (tbp:get-block-bbox-ucs blk-ent))
  (if bb
    (progn
      (setq w (abs (- (car (cadr bb)) (car (car bb))))
            h (abs (- (cadr (cadr bb)) (cadr (car bb)))))
      (cond
        ((and (> w 0.0) (> h 0.0)) (* 0.25 (min w h)))
        ((> w 0.0) (* 0.25 w))
        ((> h 0.0) (* 0.25 h))
        (T 0.0)
      )
    )
    0.0
  )
)

(defun tbp:estimate-block-tol (blk-list / tol cur)
  (setq tol 0.0 cur blk-list)
  (while (and cur (<= tol 0.0))
    (setq tol (tbp:estimate-single-block-tol (car cur))
          cur (cdr cur))
  )
  tol
)

;; 高速空间排序（采用原生 C 级 vl-sort）
;; mode = "R" 先行后列(左上->右下) | "C" 先列后行(左上->右下)
(defun tbp:sort-blocks (blk-list mode / tol items sorted groups cur-group anchor-coord res)
  (if (<= (length blk-list) 1)
    blk-list
    (progn
      (setq tol (tbp:estimate-block-tol blk-list))
      (setq items
        (mapcar
          '(lambda (e / pt)
             (setq pt (cdr (assoc 10 (entget e))))
             (list e (car pt) (cadr pt))
           )
          blk-list
        )
      )
      (if (= mode "R")
        (progn
          (setq sorted       (vl-sort items '(lambda (a b) (> (nth 2 a) (nth 2 b))))
                groups       nil
                cur-group    (list (car sorted))
                anchor-coord (nth 2 (car sorted)))
          (foreach it (cdr sorted)
            (if (<= (abs (- (nth 2 it) anchor-coord)) tol)
              (setq cur-group (cons it cur-group))
              (setq groups       (cons (vl-sort cur-group '(lambda (a b) (< (nth 1 a) (nth 1 b)))) groups)
                    cur-group    (list it)
                    anchor-coord (nth 2 it))
            )
          )
          (setq groups (cons (vl-sort cur-group '(lambda (a b) (< (nth 1 a) (nth 1 b)))) groups))
        )
        (progn
          (setq sorted       (vl-sort items '(lambda (a b) (< (nth 1 a) (nth 1 b))))
                groups       nil
                cur-group    (list (car sorted))
                anchor-coord (nth 1 (car sorted)))
          (foreach it (cdr sorted)
            (if (<= (abs (- (nth 1 it) anchor-coord)) tol)
              (setq cur-group (cons it cur-group))
              (setq groups       (cons (vl-sort cur-group '(lambda (a b) (> (nth 2 a) (nth 2 b)))) groups)
                    cur-group    (list it)
                    anchor-coord (nth 1 it))
            )
          )
          (setq groups (cons (vl-sort cur-group '(lambda (a b) (> (nth 2 a) (nth 2 b)))) groups))
        )
      )
      (setq res nil)
      (foreach grp (reverse groups)
        (foreach it grp
          (setq res (cons (nth 0 it) res))
        )
      )
      (reverse res)
    )
  )
)

(defun tbp:select-by-pick (/ blk-list done sel ent)
  (setq blk-list nil done nil *tbp-hl-list* nil)
  (princ "\n请按顺序逐个点选图框块 (回车/右键结束选择):")
  (while (not done)
    (setq sel (entsel (strcat "\n点选第 " (itoa (1+ (length blk-list))) " 个图框块 (回车结束): ")))
    (cond
      ((null sel) (setq done T))
      (T
       (setq ent (car sel))
       (cond
         ((not (tbp:has-attribs-p ent))
          (princ "\n  [提示] 所选对象不是带属性的图框块，已忽略。")
         )
         ((member ent blk-list)
          (princ "\n  [提示] 该图框块已选过，已忽略。")
         )
         (T
          (setq blk-list (cons ent blk-list)
                *tbp-hl-list* blk-list)
          (redraw ent 3)
          (princ (strcat " -> 已选第 " (itoa (length blk-list)) " 个。"))
         )
       )
      )
    )
  )
  (foreach e blk-list (redraw e 4))
  (setq *tbp-hl-list* nil)
  (reverse blk-list)
)

(defun tbp:select-by-box (/ ss i n blk-list sort-mode)
  (princ "\n请框选需要批量获取的图框块 (自动过滤带属性的块): ")
  (setq ss (ssget '((0 . "INSERT") (66 . 1))))
  (if (not ss)
    nil
    (progn
      (setq n (sslength ss)
            i 0
            blk-list nil)
      (while (< i n)
        (setq blk-list (cons (ssname ss i) blk-list)
              i (1+ i))
      )
      (setq blk-list (reverse blk-list))
      (princ (strcat "\n共获取到 " (itoa n) " 个图框块。"))
      (if (> n 1)
        (progn
          (initget "R C")
          (setq sort-mode (getkword "\n初始排序方式 [先行后列-左上到右下(R)/先列后行-左上到右下(C)] <R>: "))
          (if (null sort-mode) (setq sort-mode "R"))
          (tbp:sort-blocks blk-list sort-mode)
        )
        blk-list
      )
    )
  )
)

(defun tbp:select-blocks (/ sel-mode)
  (initget "B P")
  (setq sel-mode (getkword "\n获取图框方式 [框选排序(B)/逐个点选(P)] <B>: "))
  (if (null sel-mode) (setq sel-mode "B"))
  (if (= sel-mode "P")
    (tbp:select-by-pick)
    (tbp:select-by-box)
  )
)

;; 查找默认属性标记在 popup 列表中的索引 (0 表示 "(不修改)", 1..N 对应 tags)
(defun tbp:find-tag-popup-idx (tags candidates exclude-idxs / found cand-up i)
  (setq found 0)
  (while (and candidates (= found 0))
    (setq cand-up (strcase (car candidates))
          i 1)
    (foreach tag tags
      (if (and (= found 0)
               (not (member i exclude-idxs))
               (= (strcase tag) cand-up))
        (setq found i)
      )
      (setq i (1+ i))
    )
    (setq candidates (cdr candidates))
  )
  found
)


;;; ============================================================================
;;; ActiveX 本机打印设备、纸张列表与打印样式动态枚举 (Windows 11 / AutoCAD 2020)
;;; ============================================================================

;; 去重并按优先项置顶整理字符串列表
(defun tbp:prioritize-list (src preferred / res seen-up it up)
  (setq res nil seen-up nil)
  (foreach it preferred
    (if (and it (/= (tbp:trim it) ""))
      (progn
        (setq up (strcase it))
        (if (and (not (member up seen-up))
                 (vl-some '(lambda (x) (= (strcase x) up)) src))
          (setq res (cons it res) seen-up (cons up seen-up))
        )
      )
    )
  )
  (foreach it src
    (if (and it (/= (tbp:trim it) ""))
      (progn
        (setq up (strcase it))
        (if (not (member up seen-up))
          (setq res (cons it res) seen-up (cons up seen-up))
        )
      )
    )
  )
  (reverse res)
)

;; 读取本机已安装的真实打印机/PC3 设备列表（PDF PC3 置顶，末尾附自定义项）
(defun tbp:enum-plot-devices (lay-obj / raw devs valid it up pc3s others)
  (setq devs nil)
  (if lay-obj
    (progn
      (vl-catch-all-apply 'vla-RefreshPlotDeviceInfo (list lay-obj))
      (setq raw (vl-catch-all-apply 'vla-GetPlotDeviceNames (list lay-obj)))
      (if (and raw (not (vl-catch-all-error-p raw)))
        (setq devs (vl-catch-all-apply 'vlax-safearray->list (list (vlax-variant-value raw))))
      )
      (if (or (null devs) (vl-catch-all-error-p devs))
        (setq devs nil)
      )
    )
  )
  (setq pc3s nil others nil)
  (foreach it devs
    (setq it (tbp:trim it)
          up (strcase it))
    (if (and (/= it "") (/= up "NONE") (/= it "无"))
      (if (tbp:ends-with-ci it ".PC3")
        (setq pc3s (cons it pc3s))
        (setq others (cons it others))
      )
    )
  )
  (setq valid (append (reverse pc3s) (reverse others)))
  (if valid
    (setq valid (tbp:prioritize-list valid *TBP-PLT-DEV-FALLBACK*))
    (setq valid *TBP-PLT-DEV-FALLBACK*)
  )
  (append valid (list "(自定义设备名)"))
)

;; 读取本机真实 CTB/STB 打印样式表列表
(defun tbp:enum-plot-styles (lay-obj / raw styles valid it up)
  (setq styles nil)
  (if lay-obj
    (progn
      (setq raw (vl-catch-all-apply 'vla-GetPlotStyleTableNames (list lay-obj)))
      (if (and raw (not (vl-catch-all-error-p raw)))
        (setq styles (vl-catch-all-apply 'vlax-safearray->list (list (vlax-variant-value raw))))
      )
      (if (or (null styles) (vl-catch-all-error-p styles))
        (setq styles nil)
      )
    )
  )
  (setq valid nil)
  (foreach it styles
    (setq it (tbp:trim it)
          up (strcase it))
    (if (and (/= it "") (/= up "NONE") (/= it "无"))
      (setq valid (cons it valid))
    )
  )
  (setq valid (reverse valid))
  (if valid
    (setq valid (tbp:prioritize-list valid *TBP-PLT-CTB-FALLBACK*))
    (setq valid *TBP-PLT-CTB-FALLBACK*)
  )
  (append valid (list "无(.)" "(自定义样式)"))
)

;; 读取指定输出设备真实支持的本地化纸张列表（带会话缓存，切换秒级响应）
(defun tbp:enum-device-media (lay-obj dev / dev-up cached old-cfg set-res raw cnames
                                          loc-name all-media iso-fb iso-std rest seen-up up result)
  (setq dev    (tbp:trim dev)
        dev-up (strcase dev)
        cached (if (/= dev "") (assoc dev-up *TBP-DEV-MEDIA-CACHE*) nil))
  (if cached
    (cdr cached)
    (progn
      (setq all-media nil)
      (if (and lay-obj (/= dev ""))
        (progn
          (setq old-cfg (vl-catch-all-apply 'vla-get-ConfigName (list lay-obj))
                set-res (vl-catch-all-apply 'vla-put-ConfigName (list lay-obj dev)))
          (if (not (vl-catch-all-error-p set-res))
            (progn
              (vl-catch-all-apply 'vla-RefreshPlotDeviceInfo (list lay-obj))
              (setq raw (vl-catch-all-apply 'vla-GetCanonicalMediaNames (list lay-obj)))
              (if (and raw (not (vl-catch-all-error-p raw)))
                (progn
                  (setq cnames (vl-catch-all-apply 'vlax-safearray->list (list (vlax-variant-value raw))))
                  (if (and cnames (not (vl-catch-all-error-p cnames)))
                    (foreach cn cnames
                      (setq loc-name (vl-catch-all-apply 'vla-GetLocaleMediaName (list lay-obj cn)))
                      (if (and loc-name (not (vl-catch-all-error-p loc-name)) (= (type loc-name) 'STR) (/= (tbp:trim loc-name) ""))
                        (setq all-media (cons (tbp:trim loc-name) all-media))
                        (if (and (= (type cn) 'STR) (/= (tbp:trim cn) ""))
                          (setq all-media (cons (tbp:trim cn) all-media))
                        )
                      )
                    )
                  )
                )
              )
              ;; 立即还原原始布局设备配置，确保不污染原图纸
              (if (and old-cfg (not (vl-catch-all-error-p old-cfg)))
                (vl-catch-all-apply 'vla-put-ConfigName (list lay-obj old-cfg))
              )
            )
          )
        )
      )
      (setq all-media (reverse all-media))
      (if all-media
        (progn
          ;; 将常用 ISO 满幅与 ISO 标准 A0~A4 纸张置顶，其余纸张紧随其后并去重
          (setq iso-fb nil iso-std nil rest nil seen-up nil)
          (foreach m all-media
            (setq up (strcase m))
            (if (not (member up seen-up))
              (progn
                (setq seen-up (cons up seen-up))
                (cond
                  ((and (or (vl-string-search "ISO" up) (vl-string-search "A0" up) (vl-string-search "A1" up)
                            (vl-string-search "A2" up)  (vl-string-search "A3" up) (vl-string-search "A4" up))
                        (or (vl-string-search "FULL BLEED" up) (vl-string-search "满幅" m)))
                   (setq iso-fb (cons m iso-fb)))
                  ((and (vl-string-search "ISO" up)
                        (or (vl-string-search "A0" up) (vl-string-search "A1" up)
                            (vl-string-search "A2" up) (vl-string-search "A3" up) (vl-string-search "A4" up)))
                   (setq iso-std (cons m iso-std)))
                  (T
                   (setq rest (cons m rest)))
                )
              )
            )
          )
          (setq result (append (reverse iso-fb) (reverse iso-std) (reverse rest)))
          (setq *TBP-DEV-MEDIA-CACHE* (cons (cons dev-up result) *TBP-DEV-MEDIA-CACHE*))
          result
        )
        *TBP-PLT-PAPER-FALLBACK*
      )
    )
  )
)


;;; ============================================================================
;;; 批量打印辅助函数（Windows 11 高速同步 -PLOT + 智能真实纸张匹配）
;;; ============================================================================

;; 从图纸规格字符串识别标准图幅代码 ("A0".."A4")，未识别返回 nil
(defun tbp:size-code-from-str (size-str / up)
  (setq up (strcase (tbp:trim size-str)))
  (cond
    ((vl-string-search "A0" up) "A0")
    ((vl-string-search "A1" up) "A1")
    ((vl-string-search "A2" up) "A2")
    ((vl-string-search "A3" up) "A3")
    ((vl-string-search "A4" up) "A4")
    (T nil)
  )
)

;; 精确判断纸张名中是否包含独立图幅标记（避免 "A1" 误匹配 "A10"）
(defun tbp:media-has-code-p (media-name code / up pos after-idx next-ch)
  (setq up  (strcase media-name)
        pos (vl-string-search code up))
  (if (null pos)
    nil
    (progn
      (setq after-idx (+ pos (strlen code) 1))
      (if (> after-idx (strlen up))
        T
        (progn
          (setq next-ch (substr up after-idx 1))
          (not (tbp:is-digit next-ch))
        )
      )
    )
  )
)

;; 给定图纸规格、默认纸张和当前设备真实纸张列表，返回 (list primary-paper alt-paper)
(defun tbp:match-paper-smart (size-str default-paper media-list
                              / code def-up want-fb want-mm best1 best2 best3 best4 alt
                                m up is-iso is-fb pref-dim)
  (setq code    (tbp:size-code-from-str size-str)
        def-up  (strcase (tbp:trim default-paper))
        want-fb (or (not (null (vl-string-search "FULL BLEED" def-up)))
                    (not (null (vl-string-search "满幅" default-paper))))
        want-mm (if (vl-string-search "毫米" default-paper) "毫米" "MM"))
  (if (null code)
    (list default-paper nil)
    (progn
      ;; 优先倾向的常见尺寸关键字（用于横向纸张优先）
      (setq pref-dim
        (cond
          ((= code "A0") "841")
          ((= code "A1") "841.00 X 594")
          ((= code "A2") "594.00 X 420")
          ((= code "A3") "420.00 X 297")
          ((= code "A4") "297.00 X 210")
          (T "")
        )
      )
      (setq best1 nil best2 nil best3 nil best4 nil alt nil)
      (foreach m media-list
        (if (and (/= m "(自定义纸张名)") (tbp:media-has-code-p m code))
          (progn
            (setq up     (strcase m)
                  is-iso (not (null (vl-string-search "ISO" up)))
                  is-fb  (or (not (null (vl-string-search "FULL BLEED" up)))
                             (not (null (vl-string-search "满幅" m)))))
            (cond
              ((and is-iso (= is-fb want-fb) (/= pref-dim "") (vl-string-search pref-dim up))
               (if (null best1) (setq best1 m) (if (null alt) (setq alt m))))
              ((and is-iso (= is-fb want-fb))
               (if (null best2) (setq best2 m) (if (null alt) (setq alt m))))
              ((= is-fb want-fb)
               (if (null best3) (setq best3 m) (if (null alt) (setq alt m))))
              (T
               (if (null best4) (setq best4 m) (if (null alt) (setq alt m))))
            )
          )
        )
      )
      (cond
        (best1 (list best1 (if (and best2 (/= best2 best1)) best2 alt)))
        (best2 (list best2 (if (and best3 (/= best3 best2)) best3 alt)))
        (best3 (list best3 (if (and best4 (/= best4 best3)) best4 alt)))
        (best4 (list best4 alt))
        ;; 若未能从设备列表中匹配，按当前默认纸张单位(MM/毫米)构造标准回退名
        (T
         (cond
           ((= code "A0")
            (list (strcat (if want-fb "ISO full bleed A0 (841.00 x 1189.00 " "ISO A0 (841.00 x 1189.00 ") want-mm ")")
                  (strcat (if want-fb "ISO full bleed A0 (1189.00 x 841.00 " "ISO A0 (1189.00 x 841.00 ") want-mm ")")))
           ((= code "A1")
            (list (strcat (if want-fb "ISO full bleed A1 (841.00 x 594.00 "  "ISO A1 (841.00 x 594.00 ")  want-mm ")")
                  (strcat (if want-fb "ISO full bleed A1 (594.00 x 841.00 "  "ISO A1 (594.00 x 841.00 ")  want-mm ")")))
           ((= code "A2")
            (list (strcat (if want-fb "ISO full bleed A2 (594.00 x 420.00 "  "ISO A2 (594.00 x 420.00 ")  want-mm ")")
                  (strcat (if want-fb "ISO full bleed A2 (420.00 x 594.00 "  "ISO A2 (420.00 x 594.00 ")  want-mm ")")))
           ((= code "A3")
            (list (strcat (if want-fb "ISO full bleed A3 (420.00 x 297.00 "  "ISO A3 (420.00 x 297.00 ")  want-mm ")")
                  (strcat (if want-fb "ISO full bleed A3 (297.00 x 420.00 "  "ISO A3 (297.00 x 420.00 ")  want-mm ")")))
           ((= code "A4")
            (list (strcat (if want-fb "ISO full bleed A4 (297.00 x 210.00 "  "ISO A4 (297.00 x 210.00 ")  want-mm ")")
                  (strcat (if want-fb "ISO full bleed A4 (210.00 x 297.00 "  "ISO A4 (210.00 x 297.00 ")  want-mm ")")))
           (T (list default-paper nil))
         )
        )
      )
    )
  )
)

;; 构造 Windows PDF 完整路径（同批防重名；允许覆盖时先删除旧文件，若旧文件被阅读器占用则自动顺延防卡死）
(defun tbp:resolve-pdf-path (out-dir base-name overwrite-p used-paths-up / dir k cand cand-up ok)
  (setq dir       (tbp:strip-trailing-slash out-dir)
        base-name (tbp:sanitize-filename base-name))
  (if (= base-name "") (setq base-name "Sheet"))
  (setq k 1 ok nil cand "")
  (while (not ok)
    (setq cand (tbp:path-join dir
                 (if (= k 1)
                   (strcat base-name ".pdf")
                   (strcat base-name "_" (itoa k) ".pdf")))
          cand-up (strcase cand))
    (cond
      ((member cand-up used-paths-up)
       (setq k (1+ k))
      )
      ((findfile cand)
       (if overwrite-p
         (vl-file-delete cand)
       )
       (if (findfile cand)
         (setq k (1+ k))
         (setq ok T)
       )
      )
      (T
       (setq ok T)
      )
    )
  )
  cand
)

;; 根据命名规则生成 PDF 基础文件名
(defun tbp:make-pdf-basename (rule idx no-val name-val / idx-s n1 n2 raw)
  (setq idx-s (tbp:pad-int (1+ idx) 2)
        n1    (tbp:sanitize-filename no-val)
        n2    (tbp:sanitize-filename name-val))
  (setq raw
    (cond
      ((= rule 0)
       (cond
         ((and (/= n1 "") (/= n2 "")) (strcat idx-s "_" n1 "_" n2))
         ((/= n1 "")                  (strcat idx-s "_" n1))
         ((/= n2 "")                  (strcat idx-s "_" n2))
         (T                           (strcat "Sheet_" idx-s))
       )
      )
      ((= rule 1)
       (cond
         ((and (/= n1 "") (/= n2 "")) (strcat n1 "_" n2))
         ((/= n1 "")                  n1)
         ((/= n2 "")                  n2)
         (T                           (strcat "Sheet_" idx-s))
       )
      )
      ((= rule 2) (if (/= n1 "") n1 (strcat "Sheet_" idx-s)))
      ((= rule 3) (if (/= n2 "") n2 (strcat "Sheet_" idx-s)))
      (T          (strcat "Sheet_" idx-s))
    )
  )
  (tbp:sanitize-filename raw)
)

;; 同步执行一次完整的 _.-PLOT 命令 (AutoCAD 2020 原生 command-s)
(defun tbp:exec-plot-sync (layout dev paper orient umin umax scale-str
                           use-ctb-p ctb-str lw-s is-model is-pdf pdf-path)
  (cond
    ((and use-ctb-p is-model is-pdf)
     (command-s "_.-PLOT" "Y" layout dev paper "M" orient "N" "W" "_non" umin "_non" umax scale-str "C" "Y" ctb-str lw-s "A" pdf-path "N" "Y"))
    ((and use-ctb-p is-model (not is-pdf))
     (command-s "_.-PLOT" "Y" layout dev paper "M" orient "N" "W" "_non" umin "_non" umax scale-str "C" "Y" ctb-str lw-s "A" "N" "N" "Y"))
    ((and (not use-ctb-p) is-model is-pdf)
     (command-s "_.-PLOT" "Y" layout dev paper "M" orient "N" "W" "_non" umin "_non" umax scale-str "C" "N" lw-s "A" pdf-path "N" "Y"))
    ((and (not use-ctb-p) is-model (not is-pdf))
     (command-s "_.-PLOT" "Y" layout dev paper "M" orient "N" "W" "_non" umin "_non" umax scale-str "C" "N" lw-s "A" "N" "N" "Y"))
    ((and use-ctb-p (not is-model) is-pdf)
     (command-s "_.-PLOT" "Y" layout dev paper "M" orient "N" "W" "_non" umin "_non" umax scale-str "C" "Y" ctb-str lw-s "N" "N" "N" pdf-path "N" "Y"))
    ((and use-ctb-p (not is-model) (not is-pdf))
     (command-s "_.-PLOT" "Y" layout dev paper "M" orient "N" "W" "_non" umin "_non" umax scale-str "C" "Y" ctb-str lw-s "N" "N" "N" "N" "N" "Y"))
    ((and (not use-ctb-p) (not is-model) is-pdf)
     (command-s "_.-PLOT" "Y" layout dev paper "M" orient "N" "W" "_non" umin "_non" umax scale-str "C" "N" lw-s "N" "N" "N" pdf-path "N" "Y"))
    (T
     (command-s "_.-PLOT" "Y" layout dev paper "M" orient "N" "W" "_non" umin "_non" umax scale-str "C" "N" lw-s "N" "N" "N" "N" "N" "Y"))
  )
)

;; 安全执行单次指定纸张打印（前台同步模式 BACKGROUNDPLOT=0 下零冗余延时）
(defun tbp:try-plot-with-paper (layout dev paper orient umin umax scale-str
                                use-ctb-p ctb-str lw-s is-model is-pdf pdf-path
                                / call-res wait-i)
  (setq call-res
    (vl-catch-all-apply 'tbp:exec-plot-sync
      (list layout dev paper orient umin umax scale-str
            use-ctb-p ctb-str lw-s is-model is-pdf pdf-path)))
  (if (> (getvar "CMDACTIVE") 0)
    (progn
      (while (> (getvar "CMDACTIVE") 0) (command))
      (list nil "命令参数未匹配（请检查设备名/纸张名/样式表是否有效）")
    )
    (if (vl-catch-all-error-p call-res)
      (list nil (vl-catch-all-error-message call-res))
      (if is-pdf
        (progn
          ;; Windows 前台打印通常立即落盘；若遇杀毒软件短暂占用最多轻等 2x100ms
          (setq wait-i 0)
          (while (and (< wait-i 2) (null (findfile pdf-path)))
            (command-s "_.DELAY" 100)
            (setq wait-i (1+ wait-i))
          )
          (if (findfile pdf-path)
            (list T pdf-path)
            (list nil "未生成目标 PDF（请检查纸张名称或输出目录权限）")
          )
        )
        (list T (strcat "已发送至 " dev))
      )
    )
  )
)

;; 执行单个图框块的 -PLOT 打印（基于本机真实纸张列表匹配，失败时自动尝试备用纸张）
(defun tbp:plot-single-block (blk size-val plt-mode dev default-paper auto-paper-p
                              orient-mode scale-str ctb-str use-lw-p pdf-path media-list
                              / bb umin umax bw bh orient matched paper alt-paper layout
                                is-model is-pdf use-ctb-p lw-s r1 r2)
  (setq bb (tbp:get-block-bbox-ucs blk))
  (if (null bb)
    (list nil default-paper "无法计算图框外框坐标")
    (progn
      (setq umin (car bb)
            umax (cadr bb)
            bw   (abs (- (car umax) (car umin)))
            bh   (abs (- (cadr umax) (cadr umin))))
      (if (or (<= bw 1e-6) (<= bh 1e-6))
        (list nil default-paper "图框外框尺寸为零")
        (progn
          (setq orient
            (cond
              ((= orient-mode 1) "L")
              ((= orient-mode 2) "P")
              (T (if (>= bw bh) "L" "P"))
            )
          )
          (if auto-paper-p
            (setq matched   (tbp:match-paper-smart size-val default-paper media-list)
                  paper     (nth 0 matched)
                  alt-paper (nth 1 matched))
            (setq paper     default-paper
                  alt-paper nil)
          )
          (setq is-model  (= (getvar "TILEMODE") 1)
                is-pdf    (= plt-mode 0)
                layout    (if is-model "Model" (getvar "CTAB"))
                ctb-str   (tbp:trim ctb-str)
                use-ctb-p (not (or (= ctb-str "") (= ctb-str ".") (= ctb-str "无(.)")
                                   (= (strcase ctb-str) "NONE")))
                lw-s      (if use-lw-p "Y" "N")
                scale-str (if (= (tbp:trim scale-str) "") "F" (tbp:trim scale-str)))

          (setq r1 (tbp:try-plot-with-paper
                     layout dev paper orient umin umax scale-str
                     use-ctb-p ctb-str lw-s is-model is-pdf pdf-path))
          (if (nth 0 r1)
            (list T paper (nth 1 r1))
            (if (and alt-paper (/= alt-paper paper))
              (progn
                (princ (strcat "\n    [重试] 尝试备用纸张名: " alt-paper))
                (setq r2 (tbp:try-plot-with-paper
                           layout dev alt-paper orient umin umax scale-str
                           use-ctb-p ctb-str lw-s is-model is-pdf pdf-path))
                (if (nth 0 r2)
                  (list T alt-paper (nth 1 r2))
                  (list nil paper (nth 1 r1))
                )
              )
              (list nil paper (nth 1 r1))
            )
          )
        )
      )
    )
  )
)


;;; ============================================================================
;;; 打印配置持久化保存与读取 (%APPDATA%\BatchTitleBlockPanel\plot.cfg)
;;; ============================================================================

(defun tbp:get-plot-cfg-path (/ appdata cfg-dir tmp)
  (setq appdata (getenv "APPDATA"))
  (if (and appdata (/= (tbp:trim appdata) ""))
    (progn
      (setq cfg-dir (tbp:path-join appdata "BatchTitleBlockPanel"))
      (if (tbp:ensure-dir cfg-dir)
        (tbp:path-join cfg-dir "plot.cfg")
        (tbp:path-join (getvar "TEMPPREFIX") "BatchTitleBlockPanel_plot.cfg")
      )
    )
    (progn
      (setq tmp (getvar "TEMPPREFIX"))
      (if (and tmp (/= (tbp:trim tmp) ""))
        (tbp:path-join tmp "BatchTitleBlockPanel_plot.cfg")
        "C:\\Temp\\BatchTitleBlockPanel_plot.cfg"
      )
    )
  )
)

(defun tbp:save-plot-cfg (cfg-alist / path fp pair)
  (setq path (tbp:get-plot-cfg-path)
        fp   (open path "w"))
  (if (null fp)
    nil
    (progn
      (write-line "(setq *TBP-LOADED-PLOT-CFG* '(" fp)
      (foreach pair cfg-alist
        (princ "  " fp)
        (prin1 pair fp)
        (write-line "" fp)
      )
      (write-line "))" fp)
      (close fp)
      path
    )
  )
)

(defun tbp:load-plot-cfg (/ path)
  (setq path (findfile (tbp:get-plot-cfg-path)))
  (if (null path)
    nil
    (progn
      (setq *TBP-LOADED-PLOT-CFG* nil)
      (vl-catch-all-apply 'load (list path nil))
      (if (and *TBP-LOADED-PLOT-CFG* (listp *TBP-LOADED-PLOT-CFG*))
        *TBP-LOADED-PLOT-CFG*
        nil
      )
    )
  )
)


;;; ============================================================================
;;; Windows 11 专属 PDF 3 档字体防乱码引擎（打印后/异常时自动还原）
;;;   mode = 0: 保留 CAD 原字体（仅设 PDFSHX=0，绝不修改任何 STYLE，仅输出诊断）
;;;   mode = 1: 仅修复缺失字体（Win11 本机已有字体不动，缺失按原风格匹配 Win11 字体/SHX）
;;;   mode = 2: 强制转 SHX 矢量（乱码兜底，全部高风险样式临时转 SHX 矢量输出）
;;; ============================================================================

(defun tbp:safe-setvar (vname val / cur res)
  (setq cur (getvar vname))
  (if (not (null cur))
    (progn
      (setq res (vl-catch-all-apply 'setvar (list vname val)))
      (if (vl-catch-all-error-p res) nil cur)
    )
    nil
  )
)

;; 获取 Windows 11 系统字体与用户字体目录列表
(defun tbp:win-font-dirs (/ win-dir local-app dirs d)
  (setq win-dir   (getenv "WINDIR")
        local-app (getenv "LOCALAPPDATA")
        dirs      nil)
  (if (and win-dir (/= (tbp:trim win-dir) ""))
    (setq dirs (cons (tbp:path-join win-dir "Fonts") dirs))
    (setq dirs (cons "C:\\Windows\\Fonts" dirs))
  )
  (if (and local-app (/= (tbp:trim local-app) ""))
    (progn
      (setq d (tbp:path-join local-app "Microsoft\\Windows\\Fonts"))
      (if (vl-file-directory-p d)
        (setq dirs (cons d dirs))
      )
    )
  )
  (reverse dirs)
)

;; 查找字体文件（同时检测 AutoCAD 支持路径与 Windows 11 系统字体目录）
(defun tbp:find-font-file (fname / trimmed found dirs d ext)
  (setq trimmed (tbp:trim fname)
        found   nil)
  (if (/= trimmed "")
    (progn
      (setq found (findfile trimmed))
      (if (null found)
        (progn
          (setq dirs (tbp:win-font-dirs))
          (while (and dirs (null found))
            (setq d (car dirs) dirs (cdr dirs))
            (setq found (findfile (tbp:path-join d trimmed)))
            (if (and (null found) (null (vl-string-search "." trimmed)))
              (foreach ext '(".ttf" ".ttc" ".otf" ".shx")
                (if (null found)
                  (setq found (findfile (tbp:path-join d (strcat trimmed ext))))
                )
              )
            )
          )
        )
      )
    )
  )
  found
)

(defun tbp:find-first-shx (names / found)
  (setq found nil)
  (while (and names (null found))
    (if (findfile (car names))
      (setq found (car names))
    )
    (setq names (cdr names))
  )
  found
)

;; 从 STYLE 实体 XDATA (-3 "ACAD") 中提取 TrueType 字体家族名
(defun tbp:get-style-ttf-family (ed / xd acad-xd item found)
  (setq xd    (cdr (assoc -3 ed))
        found "")
  (if xd
    (progn
      (setq acad-xd (cdr (assoc "ACAD" xd)))
      (foreach item acad-xd
        (if (and (= found "") (= (car item) 1000) (= (type (cdr item)) 'STR))
          (setq found (cdr item))
        )
      )
    )
  )
  found
)

;; 根据原字体风格就近匹配 Windows 11 原生中文字体: (family-name . file-name)
(defun tbp:win11-ttf-for-style (f3 fam / up)
  (setq up (strcase (strcat (if f3 f3 "") " " (if fam fam ""))))
  (cond
    ((or (vl-string-search "YAHEI" up) (vl-string-search "MSYH" up)
         (vl-string-search "PINGFANG" up) (vl-string-search "雅黑" up))
     (if (tbp:find-font-file "msyh.ttc")
       '("Microsoft YaHei" . "msyh.ttc")
       '("SimHei" . "simhei.ttf")))
    ((or (vl-string-search "HEI" up) (vl-string-search "黑" up))
     (if (tbp:find-font-file "simhei.ttf")
       '("SimHei" . "simhei.ttf")
       '("Microsoft YaHei" . "msyh.ttc")))
    ((or (vl-string-search "FANG" up) (vl-string-search "仿宋" up))
     (if (tbp:find-font-file "simfang.ttf")
       '("FangSong" . "simfang.ttf")
       '("SimSun" . "simsun.ttc")))
    ((or (vl-string-search "KAI" up) (vl-string-search "楷" up))
     (if (tbp:find-font-file "simkai.ttf")
       '("KaiTi" . "simkai.ttf")
       '("SimSun" . "simsun.ttc")))
    (T
     '("SimSun" . "simsun.ttc"))
  )
)

;; 判断 STYLE 是否在 Windows 11 + AutoCAD 2020 中缺失字体
(defun tbp:is-missing-font-style (f3 f4 fam / up is-win-native is-mac-only)
  (setq f3 (tbp:trim f3)
        f4 (tbp:trim f4)
        up (strcase (strcat f3 " " (if fam fam ""))))
  (cond
    ((= f3 "") T)
    ((tbp:ends-with-ci f3 ".SHX")
     (or (null (findfile f3))
         (and (/= f4 "") (null (findfile f4))))
    )
    (T
     ;; TrueType 字体判断：先检测字体文件是否在支持路径或 Win11 字体库中
     (if (tbp:find-font-file f3)
       nil
       (progn
         ;; 识别苹果系统常见专属字体名（在 Win11 中通常缺失）
         (setq is-mac-only nil)
         (foreach kw '("PINGFANG" "SONGTI" "STHEITI" "STKAITI" "STFANGSONG" "HEITI SC" "HIRAGINO")
           (if (vl-string-search kw up) (setq is-mac-only T))
         )
         ;; 识别 Windows 11 系统原生中英文字体家族名
         (setq is-win-native nil)
         (foreach kw '("SIMSUN" "NSIMSUN" "SIMHEI" "FANGSONG" "KAITI" "MSYH" "MICROSOFT YAHEI"
                       "ARIAL" "TIMES" "CALIBRI" "SEGOE" "TAHOMA" "CONSOLAS" "VERDANA"
                       "宋体" "新宋体" "黑体" "仿宋" "楷体" "微软雅黑")
           (if (vl-string-search kw up) (setq is-win-native T))
         )
         (cond
           (is-mac-only   T)
           (is-win-native nil)
           (T             T)
         )
       )
     )
    )
  )
)

;; 判断样式在模式 2（强制 SHX 矢量兜底）下是否需要临时替换
(defun tbp:is-risky-pdf-style (f3 f4 has-xdata)
  (setq f3 (tbp:trim f3)
        f4 (tbp:trim f4))
  (or has-xdata
      (= f3 "")
      (not (tbp:ends-with-ci f3 ".SHX"))
      (null (findfile f3))
      (and (/= f4 "") (null (findfile f4)))
  )
)

;; 打印前准备 Windows 11 PDF 字体环境，返回 (list old-pdfshx saved-style-list)
(defun tbp:prepare-pdf-fonts (doc mode / old-pdfshx big-shx asc-shx use-shx-p
                                         st sty-name flag sty-ent ed f3 f4 fam has-xd
                                         new-ed saved total-stys fixed-cnt has-acad
                                         is-shx-sty target-ttf)
  (setq old-pdfshx (tbp:safe-setvar "PDFSHX" 0)
        big-shx    (tbp:find-first-shx
                     '("gbcbig.shx" "hztxt.shx" "china.shx" "hzfs.shx"
                       "tssdchn.shx" "ht.shx" "fs.shx" "khz.shx" "hzdx.shx"
                       "bigfont.shx" "extfont2.shx"))
        asc-shx    (tbp:find-first-shx
                     '("simplex.shx" "txt.shx" "romans.shx" "gbenor.shx"
                       "tssdeng.shx" "isocp.shx"))
        use-shx-p  (and asc-shx big-shx)
        has-acad   (not (null (tblsearch "APPID" "ACAD")))
        saved      nil
        total-stys 0
        fixed-cnt  0)

  (princ (strcat "\n[PDF字体模式] "
                 (cond
                   ((= mode 0) "保留CAD原字体 (仅设 PDFSHX=0，不改动任何文字样式)")
                   ((= mode 1) "仅修复缺失字体 (保留Win11正常字体，缺失按同风格临时匹配)")
                   (T          "强制转SHX矢量 (乱码兜底，打印后自动还原)")
                 )))

  (setq st (tblnext "STYLE" T))
  (while st
    (setq sty-name (cdr (assoc 2 st))
          flag     (if (assoc 70 st) (cdr (assoc 70 st)) 0))
    (if (and sty-name (/= sty-name "")
             (= 0 (logand flag 1))
             (null (vl-string-search "|" sty-name)))
      (progn
        (setq total-stys (1+ total-stys)
              sty-ent    (tblobjname "STYLE" sty-name))
        (if sty-ent
          (progn
            (setq ed         (entget sty-ent '("ACAD"))
                  f3         (if (assoc 3 ed) (cdr (assoc 3 ed)) "")
                  f4         (if (assoc 4 ed) (cdr (assoc 4 ed)) "")
                  fam        (tbp:get-style-ttf-family ed)
                  has-xd     (not (null (assoc -3 ed)))
                  is-shx-sty (tbp:ends-with-ci (tbp:trim f3) ".SHX"))

            (cond
              ((= mode 0)
               (princ (strcat "\n  [样式诊断] " sty-name
                              " | 字体:" (if (/= fam "") fam f3)
                              (if (/= f4 "") (strcat " + 大字体:" f4) "")
                              (if (tbp:is-missing-font-style f3 f4 fam) " [本机可能缺失]" " [正常]")))
              )

              ((= mode 1)
               (if (tbp:is-missing-font-style f3 f4 fam)
                 (progn
                   (setq saved (cons (list sty-ent ed) saved))
                   (if (and is-shx-sty use-shx-p)
                     (progn
                       (setq new-ed
                         (mapcar
                           '(lambda (pair)
                              (cond
                                ((= (car pair) 3) (cons 3 (if (findfile f3) f3 asc-shx)))
                                ((= (car pair) 4) (cons 4 (if (and (/= f4 "") (findfile f4)) f4 big-shx)))
                                (T pair)
                              )
                            )
                           ed
                         )
                       )
                       (if (entmod new-ed)
                         (progn
                           (setq fixed-cnt (1+ fixed-cnt))
                           (princ (strcat "\n  [补全缺失SHX] " sty-name " -> "
                                          (if (findfile f3) f3 asc-shx) ","
                                          (if (and (/= f4 "") (findfile f4)) f4 big-shx)))
                         )
                       )
                     )
                     (if has-acad
                       (progn
                         (setq target-ttf (tbp:win11-ttf-for-style f3 fam))
                         (setq new-ed
                           (mapcar
                             '(lambda (pair)
                                (cond
                                  ((= (car pair) 3)  (cons 3 (cdr target-ttf)))
                                  ((= (car pair) 4)  (cons 4 ""))
                                  ((= (car pair) -3) (list -3 (list "ACAD" (cons 1000 (car target-ttf)) '(1071 . 34))))
                                  (T pair)
                                )
                              )
                             ed
                           )
                         )
                         (if (not has-xd)
                           (setq new-ed (append new-ed (list (list -3 (list "ACAD" (cons 1000 (car target-ttf)) '(1071 . 34))))))
                         )
                         (if (entmod new-ed)
                           (progn
                             (setq fixed-cnt (1+ fixed-cnt))
                             (princ (strcat "\n  [匹配Win11字体] " sty-name
                                            " (" (if (/= fam "") fam f3) " -> " (car target-ttf) ")"))
                           )
                         )
                       )
                     )
                   )
                 )
               )
              )

              (T
               (if (tbp:is-risky-pdf-style f3 f4 has-xd)
                 (progn
                   (setq saved (cons (list sty-ent ed) saved))
                   (if use-shx-p
                     (progn
                       (setq new-ed
                         (mapcar
                           '(lambda (pair)
                              (cond
                                ((= (car pair) 3)  (cons 3 asc-shx))
                                ((= (car pair) 4)  (cons 4 big-shx))
                                ((= (car pair) -3) '(-3 ("ACAD")))
                                (T pair)
                              )
                            )
                           ed
                         )
                       )
                       (if (entmod new-ed)
                         (progn
                           (setq fixed-cnt (1+ fixed-cnt))
                           (princ (strcat "\n  [强制矢量SHX] " sty-name
                                          " (" (if (/= fam "") fam f3) " -> " asc-shx "," big-shx ")"))
                         )
                       )
                     )
                     (if has-acad
                       (progn
                         (setq target-ttf (tbp:win11-ttf-for-style f3 fam))
                         (setq new-ed
                           (mapcar
                             '(lambda (pair)
                                (cond
                                  ((= (car pair) 3)  (cons 3 (cdr target-ttf)))
                                  ((= (car pair) 4)  (cons 4 ""))
                                  ((= (car pair) -3) (list -3 (list "ACAD" (cons 1000 (car target-ttf)) '(1071 . 34))))
                                  (T pair)
                                )
                              )
                             ed
                           )
                         )
                         (if (not has-xd)
                           (setq new-ed (append new-ed (list (list -3 (list "ACAD" (cons 1000 (car target-ttf)) '(1071 . 34))))))
                         )
                         (if (entmod new-ed)
                           (progn
                             (setq fixed-cnt (1+ fixed-cnt))
                             (princ (strcat "\n  [回退Win11字体] " sty-name " -> " (car target-ttf)))
                           )
                         )
                       )
                     )
                   )
                 )
               )
              )
            )
          )
        )
      )
    )
    (setq st (tblnext "STYLE"))
  )

  (if (> fixed-cnt 0)
    (progn
      (princ (strcat "\n[PDF字体模式] 共临时调整 " (itoa fixed-cnt) " / " (itoa total-stys)
                     " 个文字样式，打印完毕将自动还原原图。"))
      (if doc (vl-catch-all-apply 'vla-Regen (list doc (if acAllViewports acAllViewports 1))))
    )
    (princ (strcat "\n[PDF字体模式] 已保留全部 " (itoa total-stys) " 个原始文字样式。"))
  )
  (list old-pdfshx saved)
)

;; 还原打印前临时修改的文字样式表与 PDFSHX 变量
(defun tbp:restore-pdf-fonts (doc state / old-pdfshx saved item restored)
  (if state
    (progn
      (setq old-pdfshx (nth 0 state)
            saved      (nth 1 state)
            restored   0)
      (foreach item saved
        (if (entmod (nth 1 item))
          (setq restored (1+ restored))
        )
      )
      (if (> restored 0)
        (progn
          (if doc (vl-catch-all-apply 'vla-Regen (list doc (if acAllViewports acAllViewports 1))))
          (princ (strcat "\n[PDF字体模式] 已自动还原 " (itoa restored) " 个原始文字样式。"))
        )
      )
      (if (not (null old-pdfshx))
        (tbp:safe-setvar "PDFSHX" old-pdfshx)
      )
    )
  )
)


;;; ============================================================================
;;; DCL 面板加载函数
;;; 优先加载同路径或 AutoCAD 支持路径中的 BatchTitleBlockPanel.dcl (GBK)；
;;; 若未找到，自动在 Windows 临时目录生成完整中文 GBK DCL，无需外部文件也能正常显示中文
;;; ============================================================================

(defun tbp:get-temp-dcl-path (/ dir)
  (setq dir (getvar "TEMPPREFIX"))
  (if (or (null dir) (= (tbp:trim dir) ""))
    (setq dir "C:\\Temp")
  )
  (tbp:path-join dir "BatchTitleBlockPanel_win2020.dcl")
)

(defun tbp:write-builtin-dcl (filepath / fp)
  (setq fp (open filepath "w"))
  (if (not fp)
    nil
    (progn
      (foreach line
        '(
          ""
          "tb_panel : dialog {"
          "  label = \"图框属性批量修改面板 (Win11 / AutoCAD 2020)\";"
          "  : boxed_column {"
          "    label = \"属性标记对应关系\";"
          "    : row {"
          "      : popup_list {"
          "        key = \"pop_no\";"
          "        label = \"图号:\";"
          "        edit_width = 16;"
          "      }"
          "      : spacer { width = 1; }"
          "      : popup_list {"
          "        key = \"pop_name\";"
          "        label = \"图名:\";"
          "        edit_width = 16;"
          "      }"
          "      : spacer { width = 1; }"
          "      : popup_list {"
          "        key = \"pop_proj\";"
          "        label = \"工程名:\";"
          "        edit_width = 16;"
          "      }"
          "    }"
          "    : row {"
          "      : popup_list {"
          "        key = \"pop_size\";"
          "        label = \"图纸规格:\";"
          "        edit_width = 16;"
          "      }"
          "      : spacer { width = 1; }"
          "      : popup_list {"
          "        key = \"pop_date\";"
          "        label = \"日期:\";"
          "        edit_width = 16;"
          "      }"
          "      : spacer { width = 26; }"
          "    }"
          "  }"
          "  : boxed_column {"
          "    key = \"grp_list\";"
          "    label = \"图框列表 (* 已修改 | 序号 | 图号 | 规格 | 日期 | 图名 | 工程名)\";"
          "    : row {"
          "      : list_box {"
          "        key = \"blk_list\";"
          "        width = 96;"
          "        height = 10;"
          "        fixed_width_font = true;"
          "      }"
          "      : column {"
          "        : button {"
          "          key = \"btn_up\";"
          "          label = \"上移\";"
          "          width = 11;"
          "          fixed_width = true;"
          "        }"
          "        : button {"
          "          key = \"btn_down\";"
          "          label = \"下移\";"
          "          width = 11;"
          "          fixed_width = true;"
          "        }"
          "        : button {"
          "          key = \"btn_sort_no\";"
          "          label = \"按图号排\";"
          "          width = 11;"
          "          fixed_width = true;"
          "        }"
          "        : button {"
          "          key = \"btn_sort_pos\";"
          "          label = \"按位置排\";"
          "          width = 11;"
          "          fixed_width = true;"
          "        }"
          "        : button {"
          "          key = \"btn_zoom\";"
          "          label = \"定位查看\";"
          "          width = 11;"
          "          fixed_width = true;"
          "        }"
          "        : button {"
          "          key = \"btn_reset_cur\";"
          "          label = \"还原当前\";"
          "          width = 11;"
          "          fixed_width = true;"
          "        }"
          "        : button {"
          "          key = \"btn_reset\";"
          "          label = \"还原全部\";"
          "          width = 11;"
          "          fixed_width = true;"
          "        }"
          "      }"
          "    }"
          "  }"
          "  : boxed_column {"
          "    label = \"编辑当前选中图框 (图名框回车自动跳下一张；支持修改字高及一键批量应用)\";"
          "    : row {"
          "      : edit_box {"
          "        key = \"edit_no\";"
          "        label = \"图号:\";"
          "        edit_width = 30;"
          "        edit_limit = 120;"
          "      }"
          "      : spacer { width = 2; }"
          "      : button {"
          "        key = \"btn_prev\";"
          "        label = \"上一张\";"
          "        width = 12;"
          "        fixed_width = true;"
          "      }"
          "      : button {"
          "        key = \"btn_next\";"
          "        label = \"下一张\";"
          "        width = 12;"
          "        fixed_width = true;"
          "      }"
          "    }"
          "    : row {"
          "      : edit_box {"
          "        key = \"edit_name\";"
          "        label = \"图名:\";"
          "        edit_width = 58;"
          "        edit_limit = 250;"
          "      }"
          "      : edit_box {"
          "        key = \"edit_name_h\";"
          "        label = \"字高:\";"
          "        edit_width = 7;"
          "        edit_limit = 16;"
          "      }"
          "      : button {"
          "        key = \"btn_name_h_all\";"
          "        label = \"字高全用\";"
          "        width = 10;"
          "        fixed_width = true;"
          "      }"
          "    }"
          "    : row {"
          "      : edit_box {"
          "        key = \"edit_proj\";"
          "        label = \"工程名:\";"
          "        edit_width = 36;"
          "        edit_limit = 250;"
          "      }"
          "      : button {"
          "        key = \"btn_proj_all\";"
          "        label = \"全部应用\";"
          "        width = 10;"
          "        fixed_width = true;"
          "      }"
          "      : button {"
          "        key = \"btn_proj_from\";"
          "        label = \"向下应用\";"
          "        width = 10;"
          "        fixed_width = true;"
          "      }"
          "      : edit_box {"
          "        key = \"edit_proj_h\";"
          "        label = \"字高:\";"
          "        edit_width = 7;"
          "        edit_limit = 16;"
          "      }"
          "      : button {"
          "        key = \"btn_proj_h_all\";"
          "        label = \"字高全用\";"
          "        width = 10;"
          "        fixed_width = true;"
          "      }"
          "    }"
          "    : row {"
          "      : edit_box {"
          "        key = \"edit_size\";"
          "        label = \"图纸规格:\";"
          "        edit_width = 20;"
          "        edit_limit = 80;"
          "      }"
          "      : popup_list {"
          "        key = \"pop_size_pre\";"
          "        label = \"快捷:\";"
          "        edit_width = 12;"
          "      }"
          "      : spacer { width = 1; }"
          "      : button {"
          "        key = \"btn_size_all\";"
          "        label = \"全部应用\";"
          "        width = 11;"
          "        fixed_width = true;"
          "      }"
          "      : button {"
          "        key = \"btn_size_from\";"
          "        label = \"向下应用\";"
          "        width = 11;"
          "        fixed_width = true;"
          "      }"
          "    }"
          "    : row {"
          "      : edit_box {"
          "        key = \"edit_date\";"
          "        label = \"日期:\";"
          "        edit_width = 22;"
          "        edit_limit = 80;"
          "      }"
          "      : button {"
          "        key = \"btn_date_now\";"
          "        label = \"本月(YYYY.MM)\";"
          "        width = 15;"
          "        fixed_width = true;"
          "      }"
          "      : spacer { width = 1; }"
          "      : button {"
          "        key = \"btn_date_all\";"
          "        label = \"全部应用\";"
          "        width = 11;"
          "        fixed_width = true;"
          "      }"
          "      : button {"
          "        key = \"btn_date_from\";"
          "        label = \"向下应用\";"
          "        width = 11;"
          "        fixed_width = true;"
          "      }"
          "    }"
          "  }"
          "  : boxed_row {"
          "    label = \"超框自动缩字 (先压缩宽度因子至 0.70，仍超出则按比例调小字高)\";"
          "    : toggle {"
          "      key = \"tog_name_fit\";"
          "      label = \"图名缩字\";"
          "    }"
          "    : edit_box {"
          "      key = \"edit_name_maxw\";"
          "      label = \"格宽:\";"
          "      edit_width = 8;"
          "      edit_limit = 20;"
          "    }"
          "    : button {"
          "      key = \"btn_meas_name_w\";"
          "      label = \"图上量取\";"
          "      width = 10;"
          "      fixed_width = true;"
          "    }"
          "    : spacer { width = 2; }"
          "    : toggle {"
          "      key = \"tog_proj_fit\";"
          "      label = \"工程名缩字\";"
          "    }"
          "    : edit_box {"
          "      key = \"edit_proj_maxw\";"
          "      label = \"格宽:\";"
          "      edit_width = 8;"
          "      edit_limit = 20;"
          "    }"
          "    : button {"
          "      key = \"btn_meas_proj_w\";"
          "      label = \"图上量取\";"
          "      width = 10;"
          "      fixed_width = true;"
          "    }"
          "  }"
          "  : boxed_column {"
          "    label = \"批量处理工具 (图号递增 / 查找替换)\";"
          "    : row {"
          "      : edit_box {"
          "        key = \"inc_start\";"
          "        label = \"起始图号:\";"
          "        edit_width = 18;"
          "        edit_limit = 80;"
          "      }"
          "      : edit_box {"
          "        key = \"inc_step\";"
          "        label = \"步长:\";"
          "        edit_width = 6;"
          "        edit_limit = 10;"
          "      }"
          "      : button {"
          "        key = \"btn_inc_all\";"
          "        label = \"全部递增\";"
          "        width = 12;"
          "        fixed_width = true;"
          "      }"
          "      : button {"
          "        key = \"btn_inc_from\";"
          "        label = \"向下递增\";"
          "        width = 12;"
          "        fixed_width = true;"
          "      }"
          "    }"
          "    : row {"
          "      : popup_list {"
          "        key = \"pop_fr_field\";"
          "        label = \"替换范围:\";"
          "        edit_width = 10;"
          "      }"
          "      : edit_box {"
          "        key = \"edit_fr_find\";"
          "        label = \"查找:\";"
          "        edit_width = 16;"
          "        edit_limit = 120;"
          "      }"
          "      : edit_box {"
          "        key = \"edit_fr_repl\";"
          "        label = \"替换为:\";"
          "        edit_width = 16;"
          "        edit_limit = 120;"
          "      }"
          "      : button {"
          "        key = \"btn_fr_run\";"
          "        label = \"全部替换\";"
          "        width = 11;"
          "        fixed_width = true;"
          "      }"
          "    }"
          "  }"
          "  : text {"
          "    key = \"status_txt\";"
          "    label = \"提示: 选择列表中的图框即可直接修改各属性。\";"
          "    width = 108;"
          "  }"
          "  : row {"
          "    : spacer { width = 18; }"
          "    : button {"
          "      key = \"btn_ok\";"
          "      label = \"更新到图框\";"
          "      width = 16;"
          "      fixed_width = true;"
          "    }"
          "    : spacer { width = 3; }"
          "    : button {"
          "      key = \"btn_plot\";"
          "      label = \"批量打印...\";"
          "      width = 16;"
          "      fixed_width = true;"
          "    }"
          "    : spacer { width = 3; }"
          "    : button {"
          "      key = \"btn_cancel\";"
          "      label = \"取消\";"
          "      width = 14;"
          "      fixed_width = true;"
          "      is_cancel = true;"
          "    }"
          "    : spacer { width = 18; }"
          "  }"
          "}"
          ""
          "tb_plot_panel : dialog {"
          "  label = \"图框批量打印设置 (Win11 / AutoCAD 2020)\";"
          "  : text {"
          "    key = \"plt_info\";"
          "    label = \"已选图框信息\";"
          "    width = 90;"
          "  }"
          "  : boxed_column {"
          "    label = \"打印前预处理与打印范围\";"
          "    : row {"
          "      : toggle {"
          "        key = \"tog_plt_save\";"
          "        label = \"打印前更新图框属性与字号\";"
          "      }"
          "      : spacer { width = 2; }"
          "      : popup_list {"
          "        key = \"pop_plt_fixfont\";"
          "        label = \"PDF字体模式:\";"
          "        edit_width = 28;"
          "      }"
          "    }"
          "    : row {"
          "      : popup_list {"
          "        key = \"pop_plt_scope\";"
          "        label = \"打印范围:\";"
          "        edit_width = 28;"
          "      }"
          "      : spacer { width = 2; }"
          "      : edit_box {"
          "        key = \"edit_plt_from\";"
          "        label = \"起始序号:\";"
          "        edit_width = 6;"
          "        edit_limit = 6;"
          "      }"
          "      : edit_box {"
          "        key = \"edit_plt_to\";"
          "        label = \"结束序号:\";"
          "        edit_width = 6;"
          "        edit_limit = 6;"
          "      }"
          "    }"
          "  }"
          "  : boxed_column {"
          "    label = \"输出设备与纸张设置 (自动读取本机打印机/PC3与纸张列表)\";"
          "    : row {"
          "      : popup_list {"
          "        key = \"pop_plt_mode\";"
          "        label = \"输出模式:\";"
          "        edit_width = 18;"
          "      }"
          "      : spacer { width = 1; }"
          "      : popup_list {"
          "        key = \"pop_plt_dev_pre\";"
          "        label = \"本机设备:\";"
          "        edit_width = 38;"
          "      }"
          "    }"
          "    : edit_box {"
          "      key = \"edit_plt_dev\";"
          "      label = \"设备名称:\";"
          "      edit_width = 70;"
          "      edit_limit = 160;"
          "    }"
          "    : row {"
          "      : toggle {"
          "        key = \"tog_plt_auto_paper\";"
          "        label = \"按图纸规格(A0~A4)自动匹配纸张\";"
          "      }"
          "      : spacer { width = 2; }"
          "      : popup_list {"
          "        key = \"pop_plt_orient\";"
          "        label = \"打印方向:\";"
          "        edit_width = 20;"
          "      }"
          "    }"
          "    : popup_list {"
          "      key = \"pop_plt_paper_pre\";"
          "      label = \"设备纸张:\";"
          "      edit_width = 70;"
          "    }"
          "    : edit_box {"
          "      key = \"edit_plt_paper\";"
          "      label = \"默认纸张:\";"
          "      edit_width = 70;"
          "      edit_limit = 160;"
          "    }"
          "    : row {"
          "      : popup_list {"
          "        key = \"pop_plt_scale\";"
          "        label = \"打印比例:\";"
          "        edit_width = 16;"
          "      }"
          "      : edit_box {"
          "        key = \"edit_plt_scale\";"
          "        label = \"比例值:\";"
          "        edit_width = 10;"
          "        edit_limit = 20;"
          "      }"
          "      : spacer { width = 1; }"
          "      : popup_list {"
          "        key = \"pop_plt_ctb_pre\";"
          "        label = \"本机样式:\";"
          "        edit_width = 22;"
          "      }"
          "    }"
          "    : row {"
          "      : edit_box {"
          "        key = \"edit_plt_ctb\";"
          "        label = \"打印样式:\";"
          "        edit_width = 26;"
          "        edit_limit = 120;"
          "      }"
          "      : spacer { width = 2; }"
          "      : toggle {"
          "        key = \"tog_plt_lw\";"
          "        label = \"按线宽打印\";"
          "      }"
          "      : spacer { width = 2; }"
          "      : toggle {"
          "        key = \"tog_plt_verbose\";"
          "        label = \"显示命令行过程\";"
          "      }"
          "    }"
          "  }"
          "  : boxed_column {"
          "    label = \"PDF 输出路径与命名 (仅导出 PDF 时生效)\";"
          "    : row {"
          "      : edit_box {"
          "        key = \"edit_plt_dir\";"
          "        label = \"输出目录:\";"
          "        edit_width = 58;"
          "        edit_limit = 260;"
          "      }"
          "      : button {"
          "        key = \"btn_plt_browse\";"
          "        label = \"浏览...\";"
          "        width = 10;"
          "        fixed_width = true;"
          "      }"
          "    }"
          "    : row {"
          "      : popup_list {"
          "        key = \"pop_plt_name_rule\";"
          "        label = \"文件命名:\";"
          "        edit_width = 20;"
          "      }"
          "      : spacer { width = 1; }"
          "      : toggle {"
          "        key = \"tog_plt_overwrite\";"
          "        label = \"覆盖旧PDF(同批防重名)\";"
          "      }"
          "      : spacer { width = 1; }"
          "      : toggle {"
          "        key = \"tog_plt_open_dir\";"
          "        label = \"完成后打开目录\";"
          "      }"
          "    }"
          "  }"
          "  : text {"
          "    key = \"plt_status\";"
          "    label = \"提示: 本次待打印图框及规格匹配预览。\";"
          "    width = 90;"
          "  }"
          "  : row {"
          "    : button {"
          "      key = \"btn_plt_save_cfg\";"
          "      label = \"保存打印设置\";"
          "      width = 16;"
          "      fixed_width = true;"
          "    }"
          "    : button {"
          "      key = \"btn_plt_load_cfg\";"
          "      label = \"按上次打印设置\";"
          "      width = 16;"
          "      fixed_width = true;"
          "    }"
          "    : spacer { width = 6; }"
          "    : button {"
          "      key = \"btn_plt_run\";"
          "      label = \"开始批量打印\";"
          "      width = 16;"
          "      fixed_width = true;"
          "    }"
          "    : button {"
          "      key = \"btn_plt_back\";"
          "      label = \"返回主面板\";"
          "      width = 14;"
          "      fixed_width = true;"
          "      is_cancel = true;"
          "    }"
          "  }"
          "}"
         )
        (write-line line fp)
      )
      (close fp)
      filepath
    )
  )
)

(defun tbp:load-panel-dcl (/ dcl-file id tmp-file)
  (setq id -1)
  ;; 1. 优先从 AutoCAD 搜索路径或当前目录加载外部 GBK 中文 DCL
  (setq dcl-file (findfile "BatchTitleBlockPanel.dcl"))
  (if dcl-file
    (setq id (load_dialog dcl-file))
  )
  ;; 2. 未找到或加载失败时，自动生成完整中文 GBK 临时 DCL
  (if (< id 0)
    (progn
      (setq tmp-file (tbp:get-temp-dcl-path))
      (if (tbp:write-builtin-dcl tmp-file)
        (setq id (load_dialog tmp-file))
      )
    )
  )
  id
)


;;; ============================================================================
;;; 主命令: GTBP - 图框属性可视化面板批量修改与打印 (Windows 11 / AutoCAD 2020)
;;; ============================================================================
(defun c:GTBP (/ *error* acad doc lay-obj old-cmdecho old-bgplot undo-started zoomed-p dcl-id
                 blk-list blk-att-pairs total all-tags popup-items used-idxs
                 no-pop-idx name-pop-idx proj-pop-idx size-pop-idx date-pop-idx
                 no-tag name-tag proj-tag size-tag date-tag
                 name-fit-on name-norm-maxw proj-fit-on proj-norm-maxw
                 cached-name-fit-cnt cached-proj-fit-cnt
                 rows cur-idx inc-start inc-step
                 fr-field-idx fr-find fr-repl
                 sort-no-desc pos-sort-mode
                 dlg-status plt-status old-ctr-wcs old-size loc-blk loc-row loc-bb
                 p1 p2 meas-d cur-sx pair it
                 ;; 批量打印面板状态
                 plt-save plt-fixfont plt-scope plt-from plt-to plt-mode plt-dev
                 plt-auto-paper plt-paper plt-orient plt-scale-idx plt-scale-val
                 plt-ctb plt-lw plt-verbose plt-dir plt-name-rule plt-overwrite plt-open-dir
                 dev-list ctb-list media-list paper-pop-list
                 plt-idxs plt-ok-cnt plt-fail-cnt plt-idx plt-row plt-res
                 plt-pdf-path plt-base plt-used-paths plt-step-num plt-total-cnt plt-safe-res
                 plt-t0 plt-elapsed pdf-font-state
                 ;; 内部局部辅助函数
                 tag-for-key field-label-cn find-dup-tag
                 calc-effective-text-fit recompute-row-cache recompute-all-caches
                 row-dirty-p count-dirty-rows validate-autofit-inputs
                 format-row-line rebuild-rows reload-field-from-blocks
                 refresh-list refresh-single-row
                 load-editor-fields save-editor-fields sync-enable-states
                 apply-field-batch apply-height-all do-increment do-find-replace
                 do-sort-by-no do-sort-by-pos focus-first-enabled-edit
                 apply-updates-to-blocks run-plot-dialog refresh-device-media-ui
                 build-plot-cfg-alist apply-plot-cfg-alist apply-plot-vars-to-ui
                 sync-plot-vars-from-ui sync-plot-enable-states update-plot-status-preview)

  ;; 异常与资源清理函数
  (defun *error* (msg / e)
    (if *tbp-hl-list*
      (progn
        (foreach e *tbp-hl-list* (redraw e 4))
        (setq *tbp-hl-list* nil)
      )
    )
    (if (and dcl-id (>= dcl-id 0))
      (unload_dialog dcl-id)
    )
    (while (> (getvar "CMDACTIVE") 0) (command))
    (if pdf-font-state
      (progn
        (tbp:restore-pdf-fonts doc pdf-font-state)
        (setq pdf-font-state nil)
      )
    )
    (if (not (null old-bgplot))
      (progn
        (tbp:safe-setvar "BACKGROUNDPLOT" old-bgplot)
        (setq old-bgplot nil)
      )
    )
    (if (and zoomed-p acad old-ctr-wcs old-size)
      (vl-catch-all-apply 'vla-ZoomCenter (list acad (vlax-3d-point old-ctr-wcs) old-size))
    )
    (if (and undo-started doc)
      (vl-catch-all-apply 'vla-EndUndoMark (list doc))
    )
    (if old-cmdecho (setvar "CMDECHO" old-cmdecho))
    (if (and msg (not (member msg '("Function cancelled" "quit / exit abort"))))
      (princ (strcat "\n[错误] " msg))
      (princ "\n操作已取消。")
    )
    (princ)
  )

  (defun tag-for-key (key)
    (cond
      ((= key "NO")   no-tag)
      ((= key "NAME") name-tag)
      ((= key "PROJ") proj-tag)
      ((= key "SIZE") size-tag)
      ((= key "DATE") date-tag)
      (T nil)
    )
  )

  (defun field-label-cn (key)
    (cond
      ((= key "NO")   "图号")
      ((= key "NAME") "图名")
      ((= key "PROJ") "工程名")
      ((= key "SIZE") "图纸规格")
      ((= key "DATE") "日期")
      (T key)
    )
  )

  ;; 检查启用的 5 个属性映射中是否存在重复标记（不区分大小写）
  (defun find-dup-tag (/ active seen dup tag tag-up)
    (setq active (list no-tag name-tag proj-tag size-tag date-tag)
          seen   nil
          dup    nil)
    (foreach tag active
      (if (and tag (not dup))
        (progn
          (setq tag-up (strcase tag))
          (if (member tag-up seen)
            (setq dup tag)
            (setq seen (cons tag-up seen))
          )
        )
      )
    )
    dup
  )

  ;; 计算某行【图名】或【工程名】的最终有效字高、宽因子、模式与实测宽度
  ;; 返回: (list eff-h eff-wfac fit-mode cur-measured-w)
  (defun calc-effective-text-fit (r fkey / text base-h base-w sty obl fit-on norm-w sx max-w)
    (setq text   (tbp:row-cur r fkey)
          base-h (tbp:row-cur-num r (strcat fkey "_H") 0.0)
          base-w (tbp:row-cur-num r (strcat fkey "_W") 1.0)
          sty    (tbp:row-orig r (strcat fkey "_STY"))
          obl    (tbp:row-orig-num r (strcat fkey "_OBL") 0.0)
          sx     (tbp:row-orig-num r "SX" 1.0)
          fit-on (if (= fkey "NAME") name-fit-on proj-fit-on)
          norm-w (if (= fkey "NAME") name-norm-maxw proj-norm-maxw))
    (if (and (= fit-on "1") (> norm-w 0.0) (> base-h 0.0))
      (progn
        (setq max-w (* norm-w sx))
        (tbp:calc-autofit text sty base-h base-w obl max-w 0.70 0.45)
      )
      (list base-h base-w nil 0.0)
    )
  )

  ;; 计算并写入单行缓存 (NAME_EFF / PROJ_EFF / DIRTY)，避免点击/刷新时重复调用 textbox
  (defun recompute-row-cache (r / nf pf dirty)
    (setq nf (if name-tag (calc-effective-text-fit r "NAME") nil)
          pf (if proj-tag (calc-effective-text-fit r "PROJ") nil)
          dirty
            (or (and no-tag   (/= (tbp:row-cur r "NO")   (tbp:row-orig r "NO")))
                (and name-tag (/= (tbp:row-cur r "NAME") (tbp:row-orig r "NAME")))
                (and proj-tag (/= (tbp:row-cur r "PROJ") (tbp:row-orig r "PROJ")))
                (and size-tag (/= (tbp:row-cur r "SIZE") (tbp:row-orig r "SIZE")))
                (and date-tag (/= (tbp:row-cur r "DATE") (tbp:row-orig r "DATE")))
                (and name-tag nf
                     (or (> (abs (- (nth 0 nf) (tbp:row-orig-num r "NAME_H" 0.0))) 1e-3)
                         (> (abs (- (nth 1 nf) (tbp:row-orig-num r "NAME_W" 1.0))) 1e-3)))
                (and proj-tag pf
                     (or (> (abs (- (nth 0 pf) (tbp:row-orig-num r "PROJ_H" 0.0))) 1e-3)
                         (> (abs (- (nth 1 pf) (tbp:row-orig-num r "PROJ_W" 1.0))) 1e-3)))))
    (tbp:row-set-cache r
      (list (cons "NAME_EFF" nf)
            (cons "PROJ_EFF" pf)
            (cons "DIRTY"    dirty)))
  )

  ;; 全量刷新所有行缓存并同步全批缩字计数
  (defun recompute-all-caches (/ nc pc nr res c nf pf)
    (setq nc 0 pc 0 res nil)
    (foreach r rows
      (setq nr (recompute-row-cache r)
            c  (tbp:row-cache nr)
            nf (cdr (assoc "NAME_EFF" c))
            pf (cdr (assoc "PROJ_EFF" c)))
      (if (and nf (nth 2 nf)) (setq nc (1+ nc)))
      (if (and pf (nth 2 pf)) (setq pc (1+ pc)))
      (setq res (cons nr res))
    )
    (setq rows                (reverse res)
          cached-name-fit-cnt nc
          cached-proj-fit-cnt pc)
  )

  ;; O(1) 读取缓存脏标记
  (defun row-dirty-p (r / c)
    (setq c (tbp:row-cache r))
    (if c (not (null (cdr (assoc "DIRTY" c)))) nil)
  )

  (defun count-dirty-rows (/ cnt r)
    (setq cnt 0)
    (foreach r rows
      (if (row-dirty-p r) (setq cnt (1+ cnt)))
    )
    cnt
  )

  ;; 校验：若勾选自动缩字但未提供有效格宽，立即拦截并定位焦点
  (defun validate-autofit-inputs ()
    (cond
      ((and name-tag (= name-fit-on "1") (<= name-norm-maxw 0.0))
       (set_tile "status_txt"
         "【请完善】已勾选「图名缩字」，请先输入图名「格宽」或点击「图上量取」（或取消勾选）！")
       (mode_tile "edit_name_maxw" 2)
       nil
      )
      ((and proj-tag (= proj-fit-on "1") (<= proj-norm-maxw 0.0))
       (set_tile "status_txt"
         "【请完善】已勾选「工程名缩字」，请先输入工程名「格宽」或点击「图上量取」（或取消勾选）！")
       (mode_tile "edit_proj_maxw" 2)
       nil
      )
      (T T)
    )
  )

  ;; 格式化单行列表显示文本（O(1) 读取缓存脏标记，GBK 安全对齐）
  (defun format-row-line (idx r / dirty-mark idx-str no-str size-str date-str name-str proj-str)
    (setq dirty-mark (if (row-dirty-p r) "*" " ")
          idx-str    (tbp:pad-int (1+ idx) 2)
          no-str     (if no-tag   (tbp:row-cur r "NO")   "-")
          size-str   (if size-tag (tbp:row-cur r "SIZE") "-")
          date-str   (if date-tag (tbp:row-cur r "DATE") "-")
          name-str   (if name-tag (tbp:row-cur r "NAME") "-")
          proj-str   (if proj-tag (tbp:row-cur r "PROJ") "-"))
    (strcat dirty-mark idx-str " | "
            (tbp:fit-width no-str   14) " | "
            (tbp:fit-width size-str  8) " | "
            (tbp:fit-width date-str 10) " | "
            (tbp:fit-width name-str 24) " | "
            proj-str)
  )

  ;; 基于已单次遍历缓存的 blk-att-pairs 构建初始行数据
  (defun rebuild-rows (/ res pair b atts n-inf p-inf al)
    (setq res nil)
    (foreach pair blk-att-pairs
      (setq b     (car pair)
            atts  (cdr pair)
            n-inf (if name-tag (tbp:atts-get-info atts name-tag) (list "" 0.0 1.0 (getvar "TEXTSTYLE") 0.0))
            p-inf (if proj-tag (tbp:atts-get-info atts proj-tag) (list "" 0.0 1.0 (getvar "TEXTSTYLE") 0.0))
            al
              (list
                (cons "NO"       (if no-tag   (tbp:atts-get-val atts no-tag)   ""))
                (cons "NAME"     (nth 0 n-inf))
                (cons "NAME_H"   (nth 1 n-inf))
                (cons "NAME_W"   (nth 2 n-inf))
                (cons "NAME_STY" (nth 3 n-inf))
                (cons "NAME_OBL" (nth 4 n-inf))
                (cons "PROJ"     (nth 0 p-inf))
                (cons "PROJ_H"   (nth 1 p-inf))
                (cons "PROJ_W"   (nth 2 p-inf))
                (cons "PROJ_STY" (nth 3 p-inf))
                (cons "PROJ_OBL" (nth 4 p-inf))
                (cons "SIZE"     (if size-tag (tbp:atts-get-val atts size-tag) ""))
                (cons "DATE"     (if date-tag (tbp:atts-get-val atts date-tag) ""))
                (cons "SX"       (tbp:get-block-sx b))
              ))
      (setq res (cons (list b al al atts nil) res))
    )
    (setq rows (reverse res))
    (recompute-all-caches)
  )

  ;; 切换单个属性下拉框时，直接从行内缓存的 att-list 刷新该字段（零 entnext 遍历）
  (defun reload-field-from-blocks (key / tag new-rows r atts inf nr)
    (setq tag      (tag-for-key key)
          new-rows nil)
    (foreach r rows
      (setq atts (tbp:row-atts r))
      (if (or (= key "NAME") (= key "PROJ"))
        (progn
          (setq inf (if tag (tbp:atts-get-info atts tag) (list "" 0.0 1.0 (getvar "TEXTSTYLE") 0.0))
                nr  (tbp:row-set-both r  key                  (nth 0 inf))
                nr  (tbp:row-set-both nr (strcat key "_H")    (nth 1 inf))
                nr  (tbp:row-set-both nr (strcat key "_W")    (nth 2 inf))
                nr  (tbp:row-set-both nr (strcat key "_STY")  (nth 3 inf))
                nr  (tbp:row-set-both nr (strcat key "_OBL")  (nth 4 inf))
                new-rows (cons nr new-rows))
        )
        (setq new-rows (cons (tbp:row-set-both r key (if tag (tbp:atts-get-val atts tag) "")) new-rows))
      )
    )
    (setq rows (reverse new-rows))
    (recompute-all-caches)
  )

  ;; 全量刷新 list_box（仅用于排序、批量修改、还原全部等涉及多行变更的场景）
  (defun refresh-list (/ i r)
    (start_list "blk_list" 3)
    (setq i 0)
    (foreach r rows
      (add_list (format-row-line i r))
      (setq i (1+ i))
    )
    (end_list)
    (set_tile "blk_list" (itoa cur-idx))
  )

  ;; Windows 原生单行增量刷新（操作码 1，零闪烁、不重置滚动条、毫秒级响应）
  (defun refresh-single-row (idx)
    (start_list "blk_list" 1 idx)
    (add_list (format-row-line idx (nth idx rows)))
    (end_list)
    (set_tile "blk_list" (itoa cur-idx))
  )

  ;; 将当前选中行的数据填充到编辑框，从行缓存 O(1) 读取缩字状态（零 textbox 调用）
  (defun load-editor-fields (/ r c dup sx nf pf fit-hint cur-mw cur-bw af-sum)
    (setq r   (nth cur-idx rows)
          c   (tbp:row-cache r)
          dup (find-dup-tag)
          sx  (tbp:row-orig-num r "SX" 1.0)
          nf  (if c (cdr (assoc "NAME_EFF" c)) nil)
          pf  (if c (cdr (assoc "PROJ_EFF" c)) nil))
    (set_tile "edit_no"   (tbp:row-cur r "NO"))
    (set_tile "edit_name" (tbp:row-cur r "NAME"))
    (set_tile "edit_proj" (tbp:row-cur r "PROJ"))
    (set_tile "edit_size" (tbp:row-cur r "SIZE"))
    (set_tile "edit_date" (tbp:row-cur r "DATE"))
    (set_tile "edit_name_h" (if name-tag (tbp:fmt-num (tbp:row-cur-num r "NAME_H" 0.0) 2) ""))
    (set_tile "edit_proj_h" (if proj-tag (tbp:fmt-num (tbp:row-cur-num r "PROJ_H" 0.0) 2) ""))
    (set_tile "tog_name_fit" (if (= name-fit-on "1") "1" "0"))
    (set_tile "tog_proj_fit" (if (= proj-fit-on "1") "1" "0"))
    (set_tile "edit_name_maxw" (if (> name-norm-maxw 0.0) (tbp:fmt-num (* name-norm-maxw sx) 2) ""))
    (set_tile "edit_proj_maxw" (if (> proj-norm-maxw 0.0) (tbp:fmt-num (* proj-norm-maxw sx) 2) ""))

    (setq fit-hint "")
    (if (and name-tag (= name-fit-on "1"))
      (if (<= name-norm-maxw 0.0)
        (setq fit-hint (strcat fit-hint " | 图名缩字:待填格宽"))
        (if (and nf (nth 2 nf))
          (setq fit-hint
            (strcat fit-hint " | 图名缩字:宽" (tbp:fmt-num (nth 1 nf) 2) "/高" (tbp:fmt-num (nth 0 nf) 2)))
          (progn
            (setq cur-mw (if nf (nth 3 nf) 0.0)
                  cur-bw (* name-norm-maxw sx))
            (setq fit-hint
              (strcat fit-hint " | 图名宽" (tbp:fmt-num cur-mw 1) "<=" (tbp:fmt-num cur-bw 1) "(不缩)"))
          )
        )
      )
    )
    (if (and proj-tag (= proj-fit-on "1"))
      (if (<= proj-norm-maxw 0.0)
        (setq fit-hint (strcat fit-hint " | 工程名缩字:待填格宽"))
        (if (and pf (nth 2 pf))
          (setq fit-hint
            (strcat fit-hint " | 工程名缩字:宽" (tbp:fmt-num (nth 1 pf) 2) "/高" (tbp:fmt-num (nth 0 pf) 2)))
          (progn
            (setq cur-mw (if pf (nth 3 pf) 0.0)
                  cur-bw (* proj-norm-maxw sx))
            (setq fit-hint
              (strcat fit-hint " | 工程名宽" (tbp:fmt-num cur-mw 1) "<=" (tbp:fmt-num cur-bw 1) "(不缩)"))
          )
        )
      )
    )

    (setq af-sum "")
    (if (or (and name-tag (= name-fit-on "1") (> name-norm-maxw 0.0))
            (and proj-tag (= proj-fit-on "1") (> proj-norm-maxw 0.0)))
      (setq af-sum (strcat " | 全批缩字:图名" (itoa cached-name-fit-cnt)
                           "/工程名" (itoa cached-proj-fit-cnt)))
    )

    (if dup
      (set_tile "status_txt"
        (strcat "【警告】属性标记「" dup "」被重复映射，请调整为不同属性或「(不修改)」！"))
      (set_tile "status_txt"
        (strcat "第 " (itoa (1+ cur-idx)) "/" (itoa total) " 张"
                " | 原图号:" (if no-tag (tbp:row-orig r "NO") "-")
                fit-hint
                af-sum
                (if (= fit-hint "")
                  (strcat " | 原规格:" (if size-tag (tbp:row-orig r "SIZE") "-")
                          " | 工程名:" (if proj-tag (tbp:row-cur r "PROJ") "-"))
                  "")))
    )
  )

  ;; 将编辑框与原生复选框内容同步写回当前行（单行增量更新，仅全局缩字参数变化时才全量重算）
  (defun save-editor-fields (/ r old-c old-nf old-pf sx new-no new-name new-proj new-size new-date
                               raw-nh raw-ph new-nh new-ph raw-nw raw-pw parsed-w
                               ui-nf ui-pf new-r new-c new-nf new-pf changed fit-changed)
    (setq r           (nth cur-idx rows)
          old-c       (tbp:row-cache r)
          old-nf      (if old-c (cdr (assoc "NAME_EFF" old-c)) nil)
          old-pf      (if old-c (cdr (assoc "PROJ_EFF" old-c)) nil)
          sx          (tbp:row-orig-num r "SX" 1.0)
          fit-changed nil)

    (setq ui-nf (get_tile "tog_name_fit")
          ui-pf (get_tile "tog_proj_fit"))
    (if (and ui-nf (member ui-nf '("0" "1")) (/= ui-nf name-fit-on))
      (setq name-fit-on ui-nf
            *TBP-SESS-NAME-FIT* ui-nf
            fit-changed T)
    )
    (if (and ui-pf (member ui-pf '("0" "1")) (/= ui-pf proj-fit-on))
      (setq proj-fit-on ui-pf
            *TBP-SESS-PROJ-FIT* ui-pf
            fit-changed T)
    )

    (setq raw-nw (tbp:parse-pos-real (get_tile "edit_name_maxw"))
          raw-pw (tbp:parse-pos-real (get_tile "edit_proj_maxw")))
    (if raw-nw
      (progn
        (setq parsed-w (/ raw-nw sx))
        (if (> (abs (- parsed-w name-norm-maxw)) 1e-4)
          (setq name-norm-maxw parsed-w
                *TBP-SESS-NAME-MAXW* parsed-w
                fit-changed T)
        )
      )
      (if (and (= (tbp:trim (get_tile "edit_name_maxw")) "") (> name-norm-maxw 0.0))
        (setq name-norm-maxw 0.0
              *TBP-SESS-NAME-MAXW* 0.0
              fit-changed T)
      )
    )
    (if raw-pw
      (progn
        (setq parsed-w (/ raw-pw sx))
        (if (> (abs (- parsed-w proj-norm-maxw)) 1e-4)
          (setq proj-norm-maxw parsed-w
                *TBP-SESS-PROJ-MAXW* parsed-w
                fit-changed T)
        )
      )
      (if (and (= (tbp:trim (get_tile "edit_proj_maxw")) "") (> proj-norm-maxw 0.0))
        (setq proj-norm-maxw 0.0
              *TBP-SESS-PROJ-MAXW* 0.0
              fit-changed T)
      )
    )

    (setq new-no   (if no-tag   (get_tile "edit_no")   (tbp:row-cur r "NO"))
          new-name (if name-tag (get_tile "edit_name") (tbp:row-cur r "NAME"))
          new-proj (if proj-tag (get_tile "edit_proj") (tbp:row-cur r "PROJ"))
          new-size (if size-tag (get_tile "edit_size") (tbp:row-cur r "SIZE"))
          new-date (if date-tag (get_tile "edit_date") (tbp:row-cur r "DATE"))
          raw-nh   (if name-tag (tbp:parse-pos-real (get_tile "edit_name_h")) nil)
          raw-ph   (if proj-tag (tbp:parse-pos-real (get_tile "edit_proj_h")) nil)
          new-nh   (if raw-nh raw-nh (tbp:row-cur-num r "NAME_H" 0.0))
          new-ph   (if raw-ph raw-ph (tbp:row-cur-num r "PROJ_H" 0.0)))

    (setq changed (or (/= new-no   (tbp:row-cur r "NO"))
                      (/= new-name (tbp:row-cur r "NAME"))
                      (/= new-proj (tbp:row-cur r "PROJ"))
                      (/= new-size (tbp:row-cur r "SIZE"))
                      (/= new-date (tbp:row-cur r "DATE"))
                      (> (abs (- new-nh (tbp:row-cur-num r "NAME_H" 0.0))) 1e-4)
                      (> (abs (- new-ph (tbp:row-cur-num r "PROJ_H" 0.0))) 1e-4)))
    (cond
      (fit-changed
       (if changed
         (progn
           (setq new-r r
                 new-r (tbp:row-set-cur new-r "NO"     new-no)
                 new-r (tbp:row-set-cur new-r "NAME"   new-name)
                 new-r (tbp:row-set-cur new-r "PROJ"   new-proj)
                 new-r (tbp:row-set-cur new-r "SIZE"   new-size)
                 new-r (tbp:row-set-cur new-r "DATE"   new-date)
                 new-r (tbp:row-set-cur new-r "NAME_H" new-nh)
                 new-r (tbp:row-set-cur new-r "PROJ_H" new-ph)
                 rows  (tbp:replace-nth rows cur-idx new-r))
         )
       )
       (recompute-all-caches)
       (refresh-list)
      )
      (changed
       (setq new-r r
             new-r (tbp:row-set-cur new-r "NO"     new-no)
             new-r (tbp:row-set-cur new-r "NAME"   new-name)
             new-r (tbp:row-set-cur new-r "PROJ"   new-proj)
             new-r (tbp:row-set-cur new-r "SIZE"   new-size)
             new-r (tbp:row-set-cur new-r "DATE"   new-date)
             new-r (tbp:row-set-cur new-r "NAME_H" new-nh)
             new-r (tbp:row-set-cur new-r "PROJ_H" new-ph)
             new-r (recompute-row-cache new-r)
             new-c  (tbp:row-cache new-r)
             new-nf (cdr (assoc "NAME_EFF" new-c))
             new-pf (cdr (assoc "PROJ_EFF" new-c)))
       ;; O(1) 增量维护全批缩字计数
       (if (and old-nf (nth 2 old-nf)) (setq cached-name-fit-cnt (1- cached-name-fit-cnt)))
       (if (and new-nf (nth 2 new-nf)) (setq cached-name-fit-cnt (1+ cached-name-fit-cnt)))
       (if (and old-pf (nth 2 old-pf)) (setq cached-proj-fit-cnt (1- cached-proj-fit-cnt)))
       (if (and new-pf (nth 2 new-pf)) (setq cached-proj-fit-cnt (1+ cached-proj-fit-cnt)))
       (setq rows (tbp:replace-nth rows cur-idx new-r))
       (refresh-single-row cur-idx)
      )
    )
  )

  ;; 根据字段映射及复选框状态启用或禁用控件
  (defun sync-enable-states (/ dis-no dis-name dis-proj dis-size dis-date dis-nmw dis-pmw)
    (setq dis-no   (if no-tag   0 1)
          dis-name (if name-tag 0 1)
          dis-proj (if proj-tag 0 1)
          dis-size (if size-tag 0 1)
          dis-date (if date-tag 0 1)
          dis-nmw  (if (and name-tag (= name-fit-on "1")) 0 1)
          dis-pmw  (if (and proj-tag (= proj-fit-on "1")) 0 1))
    (mode_tile "edit_no"         dis-no)
    (mode_tile "inc_start"       dis-no)
    (mode_tile "inc_step"        dis-no)
    (mode_tile "btn_inc_all"     dis-no)
    (mode_tile "btn_inc_from"    dis-no)
    (mode_tile "btn_sort_no"     dis-no)
    (mode_tile "edit_name"       dis-name)
    (mode_tile "edit_name_h"     dis-name)
    (mode_tile "btn_name_h_all"  dis-name)
    (mode_tile "tog_name_fit"    dis-name)
    (mode_tile "edit_name_maxw"  dis-nmw)
    (mode_tile "btn_meas_name_w" dis-name)
    (mode_tile "edit_proj"       dis-proj)
    (mode_tile "btn_proj_all"    dis-proj)
    (mode_tile "btn_proj_from"   dis-proj)
    (mode_tile "edit_proj_h"     dis-proj)
    (mode_tile "btn_proj_h_all"  dis-proj)
    (mode_tile "tog_proj_fit"    dis-proj)
    (mode_tile "edit_proj_maxw"  dis-pmw)
    (mode_tile "btn_meas_proj_w" dis-proj)
    (mode_tile "edit_size"       dis-size)
    (mode_tile "pop_size_pre"    dis-size)
    (mode_tile "btn_size_all"    dis-size)
    (mode_tile "btn_size_from"   dis-size)
    (mode_tile "edit_date"       dis-date)
    (mode_tile "btn_date_now"    dis-date)
    (mode_tile "btn_date_all"    dis-date)
    (mode_tile "btn_date_from"   dis-date)
  )

  (defun focus-first-enabled-edit ()
    (cond
      (name-tag (mode_tile "edit_name" 2))
      (no-tag   (mode_tile "edit_no"   2))
      (proj-tag (mode_tile "edit_proj" 2))
      (size-tag (mode_tile "edit_size" 2))
      (date-tag (mode_tile "edit_date" 2))
    )
  )

  ;; 批量应用当前行的指定字段值到全部或当前项向下
  (defun apply-field-batch (key start-row / val i cnt new-rows r)
    (save-editor-fields)
    (if (null (tag-for-key key))
      (set_tile "status_txt" (strcat "【提示】" (field-label-cn key) "尚未映射属性标记。"))
      (progn
        (setq val      (tbp:row-cur (nth cur-idx rows) key)
              i        0
              cnt      0
              new-rows nil)
        (foreach r rows
          (if (>= i start-row)
            (setq new-rows (cons (tbp:row-set-cur r key val) new-rows)
                  cnt (1+ cnt))
            (setq new-rows (cons r new-rows))
          )
          (setq i (1+ i))
        )
        (setq rows (reverse new-rows))
        (recompute-all-caches)
        (refresh-list)
        (load-editor-fields)
        (set_tile "status_txt"
          (strcat "已将" (field-label-cn key) "「" val "」应用到 "
                  (if (= start-row 0) "全部 " "当前项及以下 ")
                  (itoa cnt) " 个图框，确认无误请点击「更新到图框」。"))
      )
    )
  )

  ;; 将当前选中行的图名或工程名字高应用到全部图框
  (defun apply-height-all (fkey / h-key h-val new-rows r)
    (save-editor-fields)
    (setq h-key (strcat fkey "_H")
          h-val (tbp:parse-pos-real (get_tile (if (= fkey "NAME") "edit_name_h" "edit_proj_h"))))
    (cond
      ((null (tag-for-key fkey))
       (set_tile "status_txt" (strcat "【提示】" (field-label-cn fkey) "尚未映射属性标记。"))
      )
      ((null h-val)
       (set_tile "status_txt" (strcat "【提示】请输入大于 0 的有效" (field-label-cn fkey) "字高。"))
       (mode_tile (if (= fkey "NAME") "edit_name_h" "edit_proj_h") 2)
      )
      (T
       (setq new-rows nil)
       (foreach r rows
         (setq new-rows (cons (tbp:row-set-cur r h-key h-val) new-rows))
       )
       (setq rows (reverse new-rows))
       (recompute-all-caches)
       (refresh-list)
       (load-editor-fields)
       (set_tile "status_txt"
         (strcat "已将" (field-label-cn fkey) "字高「" (tbp:fmt-num h-val 2)
                 "」应用到全部 " (itoa total) " 个图框。"))
      )
    )
  )

  ;; 执行图号批量递增
  (defun do-increment (start-row / s-start s-step parsed step-val i new-rows r gen-no cnt)
    (save-editor-fields)
    (if (null no-tag)
      (set_tile "status_txt" "【提示】图号尚未映射属性标记。")
      (progn
        (setq s-start   (tbp:trim (get_tile "inc_start"))
              s-step    (tbp:trim (get_tile "inc_step"))
              inc-start s-start
              inc-step  s-step
              parsed    (tbp:parse-dwgno s-start)
              step-val  (tbp:parse-int s-step))
        (cond
          ((null parsed)
           (set_tile "status_txt" "【提示】起始图号中未检测到数字，请输入含数字的图号（如 A-01、建施-001）。")
           (mode_tile "inc_start" 2)
          )
          ((null step-val)
           (set_tile "status_txt" "【提示】步长必须为整数（如 1、2、-1）。")
           (mode_tile "inc_step" 2)
          )
          (T
           (setq i 0 cnt 0 new-rows nil)
           (foreach r rows
             (if (>= i start-row)
               (setq gen-no   (tbp:format-dwgno parsed (- i start-row) step-val)
                     new-rows (cons (tbp:row-set-cur r "NO" gen-no) new-rows)
                     cnt      (1+ cnt))
               (setq new-rows (cons r new-rows))
             )
             (setq i (1+ i))
           )
           (setq rows (reverse new-rows))
           (recompute-all-caches)
           (refresh-list)
           (load-editor-fields)
           (set_tile "status_txt"
             (strcat "已对 " (itoa cnt) " 个图框完成图号递增预览（步长 " (itoa step-val)
                     "），确认无误请点击「更新到图框」。"))
          )
        )
      )
    )
  )

  ;; 面板内批量查找替换（GBK 双字节安全，支持全字段或指定单字段）
  (defun do-find-replace (/ f-idx f-find f-repl target-keys k hit-cnt row-cnt new-rows r nr row-hit rres)
    (save-editor-fields)
    (setq f-idx        (atoi (get_tile "pop_fr_field"))
          f-find       (get_tile "edit_fr_find")
          f-repl       (get_tile "edit_fr_repl")
          fr-field-idx f-idx
          fr-find      f-find
          fr-repl      f-repl)
    (if (= f-find "")
      (progn
        (set_tile "status_txt" "【提示】请输入需要「查找」的文字内容。")
        (mode_tile "edit_fr_find" 2)
      )
      (progn
        (setq target-keys
          (cond
            ((= f-idx 1) (if no-tag   '("NO")   nil))
            ((= f-idx 2) (if name-tag '("NAME") nil))
            ((= f-idx 3) (if proj-tag '("PROJ") nil))
            ((= f-idx 4) (if size-tag '("SIZE") nil))
            ((= f-idx 5) (if date-tag '("DATE") nil))
            (T
             (vl-remove nil
               (list (if no-tag "NO") (if name-tag "NAME") (if proj-tag "PROJ")
                     (if size-tag "SIZE") (if date-tag "DATE"))))
          )
        )
        (if (null target-keys)
          (set_tile "status_txt" "【提示】所选替换范围尚未映射有效属性标记。")
          (progn
            (setq hit-cnt 0 row-cnt 0 new-rows nil)
            (foreach r rows
              (setq nr r row-hit nil)
              (foreach k target-keys
                (setq rres (tbp:str-replace-all (tbp:row-cur nr k) f-find f-repl))
                (if (> (nth 1 rres) 0)
                  (setq nr      (tbp:row-set-cur nr k (nth 0 rres))
                        hit-cnt (+ hit-cnt (nth 1 rres))
                        row-hit T)
                )
              )
              (if row-hit (setq row-cnt (1+ row-cnt)))
              (setq new-rows (cons nr new-rows))
            )
            (if (> hit-cnt 0)
              (progn
                (setq rows (reverse new-rows))
                (recompute-all-caches)
                (refresh-list)
                (load-editor-fields)
                (set_tile "status_txt"
                  (strcat "查找替换完成：共替换 " (itoa hit-cnt) " 处（涉及 "
                          (itoa row-cnt) " 张图框），确认无误请点击「更新到图框」。"))
              )
              (set_tile "status_txt"
                (strcat "未在「" (nth f-idx *TBP-FR-FIELDS*) "」中找到「" f-find "」。"))
            )
          )
        )
      )
    )
  )

  ;; 面板内按图号自然排序（再次点击可在升序/降序间切换）
  (defun do-sort-by-no (/ keyed sorted)
    (save-editor-fields)
    (if (null no-tag)
      (set_tile "status_txt" "【提示】图号尚未映射属性标记，无法按图号排序。")
      (progn
        (setq keyed
          (mapcar '(lambda (r) (cons (tbp:nat-key (tbp:row-cur r "NO")) r)) rows))
        (setq sorted
          (vl-sort keyed
            (if sort-no-desc
              '(lambda (a b) (tbp:nat-less-p (car b) (car a)))
              '(lambda (a b) (tbp:nat-less-p (car a) (car b)))
            )))
        (setq rows    (mapcar 'cdr sorted)
              cur-idx 0)
        (refresh-list)
        (load-editor-fields)
        (set_tile "status_txt"
          (strcat "已按图号自然顺序「" (if sort-no-desc "降序" "升序")
                  "」重排（共 " (itoa total) " 张，再次点击可切换升降序）。"))
        (setq sort-no-desc (not sort-no-desc))
      )
    )
  )

  ;; 面板内按图框坐标位置重排（先行后列 / 先列后行交替切换，保留所有未保存修改）
  (defun do-sort-by-pos (/ row-map sorted-blks new-rows b)
    (save-editor-fields)
    (setq row-map     (mapcar '(lambda (r) (cons (tbp:row-blk r) r)) rows)
          sorted-blks (tbp:sort-blocks (mapcar 'car row-map) pos-sort-mode)
          new-rows    nil)
    (foreach b sorted-blks
      (setq new-rows (cons (cdr (assoc b row-map)) new-rows))
    )
    (setq rows    (reverse new-rows)
          cur-idx 0)
    (refresh-list)
    (load-editor-fields)
    (set_tile "status_txt"
      (strcat "已按坐标「"
              (if (= pos-sort-mode "R") "先行后列(左上->右下)" "先列后行(左上->右下)")
              "」重排（再次点击可切换方向）。"))
    (setq pos-sort-mode (if (= pos-sort-mode "R") "C" "R"))
  )

  ;; 将所有已变更的属性文本、字高与自动缩字宽因子批量写入图框块（ActiveX UNDO 编组 + 缓存直写）
  (defun apply-updates-to-blocks (/ modified-cnt locked-cnt missing-cnt idx row blk atts cache
                                    block-updated block-locked block-missing
                                    fld-specs spec fkey ftag fcur forig
                                    eff eff-h eff-w orig-h orig-w need-upd wres
                                    new-rows synced-r fit-note)
    (vla-StartUndoMark doc)
    (setq undo-started T
          modified-cnt 0
          locked-cnt   0
          missing-cnt  0
          new-rows     nil
          fld-specs    (list (cons "NO"   no-tag)
                             (cons "NAME" name-tag)
                             (cons "PROJ" proj-tag)
                             (cons "SIZE" size-tag)
                             (cons "DATE" date-tag)))

    (princ "\n\n================ 图框更新汇总 ================")
    (setq idx 0)
    (foreach row rows
      (setq blk           (tbp:row-blk row)
            atts          (tbp:row-atts row)
            cache         (tbp:row-cache row)
            block-updated nil
            block-locked  nil
            block-missing nil
            synced-r      row
            fit-note      "")
      (foreach spec fld-specs
        (setq fkey (car spec)
              ftag (cdr spec))
        (if ftag
          (progn
            (setq fcur  (tbp:row-cur  row fkey)
                  forig (tbp:row-orig row fkey))
            (if (or (= fkey "NAME") (= fkey "PROJ"))
              (progn
                (setq eff    (if cache
                               (cdr (assoc (if (= fkey "NAME") "NAME_EFF" "PROJ_EFF") cache))
                               (calc-effective-text-fit row fkey))
                      eff-h  (nth 0 eff)
                      eff-w  (nth 1 eff)
                      orig-h (tbp:row-orig-num row (strcat fkey "_H") 0.0)
                      orig-w (tbp:row-orig-num row (strcat fkey "_W") 1.0)
                      need-upd (or (/= fcur forig)
                                   (and (> eff-h 0.0) (> (abs (- eff-h orig-h)) 1e-3))
                                   (and (> eff-w 0.0) (> (abs (- eff-w orig-w)) 1e-3))))
                (if need-upd
                  (progn
                    (setq wres (tbp:set-attrib-from-cache atts ftag fcur
                                 (if (> eff-h 0.0) eff-h nil)
                                 (if (> eff-w 0.0) eff-w nil)))
                    (cond
                      ((= wres 'OK)
                       (setq block-updated T
                             synced-r (tbp:row-set-both synced-r fkey fcur))
                       (if (> eff-h 0.0)
                         (setq synced-r (tbp:row-set-both synced-r (strcat fkey "_H") eff-h))
                       )
                       (if (> eff-w 0.0)
                         (setq synced-r (tbp:row-set-both synced-r (strcat fkey "_W") eff-w))
                       )
                       (if (nth 2 eff)
                         (setq fit-note
                           (strcat fit-note " [" (field-label-cn fkey) "缩字:宽"
                                   (tbp:fmt-num eff-w 2) "/高" (tbp:fmt-num eff-h 2) "]"))
                       )
                      )
                      ((= wres 'LOCKED)  (setq block-locked  T))
                      ((= wres 'MISSING) (setq block-missing T))
                    )
                  )
                )
              )
              (if (/= fcur forig)
                (progn
                  (setq wres (tbp:set-attrib-from-cache atts ftag fcur nil nil))
                  (cond
                    ((= wres 'OK)
                     (setq block-updated T
                           synced-r (tbp:row-set-both synced-r fkey fcur))
                    )
                    ((= wres 'LOCKED)  (setq block-locked  T))
                    ((= wres 'MISSING) (setq block-missing T))
                  )
                )
              )
            )
          )
        )
      )

      (if block-updated
        (progn
          (entupd blk)
          (setq modified-cnt (1+ modified-cnt))
        )
      )
      (if block-locked  (setq locked-cnt  (1+ locked-cnt)))
      (if block-missing (setq missing-cnt (1+ missing-cnt)))
      (setq new-rows (cons (recompute-row-cache synced-r) new-rows))

      (princ
        (strcat "\n  #" (tbp:pad-int (1+ idx) 2)
                (cond
                  ((and block-updated (not block-locked) (not block-missing)) " [已更新] ")
                  ((and block-updated (or block-locked block-missing))        " [部分更新] ")
                  (block-locked                                               " [写入失败-图层锁定] ")
                  (block-missing                                              " [跳过-块无对应属性] ")
                  (T                                                          " [未变更] ")
                )
                "图号:" (if no-tag   (tbp:row-cur row "NO")   "-")
                " | 规格:" (if size-tag (tbp:row-cur row "SIZE") "-")
                " | 日期:" (if date-tag (tbp:row-cur row "DATE") "-")
                " | 图名:" (if name-tag (tbp:row-cur row "NAME") "-")
                " | 工程名:" (if proj-tag (tbp:row-cur row "PROJ") "-")
                fit-note))
      (setq idx (1+ idx))
    )

    (setq rows (reverse new-rows))
    (recompute-all-caches)
    (vla-EndUndoMark doc)
    (setq undo-started nil)

    (princ (strcat "\n=============================================="
                   "\n共成功更新 " (itoa modified-cnt) " / " (itoa total) " 个图框块。"))
    (if (> locked-cnt 0)
      (princ (strcat "\n[注意] 有 " (itoa locked-cnt) " 个图框存在锁定图层属性未能写入，请解锁图层后重试。"))
    )
    (if (> missing-cnt 0)
      (princ (strcat "\n[提示] 有 " (itoa missing-cnt) " 个图框不包含部分已修改的属性标记，已跳过对应属性。"))
    )
    (princ "\n如需撤销属性修改，直接按 Ctrl+Z 即可。\n")
    modified-cnt
  )

  ;; 构造打印配置持久化 alist
  (defun build-plot-cfg-alist ()
    (list
      (cons "SAVE"       plt-save)
      (cons "FIXFONT"    plt-fixfont)
      (cons "MODE"       plt-mode)
      (cons "DEV"        plt-dev)
      (cons "AUTO_PAPER" plt-auto-paper)
      (cons "PAPER"      plt-paper)
      (cons "ORIENT"     plt-orient)
      (cons "SCALE_IDX"  plt-scale-idx)
      (cons "SCALE_VAL"  plt-scale-val)
      (cons "CTB"        plt-ctb)
      (cons "LW"         plt-lw)
      (cons "VERBOSE"    plt-verbose)
      (cons "DIR"        plt-dir)
      (cons "NAME_RULE"  plt-name-rule)
      (cons "OVERWRITE"  plt-overwrite)
      (cons "OPEN_DIR"   plt-open-dir)
    )
  )

  ;; 将持久化配置 alist 应用到当前打印变量
  (defun apply-plot-cfg-alist (cfg / p)
    (if (and (setq p (assoc "SAVE" cfg)) (member (cdr p) '("0" "1")))
      (setq plt-save (cdr p)))
    (if (and (setq p (assoc "FIXFONT" cfg)) (numberp (cdr p)) (>= (cdr p) 0) (<= (cdr p) 2))
      (setq plt-fixfont (cdr p)))
    (if (and (setq p (assoc "MODE" cfg)) (numberp (cdr p)) (member (cdr p) '(0 1)))
      (setq plt-mode (cdr p)))
    (if (and (setq p (assoc "DEV" cfg)) (= (type (cdr p)) 'STR) (/= (tbp:trim (cdr p)) ""))
      (setq plt-dev (cdr p)))
    (if (and (setq p (assoc "AUTO_PAPER" cfg)) (member (cdr p) '("0" "1")))
      (setq plt-auto-paper (cdr p)))
    (if (and (setq p (assoc "PAPER" cfg)) (= (type (cdr p)) 'STR) (/= (tbp:trim (cdr p)) ""))
      (setq plt-paper (cdr p)))
    (if (and (setq p (assoc "ORIENT" cfg)) (numberp (cdr p)) (>= (cdr p) 0) (<= (cdr p) 2))
      (setq plt-orient (cdr p)))
    (if (and (setq p (assoc "SCALE_IDX" cfg)) (numberp (cdr p)) (>= (cdr p) 0) (<= (cdr p) 5))
      (setq plt-scale-idx (cdr p)))
    (if (and (setq p (assoc "SCALE_VAL" cfg)) (= (type (cdr p)) 'STR) (/= (tbp:trim (cdr p)) ""))
      (setq plt-scale-val (cdr p)))
    (if (and (setq p (assoc "CTB" cfg)) (= (type (cdr p)) 'STR))
      (setq plt-ctb (cdr p)))
    (if (and (setq p (assoc "LW" cfg)) (member (cdr p) '("0" "1")))
      (setq plt-lw (cdr p)))
    (if (and (setq p (assoc "VERBOSE" cfg)) (member (cdr p) '("0" "1")))
      (setq plt-verbose (cdr p)))
    (if (and (setq p (assoc "DIR" cfg)) (= (type (cdr p)) 'STR) (/= (tbp:trim (cdr p)) ""))
      (setq plt-dir (tbp:norm-win-path (cdr p))))
    (if (and (setq p (assoc "NAME_RULE" cfg)) (numberp (cdr p)) (>= (cdr p) 0) (<= (cdr p) 3))
      (setq plt-name-rule (cdr p)))
    (if (and (setq p (assoc "OVERWRITE" cfg)) (member (cdr p) '("0" "1")))
      (setq plt-overwrite (cdr p)))
    (if (and (setq p (assoc "OPEN_DIR" cfg)) (member (cdr p) '("0" "1")))
      (setq plt-open-dir (cdr p)))
  )

  ;; 刷新选定设备的真实纸张下拉框，并自动校正中英文默认纸张名
  (defun refresh-device-media-ui (auto-fix-paper / paper-idx matched)
    (setq media-list     (tbp:enum-device-media lay-obj plt-dev)
          paper-pop-list (append media-list (list "(自定义纸张名)")))
    (if (and auto-fix-paper
             media-list
             (= (tbp:index-of-str media-list plt-paper -1) -1))
      (progn
        ;; 若当前默认纸张名不在该设备的真实纸张列表中（如 MM vs 毫米差异），自动匹配同规格真实纸张
        (setq matched (tbp:match-paper-smart
                        (if (tbp:size-code-from-str plt-paper) (tbp:size-code-from-str plt-paper) "A3")
                        plt-paper
                        media-list))
        (if (and matched (car matched) (/= (tbp:index-of-str media-list (car matched) -1) -1))
          (setq plt-paper (car matched))
        )
      )
    )
    (start_list "pop_plt_paper_pre" 3)
    (foreach it paper-pop-list (add_list it))
    (end_list)
    (setq paper-idx (tbp:index-of-str paper-pop-list plt-paper (1- (length paper-pop-list))))
    (set_tile "pop_plt_paper_pre" (itoa paper-idx))
    (set_tile "edit_plt_paper" plt-paper)
  )

  ;; 从打印面板读取全部控件值
  (defun sync-plot-vars-from-ui (/ v)
    (if (and (setq v (get_tile "tog_plt_save"))       (member v '("0" "1"))) (setq plt-save v))
    (if (and (setq v (get_tile "tog_plt_auto_paper")) (member v '("0" "1"))) (setq plt-auto-paper v))
    (if (and (setq v (get_tile "tog_plt_lw"))         (member v '("0" "1"))) (setq plt-lw v))
    (if (and (setq v (get_tile "tog_plt_verbose"))    (member v '("0" "1"))) (setq plt-verbose v))
    (if (and (setq v (get_tile "tog_plt_overwrite"))  (member v '("0" "1"))) (setq plt-overwrite v))
    (if (and (setq v (get_tile "tog_plt_open_dir"))   (member v '("0" "1"))) (setq plt-open-dir v))
    (if (and (setq v (get_tile "pop_plt_fixfont"))   (/= v "")) (setq plt-fixfont (atoi v)))
    (if (and (setq v (get_tile "pop_plt_scope"))     (/= v "")) (setq plt-scope (atoi v)))
    (if (and (setq v (get_tile "pop_plt_mode"))      (/= v "")) (setq plt-mode (atoi v)))
    (if (and (setq v (get_tile "pop_plt_orient"))    (/= v "")) (setq plt-orient (atoi v)))
    (if (and (setq v (get_tile "pop_plt_scale"))     (/= v "")) (setq plt-scale-idx (atoi v)))
    (if (and (setq v (get_tile "pop_plt_name_rule")) (/= v "")) (setq plt-name-rule (atoi v)))
    (setq plt-dev       (tbp:trim (get_tile "edit_plt_dev"))
          plt-paper     (tbp:trim (get_tile "edit_plt_paper"))
          plt-scale-val (tbp:trim (get_tile "edit_plt_scale"))
          plt-ctb       (tbp:trim (get_tile "edit_plt_ctb"))
          plt-dir       (tbp:norm-win-path (get_tile "edit_plt_dir")))
  )

  ;; 填充打印面板全部控件（含本机真实设备/纸张/样式列表）
  (defun apply-plot-vars-to-ui (/ dev-idx ctb-idx)
    (set_tile "tog_plt_save" (if (= plt-save "1") "1" "0"))

    (start_list "pop_plt_fixfont" 3)
    (add_list "保留CAD原字体(仅设PDFSHX=0)")
    (add_list "仅修复缺失字体(匹配Win11字体)")
    (add_list "强制转SHX矢量(乱码兜底)")
    (end_list)
    (set_tile "pop_plt_fixfont" (itoa plt-fixfont))

    (start_list "pop_plt_scope" 3)
    (add_list (strcat "全部图框 (共 " (itoa total) " 张)"))
    (add_list (strcat "仅当前选中图框 (第 " (itoa (1+ cur-idx)) " 张 - 试打验证)"))
    (add_list "指定起止序号")
    (end_list)
    (set_tile "pop_plt_scope" (itoa plt-scope))
    (set_tile "edit_plt_from" (itoa plt-from))
    (set_tile "edit_plt_to"   (itoa plt-to))

    (start_list "pop_plt_mode" 3)
    (add_list "导出 PDF 文件")
    (add_list "直接发送到打印机")
    (end_list)
    (set_tile "pop_plt_mode" (itoa plt-mode))

    ;; 本机真实设备列表；若默认 PDF PC3 不存在则自动回退到本机第一个可用设备
    (if (and (= plt-dev "AutoCAD PDF (High Quality Print).pc3")
             (= (tbp:index-of-str dev-list plt-dev -1) -1)
             (> (length dev-list) 1))
      (setq plt-dev (car dev-list))
    )
    (start_list "pop_plt_dev_pre" 3)
    (foreach it dev-list (add_list it))
    (end_list)
    (setq dev-idx (tbp:index-of-str dev-list plt-dev (1- (length dev-list))))
    (set_tile "pop_plt_dev_pre" (itoa dev-idx))
    (set_tile "edit_plt_dev" plt-dev)

    (set_tile "tog_plt_auto_paper" (if (= plt-auto-paper "1") "1" "0"))
    (refresh-device-media-ui T)

    (start_list "pop_plt_orient" 3)
    (add_list "自动(按图框宽高比)")
    (add_list "横向(Landscape)")
    (add_list "纵向(Portrait)")
    (end_list)
    (set_tile "pop_plt_orient" (itoa plt-orient))

    (start_list "pop_plt_scale" 3)
    (foreach it *TBP-PLT-SCALE-PRESETS* (add_list it))
    (end_list)
    (set_tile "pop_plt_scale" (itoa plt-scale-idx))
    (set_tile "edit_plt_scale" plt-scale-val)

    (start_list "pop_plt_ctb_pre" 3)
    (foreach it ctb-list (add_list it))
    (end_list)
    (setq ctb-idx (if (or (= plt-ctb ".") (= plt-ctb ""))
                    (tbp:index-of-str ctb-list "无(.)" (1- (length ctb-list)))
                    (tbp:index-of-str ctb-list plt-ctb (1- (length ctb-list)))))
    (set_tile "pop_plt_ctb_pre" (itoa ctb-idx))
    (set_tile "edit_plt_ctb" plt-ctb)

    (set_tile "tog_plt_lw"      (if (= plt-lw "1") "1" "0"))
    (set_tile "tog_plt_verbose" (if (= plt-verbose "1") "1" "0"))

    (set_tile "edit_plt_dir" plt-dir)
    (start_list "pop_plt_name_rule" 3)
    (add_list "序号_图号_图名.pdf")
    (add_list "图号_图名.pdf")
    (add_list "图号.pdf")
    (add_list "图名.pdf")
    (end_list)
    (set_tile "pop_plt_name_rule" (itoa plt-name-rule))
    (set_tile "tog_plt_overwrite" (if (= plt-overwrite "1") "1" "0"))
    (set_tile "tog_plt_open_dir"  (if (= plt-open-dir "1") "1" "0"))
  )

  ;; 同步批量打印子面板控件启用状态
  (defun sync-plot-enable-states (/ dis-range dis-scale dis-pdf)
    (setq dis-range (if (= plt-scope 2) 0 1)
          dis-scale (if (= plt-scale-idx 5) 0 1)
          dis-pdf   (if (= plt-mode 0) 0 1))
    (mode_tile "edit_plt_from"     dis-range)
    (mode_tile "edit_plt_to"       dis-range)
    (mode_tile "edit_plt_scale"    dis-scale)
    (mode_tile "pop_plt_fixfont"   dis-pdf)
    (mode_tile "edit_plt_dir"      dis-pdf)
    (mode_tile "btn_plt_browse"    dis-pdf)
    (mode_tile "pop_plt_name_rule" dis-pdf)
    (mode_tile "tog_plt_overwrite" dis-pdf)
    (mode_tile "tog_plt_open_dir"  dis-pdf)
  )

  ;; 实时预览本批图框待打印张数与图纸规格匹配情况
  (defun update-plot-status-preview (do-sync / idxs i v-from v-to c0 c1 c2 c3 c4 c-unk code r summary cnt-pfx)
    (if do-sync (sync-plot-vars-from-ui))
    (setq idxs nil)
    (cond
      ((= plt-scope 1) (setq idxs (list cur-idx)))
      ((= plt-scope 2)
       (setq v-from (if do-sync (tbp:parse-int (get_tile "edit_plt_from")) plt-from)
             v-to   (if do-sync (tbp:parse-int (get_tile "edit_plt_to"))   plt-to))
       (if (and v-from v-to (>= v-from 1) (<= v-to total) (<= v-from v-to))
         (progn
           (setq i (1- v-from))
           (while (< i v-to) (setq idxs (cons i idxs) i (1+ i)))
           (setq idxs (reverse idxs))
         )
       )
      )
      (T
       (setq i 0)
       (while (< i total) (setq idxs (cons i idxs) i (1+ i)))
       (setq idxs (reverse idxs))
      )
    )
    (setq cnt-pfx (strcat "本次待打印 " (itoa (length idxs)) " 张 | "))
    (if (/= plt-auto-paper "1")
      (set_tile "plt_status"
        (strcat cnt-pfx "全部统一使用默认纸张「" plt-paper "」。"))
      (if (null size-tag)
        (set_tile "plt_status"
          (strcat cnt-pfx "【注意】主面板未映射「图纸规格」属性，将全部回退使用默认纸张！"))
        (progn
          (setq c0 0 c1 0 c2 0 c3 0 c4 0 c-unk 0)
          (foreach i idxs
            (setq r    (nth i rows)
                  code (tbp:size-code-from-str (tbp:row-cur r "SIZE")))
            (cond
              ((= code "A0") (setq c0 (1+ c0)))
              ((= code "A1") (setq c1 (1+ c1)))
              ((= code "A2") (setq c2 (1+ c2)))
              ((= code "A3") (setq c3 (1+ c3)))
              ((= code "A4") (setq c4 (1+ c4)))
              (T             (setq c-unk (1+ c-unk)))
            )
          )
          (setq summary "")
          (if (> c0 0) (setq summary (strcat summary " A0x" (itoa c0))))
          (if (> c1 0) (setq summary (strcat summary " A1x" (itoa c1))))
          (if (> c2 0) (setq summary (strcat summary " A2x" (itoa c2))))
          (if (> c3 0) (setq summary (strcat summary " A3x" (itoa c3))))
          (if (> c4 0) (setq summary (strcat summary " A4x" (itoa c4))))
          (if (= summary "")
            (set_tile "plt_status"
              (strcat cnt-pfx "【注意】未识别到 A0~A4 规格，将全部回退使用默认纸张！"))
            (set_tile "plt_status"
              (strcat cnt-pfx "规格匹配:" summary
                      (if (> c-unk 0) (strcat " | 未识别回退默认x" (itoa c-unk)) " | 全部已匹配")))
          )
        )
      )
    )
  )

  ;; 运行「批量打印」子面板，返回 1 表示开始打印，0 表示返回主面板
  (defun run-plot-dialog (/ dirty-cnt res v-from v-to saved-p loaded-cfg picked-dir ctb-sel)
    ;; 首次打开时动态读取本机真实打印机/PC3与打印样式表
    (if (null dev-list) (setq dev-list (tbp:enum-plot-devices lay-obj)))
    (if (null ctb-list) (setq ctb-list (tbp:enum-plot-styles  lay-obj)))

    (if (not (new_dialog "tb_plot_panel" dcl-id))
      (progn
        (princ "\n[错误] 无法初始化批量打印面板。")
        0
      )
      (progn
        (setq dirty-cnt (count-dirty-rows))
        (set_tile "plt_info"
          (strcat "共获取 " (itoa total) " 张图框（当前选中第 " (itoa (1+ cur-idx))
                  " 张） | 待保存修改: " (itoa dirty-cnt) " 张"
                  " | 当前空间: " (if (= (getvar "TILEMODE") 1) "模型空间" (strcat "布局 " (getvar "CTAB")))))

        (apply-plot-vars-to-ui)
        (sync-plot-enable-states)
        (update-plot-status-preview nil)

        ;; ---- 子面板事件绑定 ----
        (action_tile "tog_plt_save"    "(setq plt-save $value)")
        (action_tile "pop_plt_fixfont" "(setq plt-fixfont (atoi $value))")
        (action_tile "pop_plt_scope"
          "(progn
             (setq plt-scope (atoi $value))
             (sync-plot-enable-states)
             (update-plot-status-preview T)
           )"
        )
        (action_tile "edit_plt_from" "(update-plot-status-preview T)")
        (action_tile "edit_plt_to"   "(update-plot-status-preview T)")
        (action_tile "pop_plt_mode"
          "(progn
             (setq plt-mode (atoi $value))
             (sync-plot-enable-states)
           )"
        )
        (action_tile "pop_plt_dev_pre"
          "(if (< (atoi $value) (1- (length dev-list)))
             (progn
               (setq plt-dev (nth (atoi $value) dev-list))
               (set_tile \"edit_plt_dev\" plt-dev)
               (refresh-device-media-ui T)
               (update-plot-status-preview T)
             )
           )"
        )
        (action_tile "edit_plt_dev"
          "(if (and (/= (tbp:trim $value) \"\")
                    (/= (strcase (tbp:trim $value)) (strcase plt-dev)))
             (progn
               (setq plt-dev (tbp:trim $value))
               (refresh-device-media-ui T)
               (update-plot-status-preview T)
             )
           )"
        )
        (action_tile "tog_plt_auto_paper"
          "(progn
             (setq plt-auto-paper $value)
             (update-plot-status-preview T)
           )"
        )
        (action_tile "pop_plt_paper_pre"
          "(if (< (atoi $value) (1- (length paper-pop-list)))
             (progn
               (setq plt-paper (nth (atoi $value) paper-pop-list))
               (set_tile \"edit_plt_paper\" plt-paper)
               (update-plot-status-preview T)
             )
           )"
        )
        (action_tile "edit_plt_paper" "(update-plot-status-preview T)")
        (action_tile "pop_plt_orient" "(setq plt-orient (atoi $value))")
        (action_tile "pop_plt_scale"
          "(progn
             (setq plt-scale-idx (atoi $value))
             (cond
               ((= plt-scale-idx 0) (setq plt-scale-val \"F\"))
               ((< plt-scale-idx 5) (setq plt-scale-val (nth plt-scale-idx *TBP-PLT-SCALE-PRESETS*)))
             )
             (set_tile \"edit_plt_scale\" plt-scale-val)
             (sync-plot-enable-states)
           )"
        )
        (action_tile "pop_plt_ctb_pre"
          "(progn
             (setq ctb-sel (nth (atoi $value) ctb-list))
             (cond
               ((= ctb-sel \"无(.)\")
                (setq plt-ctb \".\")
                (set_tile \"edit_plt_ctb\" \".\"))
               ((/= ctb-sel \"(自定义样式)\")
                (setq plt-ctb ctb-sel)
                (set_tile \"edit_plt_ctb\" plt-ctb))
             )
           )"
        )
        (action_tile "tog_plt_lw"        "(setq plt-lw $value)")
        (action_tile "tog_plt_verbose"   "(setq plt-verbose $value)")
        (action_tile "pop_plt_name_rule" "(setq plt-name-rule (atoi $value))")
        (action_tile "tog_plt_overwrite" "(setq plt-overwrite $value)")
        (action_tile "tog_plt_open_dir"  "(setq plt-open-dir $value)")

        ;; Windows 原生文件夹浏览选择
        (action_tile "btn_plt_browse"
          "(progn
             (setq picked-dir (tbp:browse-folder \"请选择 PDF 批量输出目录\"))
             (if picked-dir
               (progn
                 (setq plt-dir picked-dir)
                 (set_tile \"edit_plt_dir\" plt-dir)
                 (set_tile \"plt_status\" (strcat \"已选择输出目录: \" plt-dir))
               )
             )
           )"
        )

        ;; 保存当前打印设置到磁盘配置文件
        (action_tile "btn_plt_save_cfg"
          "(progn
             (sync-plot-vars-from-ui)
             (setq saved-p (tbp:save-plot-cfg (build-plot-cfg-alist)))
             (if saved-p
               (set_tile \"plt_status\" \"已保存当前打印设置，下次可点「按上次打印设置」一键载入。\")
               (set_tile \"plt_status\" \"【错误】保存打印设置文件失败，请检查目录写权限。\")
             )
           )"
        )

        ;; 按上次保存的打印设置一键载入全部参数
        (action_tile "btn_plt_load_cfg"
          "(progn
             (setq loaded-cfg (tbp:load-plot-cfg))
             (if loaded-cfg
               (progn
                 (apply-plot-cfg-alist loaded-cfg)
                 (apply-plot-vars-to-ui)
                 (sync-plot-enable-states)
                 (update-plot-status-preview nil)
                 (set_tile \"plt_status\" \"已按上次保存的打印设置载入全部参数。\")
               )
               (set_tile \"plt_status\" \"【提示】未找到已保存的打印设置，请先调整参数后点击「保存打印设置」。\")
             )
           )"
        )

        (action_tile "btn_plt_run"
          "(progn
             (sync-plot-vars-from-ui)
             (setq v-from (tbp:parse-int (get_tile \"edit_plt_from\"))
                   v-to   (tbp:parse-int (get_tile \"edit_plt_to\")))
             (cond
               ((and (= plt-save \"1\") (find-dup-tag))
                (set_tile \"plt_status\"
                  (strcat \"【无法打印】主面板存在重复属性标记「\" (find-dup-tag) \"」，请先返回修正或取消打印前更新！\"))
               )
               ((= plt-dev \"\")
                (set_tile \"plt_status\" \"【提示】请输入或选择有效的输出设备名称。\")
                (mode_tile \"edit_plt_dev\" 2)
               )
               ((= plt-paper \"\")
                (set_tile \"plt_status\" \"【提示】请输入或选择默认纸张名称。\")
                (mode_tile \"edit_plt_paper\" 2)
               )
               ((and (= plt-mode 0) (= plt-dir \"\"))
                (set_tile \"plt_status\" \"【提示】请输入或浏览选择 PDF 输出目录路径。\")
                (mode_tile \"edit_plt_dir\" 2)
               )
               ((and (= plt-scope 2)
                     (or (null v-from) (null v-to) (< v-from 1) (> v-to total) (> v-from v-to)))
                (set_tile \"plt_status\"
                  (strcat \"【提示】起止序号无效，请输入 1 ~ \" (itoa total) \" 且起始 <= 结束。\"))
                (mode_tile \"edit_plt_from\" 2)
               )
               (T
                (if (= plt-scope 2)
                  (setq plt-from v-from plt-to v-to)
                )
                (tbp:save-plot-cfg (build-plot-cfg-alist))
                (done_dialog 1)
               )
             )
           )"
        )
        (action_tile "btn_plt_back"
          "(progn
             (sync-plot-vars-from-ui)
             (done_dialog 0)
           )"
        )

        (setq res (start_dialog))
        ;; 保存会话记忆参数
        (setq *TBP-PLT-SAVE*       plt-save
              *TBP-PLT-FIXFONT*    plt-fixfont
              *TBP-PLT-SCOPE*      plt-scope
              *TBP-PLT-MODE*       plt-mode
              *TBP-PLT-DEV*        plt-dev
              *TBP-PLT-AUTO-PAPER* plt-auto-paper
              *TBP-PLT-PAPER*      plt-paper
              *TBP-PLT-ORIENT*     plt-orient
              *TBP-PLT-SCALE-IDX*  plt-scale-idx
              *TBP-PLT-SCALE-VAL*  plt-scale-val
              *TBP-PLT-CTB*        plt-ctb
              *TBP-PLT-LW*         plt-lw
              *TBP-PLT-VERBOSE*    plt-verbose
              *TBP-PLT-DIR*        plt-dir
              *TBP-PLT-NAME-RULE*  plt-name-rule
              *TBP-PLT-OVERWRITE*  plt-overwrite
              *TBP-PLT-OPEN-DIR*   plt-open-dir)
        res
      )
    )
  )

  ;; -------------------- 主流程开始 --------------------
  (setq *TBP-BBOX-CACHE* nil
        acad             (vlax-get-acad-object)
        doc              (vla-get-ActiveDocument acad)
        lay-obj          (vla-get-ActiveLayout doc)
        old-cmdecho      (getvar "CMDECHO")
        old-bgplot       nil
        undo-started     nil
        zoomed-p         nil
        pdf-font-state   nil
        dev-list         nil
        ctb-list         nil
        media-list       nil
        paper-pop-list   nil
        dcl-id           -1)

  (princ "\n=== 图框属性批量修改与打印面板 (Windows 11 / AutoCAD 2020) ===")

  ;; 第 1 步：批量获取图框块
  (setq blk-list (tbp:select-blocks))
  (if (or (null blk-list) (= (setq total (length blk-list)) 0))
    (progn
      (princ "\n未获取到带属性的图框块，命令结束。")
      (princ)
    )
    (progn
      ;; 第 2 步：单次遍历缓存全部块属性，并汇总属性标记
      (setq blk-att-pairs (mapcar '(lambda (b) (cons b (tbp:get-attribs b))) blk-list)
            all-tags      nil
            used-idxs     nil)
      (foreach pair blk-att-pairs
        (foreach it (cdr pair)
          (if (and (/= (nth 2 it) "") (not (member (nth 1 it) used-idxs)))
            (setq all-tags  (cons (nth 2 it) all-tags)
                  used-idxs (cons (nth 1 it) used-idxs))
          )
        )
      )
      (setq all-tags (reverse all-tags))

      (if (null all-tags)
        (princ "\n所选图框块中未检测到任何属性 (ATTRIB)。")
        (progn
          (setq popup-items (cons "(不修改)" all-tags)
                used-idxs   nil)

          (setq no-pop-idx (tbp:find-tag-popup-idx all-tags *TBP-NO-TAGS* used-idxs))
          (if (> no-pop-idx 0) (setq used-idxs (cons no-pop-idx used-idxs)))

          (setq name-pop-idx (tbp:find-tag-popup-idx all-tags *TBP-NAME-TAGS* used-idxs))
          (if (> name-pop-idx 0) (setq used-idxs (cons name-pop-idx used-idxs)))

          (setq proj-pop-idx (tbp:find-tag-popup-idx all-tags *TBP-PROJ-TAGS* used-idxs))
          (if (> proj-pop-idx 0) (setq used-idxs (cons proj-pop-idx used-idxs)))

          (setq size-pop-idx (tbp:find-tag-popup-idx all-tags *TBP-SIZE-TAGS* used-idxs))
          (if (> size-pop-idx 0) (setq used-idxs (cons size-pop-idx used-idxs)))

          (setq date-pop-idx (tbp:find-tag-popup-idx all-tags *TBP-DATE-TAGS* used-idxs))
          (if (> date-pop-idx 0) (setq used-idxs (cons date-pop-idx used-idxs)))

          (if (and (= no-pop-idx 0) (>= (length all-tags) 1))
            (progn
              (setq no-pop-idx 1)
              (while (and (<= no-pop-idx (length all-tags)) (member no-pop-idx used-idxs))
                (setq no-pop-idx (1+ no-pop-idx))
              )
              (if (> no-pop-idx (length all-tags))
                (setq no-pop-idx 0)
                (setq used-idxs (cons no-pop-idx used-idxs))
              )
            )
          )
          (if (and (= name-pop-idx 0) (>= (length all-tags) 2))
            (progn
              (setq name-pop-idx 1)
              (while (and (<= name-pop-idx (length all-tags)) (member name-pop-idx used-idxs))
                (setq name-pop-idx (1+ name-pop-idx))
              )
              (if (> name-pop-idx (length all-tags))
                (setq name-pop-idx 0)
                (setq used-idxs (cons name-pop-idx used-idxs))
              )
            )
          )

          (setq no-tag              (if (> no-pop-idx 0)   (nth no-pop-idx popup-items)   nil)
                name-tag            (if (> name-pop-idx 0) (nth name-pop-idx popup-items) nil)
                proj-tag            (if (> proj-pop-idx 0) (nth proj-pop-idx popup-items) nil)
                size-tag            (if (> size-pop-idx 0) (nth size-pop-idx popup-items) nil)
                date-tag            (if (> date-pop-idx 0) (nth date-pop-idx popup-items) nil)
                name-fit-on         *TBP-SESS-NAME-FIT*
                name-norm-maxw      *TBP-SESS-NAME-MAXW*
                proj-fit-on         *TBP-SESS-PROJ-FIT*
                proj-norm-maxw      *TBP-SESS-PROJ-MAXW*
                cached-name-fit-cnt 0
                cached-proj-fit-cnt 0
                cur-idx             0
                inc-step            "1"
                fr-field-idx        0
                fr-find             ""
                fr-repl             ""
                sort-no-desc        nil
                pos-sort-mode       "R")
          (rebuild-rows)

          ;; 初始化批量打印会话默认值（打印范围默认「全部图框」）
          (setq plt-save       *TBP-PLT-SAVE*
                plt-fixfont    *TBP-PLT-FIXFONT*
                plt-scope      0
                plt-from       1
                plt-to         total
                plt-mode       *TBP-PLT-MODE*
                plt-dev        *TBP-PLT-DEV*
                plt-auto-paper *TBP-PLT-AUTO-PAPER*
                plt-paper      *TBP-PLT-PAPER*
                plt-orient     *TBP-PLT-ORIENT*
                plt-scale-idx  *TBP-PLT-SCALE-IDX*
                plt-scale-val  *TBP-PLT-SCALE-VAL*
                plt-ctb        *TBP-PLT-CTB*
                plt-lw         *TBP-PLT-LW*
                plt-verbose    *TBP-PLT-VERBOSE*
                plt-dir        (if (and *TBP-PLT-DIR* (/= (tbp:trim *TBP-PLT-DIR*) ""))
                                 (tbp:norm-win-path *TBP-PLT-DIR*)
                                 (tbp:default-pdf-dir))
                plt-name-rule  *TBP-PLT-NAME-RULE*
                plt-overwrite  *TBP-PLT-OVERWRITE*
                plt-open-dir   *TBP-PLT-OPEN-DIR*)

          ;; 初始化起始图号输入框
          (setq inc-start (if no-tag (tbp:trim (tbp:row-cur (car rows) "NO")) ""))
          (if (or (= inc-start "") (null (tbp:parse-dwgno inc-start)))
            (setq inc-start "A-01")
          )

          ;; 第 3 步：加载中文 GBK 面板 DCL
          (setq dcl-id (tbp:load-panel-dcl))
          (if (< dcl-id 0)
            (princ "\n[错误] 无法加载面板 DCL 文件。")
            (progn
              ;; 面板循环状态码:
              ;;   2 = 定位查看后返回
              ;;   3 = 图上量取【图名】格宽后返回
              ;;   4 = 图上量取【工程名】格宽后返回
              ;;   5 = 打开【批量打印】子面板（返回主面板继续或转入打印 6）
              ;;   1 = 更新到图框并退出
              ;;   6 = 执行批量打印并退出
              ;;   0 = 取消退出
              (setq dlg-status 2)
              (while (member dlg-status '(2 3 4 5))
                (if (not (new_dialog "tb_panel" dcl-id))
                  (progn
                    (princ "\n[错误] 初始化面板失败。")
                    (setq dlg-status 0)
                  )
                  (progn
                    ;; 填充 5 个属性标记下拉列表
                    (foreach pair (list (cons "pop_no"   no-pop-idx)
                                        (cons "pop_name" name-pop-idx)
                                        (cons "pop_proj" proj-pop-idx)
                                        (cons "pop_size" size-pop-idx)
                                        (cons "pop_date" date-pop-idx))
                      (start_list (car pair) 3)
                      (foreach it popup-items (add_list it))
                      (end_list)
                      (set_tile (car pair) (itoa (cdr pair)))
                    )

                    ;; 填充常用图纸规格快捷下拉列表
                    (start_list "pop_size_pre" 3)
                    (foreach it *TBP-SIZE-PRESETS* (add_list it))
                    (end_list)
                    (set_tile "pop_size_pre" "0")

                    ;; 填充查找替换范围下拉列表
                    (start_list "pop_fr_field" 3)
                    (foreach it *TBP-FR-FIELDS* (add_list it))
                    (end_list)
                    (set_tile "pop_fr_field" (itoa fr-field-idx))
                    (set_tile "edit_fr_find" fr-find)
                    (set_tile "edit_fr_repl" fr-repl)

                    ;; 填充图框列表与编辑区域
                    (refresh-list)
                    (load-editor-fields)
                    (set_tile "inc_start" inc-start)
                    (set_tile "inc_step"  inc-step)
                    (sync-enable-states)

                    ;; ---- 绑定属性映射下拉框事件 ----
                    (action_tile "pop_no"
                      "(progn
                         (save-editor-fields)
                         (setq no-pop-idx (atoi $value)
                               no-tag (if (> no-pop-idx 0) (nth no-pop-idx popup-items) nil))
                         (reload-field-from-blocks \"NO\")
                         (if (and no-tag (tbp:parse-dwgno (tbp:trim (tbp:row-cur (car rows) \"NO\"))))
                           (progn
                             (setq inc-start (tbp:trim (tbp:row-cur (car rows) \"NO\")))
                             (set_tile \"inc_start\" inc-start)
                           )
                         )
                         (refresh-list)
                         (load-editor-fields)
                         (sync-enable-states)
                       )"
                    )
                    (action_tile "pop_name"
                      "(progn
                         (save-editor-fields)
                         (setq name-pop-idx (atoi $value)
                               name-tag (if (> name-pop-idx 0) (nth name-pop-idx popup-items) nil))
                         (reload-field-from-blocks \"NAME\")
                         (refresh-list)
                         (load-editor-fields)
                         (sync-enable-states)
                       )"
                    )
                    (action_tile "pop_proj"
                      "(progn
                         (save-editor-fields)
                         (setq proj-pop-idx (atoi $value)
                               proj-tag (if (> proj-pop-idx 0) (nth proj-pop-idx popup-items) nil))
                         (reload-field-from-blocks \"PROJ\")
                         (refresh-list)
                         (load-editor-fields)
                         (sync-enable-states)
                       )"
                    )
                    (action_tile "pop_size"
                      "(progn
                         (save-editor-fields)
                         (setq size-pop-idx (atoi $value)
                               size-tag (if (> size-pop-idx 0) (nth size-pop-idx popup-items) nil))
                         (reload-field-from-blocks \"SIZE\")
                         (refresh-list)
                         (load-editor-fields)
                         (sync-enable-states)
                       )"
                    )
                    (action_tile "pop_date"
                      "(progn
                         (save-editor-fields)
                         (setq date-pop-idx (atoi $value)
                               date-tag (if (> date-pop-idx 0) (nth date-pop-idx popup-items) nil))
                         (reload-field-from-blocks \"DATE\")
                         (refresh-list)
                         (load-editor-fields)
                         (sync-enable-states)
                       )"
                    )

                    ;; ---- 绑定图框列表事件 ----
                    (action_tile "blk_list"
                      "(if (and $value (/= $value \"\"))
                         (progn
                           (save-editor-fields)
                           (setq cur-idx (atoi $value))
                           (load-editor-fields)
                           (if (= $reason 4) (focus-first-enabled-edit))
                         )
                       )"
                    )

                    ;; ---- 绑定编辑框与字高事件 ----
                    (action_tile "edit_no"
                      "(progn
                         (save-editor-fields)
                         (if (and (= $reason 1) name-tag)
                           (mode_tile \"edit_name\" 2)
                         )
                       )"
                    )
                    (action_tile "edit_name"
                      "(progn
                         (save-editor-fields)
                         (if (= $reason 1)
                           (if (< cur-idx (1- total))
                             (progn
                               (setq cur-idx (1+ cur-idx))
                               (set_tile \"blk_list\" (itoa cur-idx))
                               (load-editor-fields)
                               (mode_tile \"edit_name\" 2)
                             )
                             (progn
                               (load-editor-fields)
                               (set_tile \"status_txt\" \"已编辑到最后一张图框，点击「更新到图框」或「批量打印」。\")
                             )
                           )
                           (load-editor-fields)
                         )
                       )"
                    )
                    (action_tile "edit_name_h"    "(progn (save-editor-fields) (load-editor-fields))")
                    (action_tile "btn_name_h_all" "(apply-height-all \"NAME\")")
                    (action_tile "edit_proj"      "(progn (save-editor-fields) (load-editor-fields))")
                    (action_tile "edit_proj_h"    "(progn (save-editor-fields) (load-editor-fields))")
                    (action_tile "btn_proj_h_all" "(apply-height-all \"PROJ\")")
                    (action_tile "edit_size"      "(save-editor-fields)")
                    (action_tile "edit_date"      "(save-editor-fields)")

                    ;; ---- 原生复选框：超框自动缩字、格宽输入与图上量取 ----
                    (action_tile "tog_name_fit"
                      "(progn
                         (setq name-fit-on $value
                               *TBP-SESS-NAME-FIT* name-fit-on)
                         (recompute-all-caches)
                         (sync-enable-states)
                         (refresh-list)
                         (load-editor-fields)
                         (if (and (= name-fit-on \"1\") (<= name-norm-maxw 0.0))
                           (progn
                             (set_tile \"status_txt\" \"【提示】请输入图名「格宽」或点击「图上量取」以启用图名超框自动缩字。\")
                             (mode_tile \"edit_name_maxw\" 2)
                           )
                         )
                       )"
                    )
                    (action_tile "edit_name_maxw"
                      "(progn
                         (save-editor-fields)
                         (if (and (> name-norm-maxw 0.0) (= name-fit-on \"0\"))
                           (progn
                             (setq name-fit-on \"1\" *TBP-SESS-NAME-FIT* \"1\")
                             (recompute-all-caches)
                             (refresh-list)
                           )
                         )
                         (sync-enable-states)
                         (load-editor-fields)
                       )"
                    )
                    (action_tile "btn_meas_name_w"
                      "(progn
                         (save-editor-fields)
                         (setq inc-start    (get_tile \"inc_start\")
                               inc-step     (get_tile \"inc_step\")
                               fr-field-idx (atoi (get_tile \"pop_fr_field\"))
                               fr-find      (get_tile \"edit_fr_find\")
                               fr-repl      (get_tile \"edit_fr_repl\"))
                         (done_dialog 3)
                       )"
                    )

                    (action_tile "tog_proj_fit"
                      "(progn
                         (setq proj-fit-on $value
                               *TBP-SESS-PROJ-FIT* proj-fit-on)
                         (recompute-all-caches)
                         (sync-enable-states)
                         (refresh-list)
                         (load-editor-fields)
                         (if (and (= proj-fit-on \"1\") (<= proj-norm-maxw 0.0))
                           (progn
                             (set_tile \"status_txt\" \"【提示】请输入工程名「格宽」或点击「图上量取」以启用工程名超框自动缩字。\")
                             (mode_tile \"edit_proj_maxw\" 2)
                           )
                         )
                       )"
                    )
                    (action_tile "edit_proj_maxw"
                      "(progn
                         (save-editor-fields)
                         (if (and (> proj-norm-maxw 0.0) (= proj-fit-on \"0\"))
                           (progn
                             (setq proj-fit-on \"1\" *TBP-SESS-PROJ-FIT* \"1\")
                             (recompute-all-caches)
                             (refresh-list)
                           )
                         )
                         (sync-enable-states)
                         (load-editor-fields)
                       )"
                    )
                    (action_tile "btn_meas_proj_w"
                      "(progn
                         (save-editor-fields)
                         (setq inc-start    (get_tile \"inc_start\")
                               inc-step     (get_tile \"inc_step\")
                               fr-field-idx (atoi (get_tile \"pop_fr_field\"))
                               fr-find      (get_tile \"edit_fr_find\")
                               fr-repl      (get_tile \"edit_fr_repl\"))
                         (done_dialog 4)
                       )"
                    )

                    ;; 图纸规格快捷下拉
                    (action_tile "pop_size_pre"
                      "(if (and $value (> (atoi $value) 0))
                         (progn
                           (set_tile \"edit_size\" (nth (atoi $value) *TBP-SIZE-PRESETS*))
                           (set_tile \"pop_size_pre\" \"0\")
                           (save-editor-fields)
                           (set_tile \"status_txt\" \"已填入所选图纸规格，可点击右侧「全部应用」同步到全部图框。\")
                         )
                       )"
                    )

                    ;; 日期快捷填入当前年月 (YYYY.MM)
                    (action_tile "btn_date_now"
                      "(progn
                         (set_tile \"edit_date\" (tbp:today-ym))
                         (save-editor-fields)
                         (set_tile \"status_txt\" (strcat \"已填入本月日期「\" (tbp:today-ym) \"」，可点击右侧「全部应用」同步到全部图框。\"))
                       )"
                    )

                    ;; 工程名 / 图纸规格 / 日期一键批量应用
                    (action_tile "btn_proj_all"  "(apply-field-batch \"PROJ\" 0)")
                    (action_tile "btn_proj_from" "(apply-field-batch \"PROJ\" cur-idx)")
                    (action_tile "btn_size_all"  "(apply-field-batch \"SIZE\" 0)")
                    (action_tile "btn_size_from" "(apply-field-batch \"SIZE\" cur-idx)")
                    (action_tile "btn_date_all"  "(apply-field-batch \"DATE\" 0)")
                    (action_tile "btn_date_from" "(apply-field-batch \"DATE\" cur-idx)")

                    ;; ---- 上一张 / 下一张 ----
                    (action_tile "btn_prev"
                      "(progn
                         (save-editor-fields)
                         (if (> cur-idx 0)
                           (progn
                             (setq cur-idx (1- cur-idx))
                             (set_tile \"blk_list\" (itoa cur-idx))
                             (load-editor-fields)
                           )
                         )
                       )"
                    )
                    (action_tile "btn_next"
                      "(progn
                         (save-editor-fields)
                         (if (< cur-idx (1- total))
                           (progn
                             (setq cur-idx (1+ cur-idx))
                             (set_tile \"blk_list\" (itoa cur-idx))
                             (load-editor-fields)
                           )
                         )
                       )"
                    )

                    ;; ---- 上移 / 下移 / 按图号排 / 按位置排 ----
                    (action_tile "btn_up"
                      "(progn
                         (save-editor-fields)
                         (if (> cur-idx 0)
                           (progn
                             (setq rows    (tbp:swap-nth rows cur-idx (1- cur-idx))
                                   cur-idx (1- cur-idx))
                             (refresh-single-row (1+ cur-idx))
                             (refresh-single-row cur-idx)
                             (load-editor-fields)
                           )
                         )
                       )"
                    )
                    (action_tile "btn_down"
                      "(progn
                         (save-editor-fields)
                         (if (< cur-idx (1- total))
                           (progn
                             (setq rows    (tbp:swap-nth rows cur-idx (1+ cur-idx))
                                   cur-idx (1+ cur-idx))
                             (refresh-single-row (1- cur-idx))
                             (refresh-single-row cur-idx)
                             (load-editor-fields)
                           )
                         )
                       )"
                    )
                    (action_tile "btn_sort_no"  "(do-sort-by-no)")
                    (action_tile "btn_sort_pos" "(do-sort-by-pos)")

                    ;; ---- 定位查看当前图框 ----
                    (action_tile "btn_zoom"
                      "(progn
                         (save-editor-fields)
                         (setq inc-start    (get_tile \"inc_start\")
                               inc-step     (get_tile \"inc_step\")
                               fr-field-idx (atoi (get_tile \"pop_fr_field\"))
                               fr-find      (get_tile \"edit_fr_find\")
                               fr-repl      (get_tile \"edit_fr_repl\"))
                         (done_dialog 2)
                       )"
                    )

                    ;; ---- 还原当前行 / 还原全部 ----
                    (action_tile "btn_reset_cur"
                      "(progn
                         (setq rows (tbp:replace-nth rows cur-idx
                                      (recompute-row-cache (tbp:row-reset (nth cur-idx rows)))))
                         (recompute-all-caches)
                         (refresh-single-row cur-idx)
                         (load-editor-fields)
                         (set_tile \"status_txt\" (strcat \"已还原第 \" (itoa (1+ cur-idx)) \" 张图框的文字与字号修改。\"))
                       )"
                    )
                    (action_tile "btn_reset"
                      "(progn
                         (setq rows (mapcar 'tbp:row-reset rows))
                         (recompute-all-caches)
                         (refresh-list)
                         (load-editor-fields)
                         (set_tile \"status_txt\" \"已还原全部图框的文字与字号修改。\")
                       )"
                    )

                    ;; ---- 图号递增与批量查找替换 ----
                    (action_tile "btn_inc_all"  "(do-increment 0)")
                    (action_tile "btn_inc_from" "(do-increment cur-idx)")
                    (action_tile "btn_fr_run"   "(do-find-replace)")

                    ;; ---- 确认更新 / 批量打印 / 取消 ----
                    (action_tile "btn_ok"
                      "(progn
                         (save-editor-fields)
                         (cond
                           ((find-dup-tag)
                            (set_tile \"status_txt\"
                              (strcat \"【无法保存】属性标记「\" (find-dup-tag) \"」被重复映射，请先修改对应关系！\"))
                           )
                           ((not (validate-autofit-inputs)) nil)
                           (T (done_dialog 1))
                         )
                       )"
                    )
                    (action_tile "btn_plot"
                      "(progn
                         (save-editor-fields)
                         (if (validate-autofit-inputs)
                           (progn
                             (setq inc-start    (get_tile \"inc_start\")
                                   inc-step     (get_tile \"inc_step\")
                                   fr-field-idx (atoi (get_tile \"pop_fr_field\"))
                                   fr-find      (get_tile \"edit_fr_find\")
                                   fr-repl      (get_tile \"edit_fr_repl\"))
                             (done_dialog 5)
                           )
                         )
                       )"
                    )
                    (action_tile "btn_cancel" "(done_dialog 0)")

                    ;; 启动主面板
                    (setq dlg-status (start_dialog))

                    ;; 处理临时隐藏面板的交互动作
                    (cond
                      ;; 2: ActiveX 快速定位查看当前图框
                      ((= dlg-status 2)
                       (setq loc-row     (nth cur-idx rows)
                             loc-blk     (tbp:row-blk loc-row)
                             old-ctr-wcs (trans (getvar "VIEWCTR") 1 0)
                             old-size    (getvar "VIEWSIZE")
                             loc-bb      (tbp:get-block-bbox-wcs loc-blk))
                       (sssetfirst nil nil)
                       (if loc-bb
                         (progn
                           (setq p1 (car loc-bb)
                                 p2 (cadr loc-bb)
                                 meas-d (* 0.12 (max (abs (- (car p2) (car p1)))
                                                     (abs (- (cadr p2) (cadr p1))))))
                           (vla-ZoomWindow acad
                             (vlax-3d-point (list (- (car p1) meas-d) (- (cadr p1) meas-d) 0.0))
                             (vlax-3d-point (list (+ (car p2) meas-d) (+ (cadr p2) meas-d) 0.0)))
                         )
                         (progn
                           (setvar "CMDECHO" 0)
                           (command "_.ZOOM" "_O" loc-blk "")
                           (command "_.ZOOM" "0.85x")
                           (setvar "CMDECHO" old-cmdecho)
                         )
                       )
                       (setq zoomed-p T)
                       (redraw loc-blk 3)
                       (setq *tbp-hl-list* (list loc-blk))
                       (getstring
                         (strcat "\n[定位查看] 第 " (itoa (1+ cur-idx)) " 个图框"
                                 " (图号:" (if no-tag   (tbp:row-cur loc-row "NO")   "-")
                                 " | 图名:" (if name-tag (tbp:row-cur loc-row "NAME") "-")
                                 " | 规格:" (if size-tag (tbp:row-cur loc-row "SIZE") "-")
                                 " | 日期:" (if date-tag (tbp:row-cur loc-row "DATE") "-")
                                 ")，按回车/空格返回面板: "))
                       (redraw loc-blk 4)
                       (setq *tbp-hl-list* nil)
                       (vla-ZoomCenter acad (vlax-3d-point old-ctr-wcs) old-size)
                       (setq zoomed-p nil)
                      )

                      ;; 3 / 4: 图上量取【图名】或【工程名】方框宽度
                      ((or (= dlg-status 3) (= dlg-status 4))
                       (setq loc-row (nth cur-idx rows)
                             cur-sx  (tbp:row-orig-num loc-row "SX" 1.0))
                       (princ (strcat "\n[量取格宽] 请在图框上点选「"
                                      (if (= dlg-status 3) "图名" "工程名")
                                      "」方框左右两点（ESC/回车取消）:"))
                       (setq p1 (getpoint "\n  请点选方框左侧边界点: "))
                       (if p1
                         (setq p2 (getpoint p1 "\n  请点选方框右侧边界点: "))
                         (setq p2 nil)
                       )
                       (if (and p1 p2)
                         (progn
                           (setq meas-d (distance (list (car p1) (cadr p1)) (list (car p2) (cadr p2))))
                           (if (> meas-d 1e-4)
                             (progn
                               (if (= dlg-status 3)
                                 (setq name-norm-maxw      (/ meas-d cur-sx)
                                       name-fit-on         "1"
                                       *TBP-SESS-NAME-MAXW* name-norm-maxw
                                       *TBP-SESS-NAME-FIT*  "1")
                                 (setq proj-norm-maxw      (/ meas-d cur-sx)
                                       proj-fit-on         "1"
                                       *TBP-SESS-PROJ-MAXW* proj-norm-maxw
                                       *TBP-SESS-PROJ-FIT*  "1")
                               )
                               (recompute-all-caches)
                             )
                           )
                         )
                       )
                      )

                      ;; 5: 打开【批量打印】子面板
                      ((= dlg-status 5)
                       (setq plt-status (run-plot-dialog))
                       (if (= plt-status 1)
                         (setq dlg-status 6)
                         (setq dlg-status 2)
                       )
                      )
                    )
                  )
                )
              )

              ;; 卸载面板资源
              (unload_dialog dcl-id)
              (setq dcl-id -1)

              ;; 第 4 步：执行更新到图框 或 高速批量打印
              (cond
                ((= dlg-status 1)
                 (apply-updates-to-blocks)
                )

                ((= dlg-status 6)
                 (if (and (= plt-save "1") (> (count-dirty-rows) 0))
                   (apply-updates-to-blocks)
                 )

                 ;; 确定打印索引列表
                 (setq plt-idxs nil)
                 (cond
                   ((= plt-scope 1)
                    (setq plt-idxs (list cur-idx))
                   )
                   ((= plt-scope 2)
                    (setq plt-idx (1- plt-from))
                    (while (< plt-idx plt-to)
                      (setq plt-idxs (cons plt-idx plt-idxs)
                            plt-idx  (1+ plt-idx))
                    )
                    (setq plt-idxs (reverse plt-idxs))
                   )
                   (T
                    (setq plt-idx 0)
                    (while (< plt-idx total)
                      (setq plt-idxs (cons plt-idx plt-idxs)
                            plt-idx  (1+ plt-idx))
                    )
                    (setq plt-idxs (reverse plt-idxs))
                   )
                 )

                 ;; 确保设备真实纸张列表已就绪（用于智能匹配）
                 (if (null media-list)
                   (setq media-list (tbp:enum-device-media lay-obj plt-dev))
                 )

                 (if (= plt-mode 0)
                   (setq plt-dir (tbp:strip-trailing-slash plt-dir))
                 )
                 (if (and (= plt-mode 0) (not (tbp:ensure-dir plt-dir)))
                   (princ (strcat "\n[错误] 无法创建或访问 PDF 输出目录: " plt-dir
                                  "\n请先手动创建该目录或修改路径后重试。\n"))
                   (progn
                     ;; 强制开启前台同步打印，防止 AutoCAD 2020 后台队列导致冲突与字体提前还原
                     (setq old-bgplot (tbp:safe-setvar "BACKGROUNDPLOT" 0))
                     (setvar "CMDECHO" (if (= plt-verbose "1") 1 0))
                     (setq plt-ok-cnt     0
                           plt-fail-cnt   0
                           plt-used-paths nil
                           plt-step-num   0
                           plt-total-cnt  (length plt-idxs)
                           plt-t0         (getvar "MILLISECS"))

                     (princ "\n\n================ 批量打印开始 (Win11 / AutoCAD 2020) ================")
                     (princ (strcat "\n待打印张数: " (itoa plt-total-cnt) " 张"
                                    " | 输出设备: " plt-dev
                                    " | 打印样式: " plt-ctb
                                    " | 纸张匹配: " (if (= plt-auto-paper "1") "按图纸规格自动匹配" plt-paper)
                                    " | 线宽: " (if (= plt-lw "1") "是" "否")))
                     (if (= plt-mode 0)
                       (princ (strcat "\n输出目录: " plt-dir
                                      " | 覆盖旧文件: " (if (= plt-overwrite "1") "是(同批防重名)" "否(自动加后缀)")
                                      " | PDF字体模式: "
                                      (cond
                                        ((= plt-fixfont 0) "保留CAD原字体(PDFSHX=0)")
                                        ((= plt-fixfont 1) "仅修复缺失字体(Win11)")
                                        (T                 "强制转SHX矢量")
                                      )))
                     )

                     (if (= plt-mode 0)
                       (setq pdf-font-state (tbp:prepare-pdf-fonts doc plt-fixfont))
                     )

                     (foreach plt-idx plt-idxs
                       (setq plt-step-num (1+ plt-step-num)
                             plt-row      (nth plt-idx rows)
                             plt-base     (tbp:make-pdf-basename
                                            plt-name-rule
                                            plt-idx
                                            (if no-tag   (tbp:row-cur plt-row "NO")   "")
                                            (if name-tag (tbp:row-cur plt-row "NAME") ""))
                             plt-pdf-path (if (= plt-mode 0)
                                            (tbp:resolve-pdf-path plt-dir plt-base (= plt-overwrite "1") plt-used-paths)
                                            ""))
                       (if (= plt-mode 0)
                         (setq plt-used-paths (cons (strcase plt-pdf-path) plt-used-paths))
                       )

                       (princ (strcat "\n>>> [" (itoa plt-step-num) "/" (itoa plt-total-cnt) "] "
                                      "#" (tbp:pad-int (1+ plt-idx) 2)
                                      " | 图号:" (if no-tag (tbp:row-cur plt-row "NO") "-")
                                      " | 规格:" (if size-tag (tbp:row-cur plt-row "SIZE") "-")
                                      (if (= plt-mode 0) (strcat " -> " plt-pdf-path) "")))

                       ;; 单张异常隔离
                       (setq plt-safe-res
                         (vl-catch-all-apply 'tbp:plot-single-block
                           (list
                             (tbp:row-blk plt-row)
                             (if size-tag (tbp:row-cur plt-row "SIZE") "")
                             plt-mode
                             plt-dev
                             plt-paper
                             (= plt-auto-paper "1")
                             plt-orient
                             plt-scale-val
                             plt-ctb
                             (= plt-lw "1")
                             plt-pdf-path
                             media-list)))
                       (if (vl-catch-all-error-p plt-safe-res)
                         (progn
                           (while (> (getvar "CMDACTIVE") 0) (command))
                           (setq plt-res (list nil plt-paper (vl-catch-all-error-message plt-safe-res)))
                         )
                         (setq plt-res plt-safe-res)
                       )

                       (if (nth 0 plt-res)
                         (progn
                           (setq plt-ok-cnt (1+ plt-ok-cnt))
                           (princ (strcat "\n  #" (tbp:pad-int (1+ plt-idx) 2)
                                          " [成功] 纸张:" (nth 1 plt-res)
                                          " -> " (nth 2 plt-res)))
                         )
                         (progn
                           (setq plt-fail-cnt (1+ plt-fail-cnt))
                           (princ (strcat "\n  #" (tbp:pad-int (1+ plt-idx) 2)
                                          " [失败] 纸张:" (nth 1 plt-res)
                                          " | 原因: " (nth 2 plt-res)))
                         )
                       )
                     )

                     ;; 还原临时字体设置与系统变量
                     (if pdf-font-state
                       (progn
                         (tbp:restore-pdf-fonts doc pdf-font-state)
                         (setq pdf-font-state nil)
                       )
                     )
                     (if (not (null old-bgplot))
                       (progn
                         (tbp:safe-setvar "BACKGROUNDPLOT" old-bgplot)
                         (setq old-bgplot nil)
                       )
                     )
                     (setvar "CMDECHO" old-cmdecho)

                     (setq plt-elapsed (/ (float (max 0 (- (getvar "MILLISECS") plt-t0))) 1000.0))
                     (princ (strcat "\n=============================================="
                                    "\n批量打印完成：成功 " (itoa plt-ok-cnt)
                                    " 张，失败 " (itoa plt-fail-cnt)
                                    " 张（共 " (itoa plt-total-cnt) " 张，耗时 "
                                    (if (> plt-elapsed 0.0) (tbp:fmt-num plt-elapsed 2) "0") " 秒）。\n"))

                     ;; PDF 模式下若勾选「完成后打开目录」且有成功文件，自动拉起资源管理器
                     (if (and (= plt-mode 0) (> plt-ok-cnt 0) (= plt-open-dir "1"))
                       (startapp "explorer" (strcat "\"" plt-dir "\""))
                     )
                   )
                 )
                )

                (T
                 (princ "\n已取消修改，未改动任何图框。")
                )
              )
            )
          )
        )
      )
    )
  )
  (princ)
)


;;; ============================================================================
;;; 加载提示
;;; ============================================================================
(princ "\n[BatchTitleBlockPanel.lsp 已加载 - Win11 / AutoCAD 2020 专版] 输入 GTBP 打开面板。")
(princ)
