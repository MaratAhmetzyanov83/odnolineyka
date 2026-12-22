;;; ============================================================================
;;;  SX_Schema.lsp  v3.41 —  однолинейная схема из Excel на ВАШИХ блоках
;;;
;;;  Команды:
;;;    SXDRAW    — окно: файл Excel, лист «Однолинейка», щит, точка вставки,
;;;                библиотека блоков (DWG) -> строит схему целиком.
;;;    SXUPDATE  — перестроить щит целиком по сохранённым в чертеже настройкам.
;;;    SXPREVIEW — проверить и подсветить отличия от последнего полного построения.
;;;    SXPAGINATE — режим разбивки на листы Auto / Fixed и число мест.
;;;    SXCHANGES — повторить временную подсветку последнего обновления.
;;;    SXUPDSEL  — перестроить только выделенные места (столбцы) схемы: выберите
;;;                любые объекты нужных мест; связанные автоматы групп и модули
;;;                перерисуются вместе с ними; итоги щита обновляются всегда.
;;;                При выборе ввода обновляются и шины/границы его листа.
;;;                Работает по меткам объектов (xdata SX_SCHEMA), которые
;;;                ставят SXDRAW / SXUPDATE начиная с v3.15. Выделена шина или
;;;                граница листа — перестраивается весь этот лист.
;;;    SXUPDSHEET — перестроить целиком лист(ы) схемы, на которых выделены объекты
;;;                (шины, границы, все места, автоматы, модули; на 1-м листе и боковик).
;;;    SXCLEAR   — удалить всё построенное (слои SX_*).
;;;    SXBLOCKS  — пересоздать служебные блоки SX_* (столбец таблицы, канал).
;;;
;;;  Используются блоки из вашего чертежа 02_Однолинейка:
;;;    QF1 (динамический: Видимость1 = QF / QF_L+N / QFD, Расстояние1 — точка на шину),
;;;    Шина (динамический: длина), XT, БП (трансформатор), Драйвер (блок
;;;    питания), MK-5-1, Розетка1, лампа ($RECOVER_230831092053-0),
;;;    Сервопривод-1, EK.1, Привод, _Боковик_схема Юником.
;;;  Если блока нет в текущем чертеже — он копируется из библиотеки
;;;  (ваш DWG, путь задаётся в окне). Если нет и там — рисуется простой
;;;  заменитель SX_*.
;;;  Размещение (уровни, масштабы, повороты) снято с вашего чертежа.
;;;
;;;  Все строки-литералы в коде — латиница (работает при LISPSYS 0 и 1),
;;;  русские имена блоков и надписи хранятся кодами Unicode (sx:ru).
;;; ============================================================================

(vl-load-com)
(setq sx:ver "v3.41")


;;; ---------------------------------------------------------------- настройки
(if (null *sx-sheet*) (setq *sx-sheet* 17))   ; мест (столбцов) на один лист A3
(if (null *sx-step*)  (setq *sx-step* 20.0))  ; шаг столбца, мм
(setq *sx-range* "A3:CR1000")                  ; «Однолинейка». CE:CI — узел КМ, CJ:CK — ДСУП, CL:CR — встроенные узлы
(setq *sx-style* "SX_GOST")                    ; текстовый стиль схемы (создаётся/обновляется при каждом запуске)
(setq *sx-face* "GOST 2.304 type A")           ; шрифт (имя гарнитуры, как в окне «Текстовые стили»)
(setq sx:red-rgb 10033950 sx:red-aci 244)       ; тёмно-красный 153,27,30 (как БП в вашем DWG)
(setq sx:ltN "JIS_02_0.7" sx:ltsN 4.0 sx:ltsB 5.0)  ; границы щита: JIS_02_0.7, масштаб 5         ; нейтраль: тип и масштаб линии как в DWG

;;; ---- ПОДСТРОЙКА ВЫСОТ (мм по вертикали, "-" = вниз) -----------------------------------------
;;; sx:dTop - сдвиг верхней штриховой границы щита и подписи щита от края рамки листа (v = 232).
;;;           -7.83 даёт 224.17, как в вашем чертеже 02_Однолинейка (граница на 7.8 мм ниже кромки рамки).
;;;           Хотите ниже: -10.0, -12.0 и т.д. (шины и автоматы не сдвигаются).
;;; sx:dLow - сдвиг НИЖНЕЙ части схемы вниз (было 0.0): нижняя граница щита, клеммы XT, шина PE,
;;;           засечки на линиях, соединения "в кабель выше". Автоматы, шины, модули и каналы стоят как были.
;;;           Предел: нижняя граница щита не ниже v = 106 (ячейка кабеля таблицы занимает 75..105),
;;;           т.е. sx:dLow не меньше -8.0. Хотите как раньше: 0.0.
(setq sx:dTop -7.83 sx:dLow -7.0)

;;; уровни по высоте, мм от низа таблицы (сняты с вашего чертежа; нижняя часть смещена на sx:dLow)
(setq sx:vTab 105.0 sx:vBottom (+ 114.5 sx:dLow) sx:vPE (+ 125.6 sx:dLow) sx:vJoin (+ 128.5 sx:dLow)
      sx:vXTtop (+ 137.22 sx:dLow) sx:vXTN (+ 134.22 sx:dLow) sx:vXTPE (+ 132.22 sx:dLow) sx:vXTbot (+ 131.22 sx:dLow)
      sx:vBridge (+ 138.3 sx:dLow) sx:vChBase 139.26 sx:vIN 158.1
      sx:vBoxBot 145.91 sx:vBoxTop 155.91 sx:vKNX 161.0 sx:vComb 162.96
      sx:vQFins 217.24 sx:vQFcontact 36.3 sx:vQFlen 54.3
      sx:vBusL 216.05 sx:vBusN 211.05 sx:vBus2L 205.22 sx:vBus2N 200.22
      sx:vIN0 162.96 sx:qfBody 54.31 sx:nDx -8.36
      ;; аппарат (БП/трансформатор) сбоку от автомата, как QF46 в 02_Однолинейка
      sx:vSideB 172.25 sx:vSideRet 168.53 sx:sideLead 5.78 sx:sideX1 5.64 sx:sideX2 17.7
      sx:vTop (+ 232.0 sx:dTop) sx:vHeadDx -55.0
      sx:vTickQ (/ (+ 162.96 sx:vXTtop) 2.0) sx:vTickLine (+ 119.5 sx:dLow)   ; засечки: на спуске от автомата (посередине) / на линии канала
      sx:vOutTop 73.0)   ; кабельный вывод в строке УГО: верх символа (ячейка УГО 62..75)
;;; ДСУП (v3.23, образец «Однолинейка ЩР-2», лист 5): линии РЕ / КУП идут от той же шины PE (sx:vPE),
;;; без автомата и клемм. Точка РЕ после КУП — отвод от линии КУП: горизонталь sx:vDsStep с фасками 2 мм.
(setq sx:vDsStep (+ 119.23 sx:dLow)   ; отвод от КУП (ниже шины PE, выше нижней границы щита)
      sx:vDsOut 72.16                 ; верх вывода точки РЕ
      sx:vKupTop 71.35 sx:vKupIns 68.23 sx:kupSc 1.66 sx:kupDx 0.03)   ; блок «_КУП»: верх, вставка, масштаб (поворот 90°)
(setq sx:xtb sx:vXTbot)   ; низ клеммы текущей строки (у двухуровневой клеммы выше на 2 мм)
;;; v3.28: узел «общий кабель -> распределительная коробка -> свои УГО» (N = «к», BG = "K"), образец 02_Однолинейка
;;; (объект 165, ЩР-1, сервоприводы отопления). Уровни — мм от низа таблицы.
;;; Коробка — в нижней части ячейки кабеля (75..105), низ рамки на линии таблицы 75; УГО на обычном месте.
(setq sx:bxFan 84.6       ; разводка от общего кабеля к клеммам коробки (фаски 2 мм)
      sx:bxBot 75.0 sx:bxTop 88.0 sx:bxDx 10.0     ; рамка коробки: низ, верх, отступ от крайних мест
      sx:bxXT 79.6        ; верх клеммы коробки (блок SX_XTC, кружок 2 мм)
      sx:bxTxtDx 15.0 sx:bxTxtV 85.4 sx:bxTxtH 2.0  ; подпись коробки: от первого места, низ строки, высота
      sx:bxUgoDv 0.0      ; сдвиг УГО под коробкой (0 — обычное место)
      sx:ugoDv 0.0)       ; текущий сдвиг УГО (только внутри sx:draw-box)
(setq sx:bxTxt nil)       ; подпись коробки; nil — «Коробка распределительная» (sx:box-txt)
;;; ввод: геометрия кабельной петли и отступ щита из образца 09.10.2026.
;;; Питающий щит слева — пользовательские блоки, его аппарат не выводится из QF ввода.
(setq sx:inDx 80.0 sx:inLow 71.70 sx:inFeed 159.66 sx:inLeft 45.93 sx:inBus 6.63)
;;; ввод по образцу «ЩР-1.1» (v3.21): над вводным аппаратом — рамка питающего щита (шина, автомат фидера),
;;; кабель фидера вниз в QS, от QS петля вниз-вправо-вверх к началу шины щита.
;;; Первый ввод листа — рамка от верха листа (наша граница обходит её), остальные — ниже основной шины.
(setq sx:fdL 25.0 sx:fdR 11.0       ; рамка питающего щита: влево / вправо от столбца ввода
      sx:fdD1 40.0 sx:fdD2 36.0     ; длина автомата фидера (шина -> низ): 1-й ввод листа / следующие
      sx:fdQsBot 123.5 sx:fdLoop 72.96   ; низ QS; петля к шине — v3.24: под щитом, ниже ячейки кабеля таблицы
                                          ; (образец пользователя ЩР-1, 16.10; было 121.5 — над шиной PE)
      sx:fdTxt1 7.0 sx:fdTxt2 11.0  ; подписи кабеля фидера (повёрнуты) справа от столбца
      sx:fdCabTxt nil)              ; v3.24: nil — кабель подписан только в таблице (марка, L, ΔU из «Сеть_щита»)

;;; столбцы листа «Однолинейка» (A = 1)
(setq sx:cPanel 1 sx:cPos 2 sx:cBusName 4 sx:cQFtxt 8 sx:cDev1 9
      sx:cCab 17 sx:cLine 18 sx:cName 19 sx:cPow 20 sx:cI 21 sx:cPh 22
      sx:cGrp 33 sx:cMod 34 sx:cModel 35 sx:cQFown 36 sx:cCh 15 sx:cXTtxt 16
      sx:cJoin 40 sx:cXT 51
      sx:cDraw 56 sx:cBus2 57 sx:cRcd 58 sx:cChT 59 sx:cDevC1 60 sx:cSym 63 sx:cHasLine 64
      sx:cUgoRu 77    ; BY: название УГО по-русски (пусто = у линии нет кода УГО)
      sx:cLow 78      ; BZ: 1 = слаботочная линия (DALI, KNX, датчики): клемма без PE
      ;; узел КМ (АПС), patch_km.py: CE имя шины KM-n, CG 1,1 x Iр шины, CH контактор, CI проверка
      sx:cKM 83 sx:cKMcur 85 sx:cKMmod 86 sx:cKMchk 87
      ;; ДСУП, patch_dsup.py: CJ 1 = линия от шины PE (РЕ, КУП), CK = от какой КУП (пусто = от шины)
      sx:cCode 38 sx:cDsup 88 sx:cDsupFrom 89
      ;; CL — узел, CN — обозначение, CO — характеристика, CQ — количество, CR — подпись.
      ;; Подсказка CM и артикул CP не участвуют в геометрии.
      sx:cNode 90 sx:cTag 92 sx:cRating 93 sx:cQty 95 sx:cLabel 96)
(setq sx:cStat 31 sx:rowBase 3)   ; AE = status of the row; first Excel row of the range A3:CR


;;; ---------------------------------------------------------------- утилиты
(defun sx:v (x)
  (cond ((= (type x) 'VARIANT)
         (if (member (vlax-variant-type x) '(0 1 10)) nil (sx:v (vlax-variant-value x))))
        ((and (= (type x) 'STR) (= x "")) nil)
        (t x)))

(defun sx:s (x)
  (cond ((null x) "")
        ((= (type x) 'STR) x)
        ((= (type x) 'INT) (itoa x))
        ((= (type x) 'REAL) (if (equal x (fix x) 1e-9) (itoa (fix x)) (rtos x 2 2)))
        (t "")))

(defun sx:num (x) (vl-string-translate "." "," (sx:s x)))   ; число с запятой

;;; Доли кВт выводим с точностью до ватта. DIMZIN может скрыть ноль перед запятой.
(defun sx:power (x / value)
  (if (and (numberp x) (> (abs x) 0.0) (< (abs x) 1.0))
    (progn
      (setq value (vl-string-translate "." "," (rtos (abs x) 2 (if (< (abs x) 0.001) 6 3))))
      (if (vl-string-search "," value) (setq value (vl-string-right-trim ",0" value)))
      (if (or (= value "") (= (substr value 1 1) ",")) (setq value (strcat "0" value)))
      (if (< x 0.0) (strcat "-" value) value))
    (sx:num x)))

(defun sx:n (x)
  (cond ((numberp x) x)
        ((and (= (type x) 'STR) (distof x 2)) (distof x 2))
        (t 0)))

(defun sx:split (s / res w ch k)
  (setq res '() w "" k 1)
  (while (<= k (strlen s))
    (setq ch (substr s k 1))
    (if (= ch " ")
      (progn (if (/= w "") (setq res (cons w res))) (setq w ""))
      (setq w (strcat w ch)))
    (setq k (1+ k)))
  (if (/= w "") (setq res (cons w res)))
  (reverse res))

;;; разбить текст на строки не длиннее n символов (по словам), не больше m строк
(defun sx:wrap (s n m / words lines cur)
  (setq words (sx:split s) lines '() cur "")
  (foreach w words
    (cond ((= cur "") (setq cur w))
          ((<= (+ (strlen cur) 1 (strlen w)) n) (setq cur (strcat cur " " w)))
          (t (setq lines (append lines (list cur)) cur w))))
  (if (/= cur "") (setq lines (append lines (list cur))))
  (if (> (length lines) m)
    (setq lines (append (sx:head lines (1- m)) (list (sx:join (sx:tail lines (1- m)))))))
  lines)
(defun sx:tail (lst k) (repeat k (setq lst (cdr lst))) lst)
(defun sx:head (lst k / res) (repeat k (setq res (append res (list (car lst))) lst (cdr lst))) res)
(defun sx:join (lst / res)
  (setq res "")
  (foreach x lst (setq res (if (= res "") x (strcat res " " x))))
  res)

;;; rec = (i u row)
(defun sx:c (rec col) (nth (1- col) (caddr rec)))
(defun sx:u (rec) (cadr rec))
(defun sx:i (rec) (car rec))
(defun sx:xr (rec) (nth 3 rec))   ; Excel row number of the record
(defun sx:is1 (rec col) (= (sx:n (sx:c rec col)) 1))
;;; Разбивка без изменения номера места Excel. Ключи XData по-прежнему используют i.
;;; sx:breaks = (первое место . накопленный сдвиг), от последнего к первому.
(defun sx:slot (i / hit)
  (if (setq hit (vl-some '(lambda (p) (if (>= i (car p)) p)) sx:breaks))
    (+ i (cdr hit)) i))
(defun sx:sheet (i) (/ (sx:slot i) *sx-sheet*))
(defun sx:layout-row (d)
  (cons (sx:i d) (cons (* (+ 0.5 (sx:slot (sx:i d))) *sx-step*) (cddr d))))
(defun sx:span-add (key i spans / a)
  (if (setq a (assoc key spans))
    (subst (list key (min (cadr a) i) (max (caddr a) i)) a spans)
    (cons (list key i i) spans)))
(defun sx:page-cut (start limit spans / end moved span)
  (setq end limit moved T)
  (while (and moved (> end start))
    (setq moved nil)
    (foreach span spans
      (if (and (> (cadr span) start) (< (cadr span) end) (>= (caddr span) end))
        (setq moved T end (cadr span)))))
  end)
(defun sx:page-plan (recs / soft hard prev d i gid nd k spans maxpos start limit end delta cuts mkey mid hb)
  (setq start 0 delta 0 maxpos -1)
  (foreach d recs
    (setq i (sx:i d) maxpos (max i maxpos))
    (if (sx:is1 d sx:cDraw)
      (progn
        (foreach k (list sx:cGrp sx:cQFown)
          (if (sx:has d k)
            (setq soft (sx:span-add (strcat "G|" (sx:s (sx:c d k))) i soft))))
        (if (sx:has d sx:cMod)
          (progn
            (if (/= mid (sx:s (sx:c d sx:cMod)))
              (setq mid (sx:s (sx:c d sx:cMod)) mkey (strcat "M|" (itoa i))))
            (setq soft (sx:span-add mkey i soft))
            ;; Даже если целый модуль длиннее листа, по возможности не разрывать один кабель.
            (if (and (sx:heat-model (sx:c d sx:cModel)) (setq hb (sx:heat-key d)))
              (setq soft (sx:span-add (cons mkey hb) i soft))))
          (if (sx:content-p d) (setq mid nil)))
        (foreach nd (sx:node-chain (sx:node-of d))
          (setq soft (sx:span-add (strcat "N|" nd) i soft)))
        (if (sx:kma-p d) (setq hard (cons (list "KM" i (+ i 2)) hard)))
        (if (sx:feed-p d) (setq hard (cons (list "IN" i (1+ i)) hard)))
        (if (and prev (or (sx:box-k-p d) (sx:is1 d sx:cJoin) (= (sx:s (sx:c d sx:cChT)) "=")))
          (setq hard (cons (list "XT" prev i) hard)))
        (if (sx:content-p d) (setq prev i)))))
  (foreach nd sxpr:details
    (if (= (cadr nd) "KNX")
      (setq hard (cons (list "KNX" (1- (car nd)) (+ (car nd) (sxpr:size nd) -2)) hard))))
  (setq spans (append hard (vl-remove-if '(lambda (a) (>= (- (caddr a) (cadr a)) *sx-sheet*)) soft)))
  (while (<= (setq limit (+ start *sx-sheet*)) maxpos)
    (setq end (sx:page-cut start limit spans))
    ;; Длинную группу можно продолжить стрелками. Общий кабель и узел КМ важнее.
    (if (vl-some '(lambda (a) (and (>= (caddr a) end) (< (cadr a) end))) hard)
      (setq end (sx:page-cut start limit hard)))
    (if (< end limit)
      (setq delta (+ delta (- limit end)) cuts (cons (cons end delta) cuts)))
    (setq start end))
  cuts)
(defun sx:page-load (upd / opts)
  (setq opts (vlax-ldata-get "SX_Schema" "pages")
        sx:breaks (vlax-ldata-get "SX_Schema" "breaks")
        sx:auto (if opts (= (car opts) 1) (not upd)))
  (if opts (setq *sx-sheet* (cadr opts) *sx-step* (caddr opts))))
(defun sx:page-params () (list (if sx:auto 1 0) *sx-sheet* *sx-step*))
(defun c:SXPAGINATE ( / mode cap)
  (sx:page-load (vlax-ldata-get "SX_Schema" "xls"))
  (initget "Auto Fixed")
  (setq mode (getkword (strcat "\n" (sx:ru '(1056 1072 1079 1073 1080 1074 1082 1072 32 1087 1086 32 1075 1088 1091 1087 1087 1072 1084 32 1080 1083 1080 32 1089 1090 1088 1086 1075 1086 32 1087 1086 32 1084 1077 1089 1090 1072 1084)) " [Auto/Fixed] <"
                            (if sx:auto "Auto" "Fixed") ">: ")))
  (initget 6)
  (setq cap (getint (strcat "\n" (sx:ru '(1052 1077 1089 1090 32 1085 1072 32 1083 1080 1089 1090 1077)) " <" (itoa *sx-sheet*) ">: ")))
  (if mode (setq sx:auto (= mode "Auto")))
  (if cap (setq *sx-sheet* cap))
  (vlax-ldata-put "SX_Schema" "pages" (sx:page-params))
  (princ (strcat "\n" (sx:ru '(1053 1072 1089 1090 1088 1086 1081 1082 1080 32 1089 1086 1093 1088 1072 1085 1077 1085 1099 46 32 1055 1088 1086 1074 1077 1088 1100 1090 1077 32 1088 1072 1079 1073 1080 1077 1085 1080 1077 32 1082 1086 1084 1072 1085 1076 1086 1081 32 83 88 80 82 69 86 73 69 87 46 32 1044 1083 1103 32 1087 1088 1080 1084 1077 1085 1077 1085 1080 1103 32 1074 1099 1087 1086 1083 1085 1080 1090 1077 32 83 88 85 80 68 65 84 69 32 1080 1083 1080 32 83 88 68 82 65 87 46))))
  (princ))


(defun sx:nth0 (k lst) (if (and lst (< k (length lst))) (nth k lst) ""))
(defun sx:has (rec col) (/= (sx:s (sx:c rec col)) ""))

;;; «Ввод.1» / код «Ввод» в AL: отдельная питающая линия, не отходящее УГО BOX.
(defun sx:input-p (d / code line)
  (setq code (strcase (sx:s (sx:c d 38)))
        line (strcase (sx:s (sx:c d sx:cLine))))
  (or (= code (strcase (sx:ru '(1042 1074 1086 1076))))
      (wcmatch line (strcat (strcase (sx:ru '(1042 1074 1086 1076))) ".*"))))

;;; Сдвиг левого края только если перед вводом оставлены свободные места, как в образце.
(defun sx:sheet-input (draw s / ds q us)
  (setq ds (vl-remove-if-not '(lambda (d) (= (sx:sheet (sx:i d)) s)) draw)
        q (car (vl-remove-if-not 'sx:input-p ds)) us (* s *sx-sheet* *sx-step*))
  (if (and q (>= (- (sx:u q) us) (+ sx:inDx 10.0))
           (not (vl-some '(lambda (d) (and (< (sx:u d) (sx:u q)) (sx:content-p d))) ds)))
    q))

;;; ---------------------------------------------------------------- журнал / отладка
(setq sx:logl nil sx:errs nil sx:stage "start")
(defun sx:str (x) (vl-prin1-to-string x))
(defun sx:log (s) (setq sx:logl (cons s sx:logl)) s)
(defun sx:stg (s) (setq sx:stage s) (sx:log (strcat "== " s)))
;;; выполнить fn; ошибка не прерывает отрисовку, а попадает в журнал
(defun sx:try (fn label / e)
  (setq sx:stage label)
  (setq e (vl-catch-all-apply fn nil))
  (if (vl-catch-all-error-p e)
    (progn
      (setq e (strcat label ": " (vl-catch-all-error-message e)))
      (setq sx:errs (cons e sx:errs))
      (sx:log (strcat "ERROR " e))
      nil)
    e))
;;; ---------------------------------------------------------------- служебные файлы — на этом ПК (v3.28)
;;; Файл «рядом с книгой» <папка>\<имя> лежит в %LOCALAPPDATA%\odnolineyka\<ключ папки>\<имя>. Ключ — последние 4 части
;;; пути через "__" (без сервера и общей папки / буквы диска: \\Server\DropBox и \\192.168.128.94\dropbox — один ключ),
;;; :*?"<>| -> _, не длиннее 100 (хвост). То же правило — localstore.py (программа «Объект») и LocalFile (SX_KJ.bas).
;;; Переход: локального файла нет, а старый рядом с книгой есть — читаем старый; пишем только локально.
(defun sx:path-parts (s / out p)
  (setq s (vl-string-translate "/" "\\" s))
  (while (setq p (vl-string-search "\\" s))
    (if (> p 0) (setq out (cons (substr s 1 p) out)))
    (setq s (substr s (+ p 2))))
  (if (/= s "") (setq out (cons s out)))
  (reverse out))
(defun sx:local-key (dir / parts k)
  (setq dir (vl-string-translate "/" "\\" dir) parts (sx:path-parts dir))
  (cond ((= (substr dir 1 2) "\\\\") (setq parts (cddr parts)))
        ((and parts (wcmatch (car parts) "*:")) (setq parts (cdr parts))))
  (while (> (length parts) 4) (setq parts (cdr parts)))
  (setq k "")
  (foreach x parts (setq k (if (= k "") x (strcat k "__" x))))
  (setq k (vl-string-translate ":*?\"<>|" "_______" k))
  (if (> (strlen k) 100) (setq k (substr k (- (strlen k) 99))))
  (if (= k "") "_" k))
(defun sx:local-root ( / r)
  (setq r (getenv "ODN_LOCAL"))
  (if (or (null r) (= r ""))
    (setq r (strcat (cond ((getenv "LOCALAPPDATA")) (t (strcat (getenv "USERPROFILE") "\\AppData\\Local")))
                    "\\odnolineyka")))
  r)
;;; старый путь -> локальный; mk — создать папку (для записи)
(defun sx:local (old mk / d)
  (setq d (strcat (sx:local-root) "\\" (sx:local-key (vl-filename-directory old))))
  (if mk (progn (vl-mkdir (sx:local-root)) (vl-mkdir d)))
  (strcat d "\\" (vl-filename-base old) (cond ((vl-filename-extension old)) (""))))
;;; что читать: локальный, если есть; иначе старый, если есть
(defun sx:local-read (old / new)
  (setq new (sx:local old nil))
  (cond ((findfile new) new) ((findfile old) old) (t new)))
;;; «<книга><ext>» рядом с книгой (старое место)
(defun sx:beside (ext)
  (if (and sx:path (/= sx:path ""))
    (strcat (vl-filename-directory sx:path) "\\" (vl-filename-base sx:path) ext)))
(defun sx:logdir ( / d)
  (if (and sx:path (/= sx:path ""))
    (vl-filename-directory (sx:local (strcat (vl-filename-directory sx:path) "\\SX_log.txt") T))
    (progn (vl-mkdir (setq d (sx:local-root))) d)))
(defun sx:logdump ( / fn f)
  (setq fn (strcat (sx:logdir) "\\SX_log.txt"))
  (if (setq f (open fn "w"))
    (progn
      (foreach s (reverse sx:logl) (write-line s f))
      (close f)
      (princ (strcat "\nLog: " fn)))))
(defun sx:rowinfo (d)
  (strcat "place " (itoa (1+ (sx:i d))) " row=" (sx:str (sx:head (caddr d) 22))
          " helpers=" (sx:str (sx:head (sx:tail (caddr d) 32) 32))))

;;; ---------------------------------------------------------------- русский текст
(defun sx:cp (c)
  (cond ((< c 128) c)
        ((and (getvar "LISPSYS") (>= (getvar "LISPSYS") 1)) c)
        ((and (>= c 1040) (<= c 1103)) (+ (- c 1040) 192))
        ((= c 1025) 168) ((= c 1105) 184) ((= c 8212) 151) ((= c 8230) 133)
        ((= c 171) 171) ((= c 187) 187) ((= c 8470) 185)
        (t 63)))
(defun sx:ru (codes) (apply 'strcat (mapcar '(lambda (c) (chr (sx:cp c))) codes)))

;;; ---------------------------------------------------------------- геометрия
(defun sx:pt (u v)
  (list (+ (car sx:P0) (* u (car sx:R)) (* v (car sx:D)))
        (+ (cadr sx:P0) (* u (cadr sx:R)) (* v (cadr sx:D)))
        (if (caddr sx:P0) (caddr sx:P0) 0.0)))

(defun sx:line (u1 v1 u2 v2 lay)
  (entmake (append (list '(0 . "LINE") (cons 8 lay) (cons 10 (sx:pt u1 v1)) (cons 11 (sx:pt u2 v2)))
                   (cond ((and sx:LN (= lay sx:LN)) (list (cons 48 sx:ltsN)))
                         ((and sx:B (= lay sx:B)) (list (cons 48 sx:ltsB)))
                         (t '())))))

;;; перемычка с фасками между столбцами a < b на уровне v (как в 02_Однолинейка:
;;; вверх 1 мм, фаска 2x2, горизонталь, фаска, вниз)
(defun sx:bridge (a b v lay)
  (cond ((< (- b a) 0.5) nil)
        ((> (- b a) 4.5)
         (sx:line a v a (+ v 1.0) lay) (sx:line a (+ v 1.0) (+ a 2.0) (+ v 3.0) lay)
         (sx:hline (+ a 2.0) (- b 2.0) (+ v 3.0) lay)
         (sx:line (- b 2.0) (+ v 3.0) b (+ v 1.0) lay) (sx:line b (+ v 1.0) b v lay))
        (t (sx:line a v b v lay))))

;;; точка подключения (кружок)
(setq sx:dotR 0.5)
(defun sx:dot (u v lay)
  (entmake (list '(0 . "CIRCLE") (cons 8 lay) (cons 10 (sx:pt u v)) (cons 40 sx:dotR))))

;;; засечки фазности на вертикальной линии: 1 фаза — одна, 3 фазы — три
(defun sx:ticks (u v n lay / k dv)
  (setq k 0)
  (repeat n
    (setq dv (* 1.3 (- k (/ (1- n) 2.0))))
    (sx:line (- u 1.6) (+ v dv -1.6) (+ u 1.6) (+ v dv 1.6) lay)
    (setq k (1+ k))))
;;; число фаз строки: «фаз гр.» (AR) или по тексту фазы (L1,L2,L3)
(defun sx:nph (d / n ph)
  (setq n (sx:n (sx:c d 44)) ph (sx:s (sx:c d sx:cPh)))
  (if (or (>= n 3) (vl-string-search "," ph)) 3 1))

;;; горизонталь с разрывом на границе листов: в конце листа стрелка,
;;; на новом листе линия начинается со стрелки (как у шины)
(setq sx:brkGap 2.5 sx:arrL 2.0 sx:arrH 1.4)
(defun sx:arr (x v dir lay)   ; остриё в x, dir = 1 вправо
  (sx:line (- x (* dir sx:arrL)) (+ v sx:arrH) x v lay)
  (sx:line (- x (* dir sx:arrL)) (- v sx:arrH) x v lay))
(defun sx:hline (u1 u2 v lay / a b w k bnd x)
  (setq a (min u1 u2) b (max u1 u2) w (* *sx-sheet* *sx-step*))
  (setq k (1+ (fix (/ a w))) x a)
  (while (< (setq bnd (* k w)) (- b 0.01))
    (sx:line x v (- bnd sx:brkGap) v lay)
    (sx:arr (- bnd sx:brkGap) v 1 lay)
    (sx:arr (+ bnd sx:brkGap sx:arrL) v 1 lay)
    (setq x (+ bnd sx:brkGap sx:arrL) k (1+ k)))
  (sx:line x v b v lay))

;;; цепочка перемычек по отсортированному списку столбцов
(defun sx:chain (lst v lay / prev)
  (setq prev nil)
  (foreach x (vl-sort lst '<)
    (if prev (sx:bridge prev x v lay))
    (setq prev x)))

;;; окрасить вставку в тёмно-красный (для блоков с цветом ПоБлоку)
(defun sx:red (ob / e ed)
  (if (and ob (setq e (vlax-vla-object->ename ob)) (setq ed (entget e)))
    (entmod (append (vl-remove-if '(lambda (x) (member (car x) '(62 420))) ed)
                    (list (cons 62 sx:red-aci) (cons 420 sx:red-rgb))))))

(defun sx:rect (u1 v1 u2 v2 lay)
  (sx:line u1 v1 u2 v1 lay) (sx:line u2 v1 u2 v2 lay)
  (sx:line u2 v2 u1 v2 lay) (sx:line u1 v2 u1 v1 lay))

(defun sx:text (u v h s lay)
  (setq s (sx:s s))
  (if (/= s "")
    (entmake (list '(0 . "TEXT") (cons 8 lay) (cons 10 (sx:pt u v)) (cons 40 h) (cons 1 s)
                   (cons 50 sx:ang) (cons 7 sx:style)))))


;;; Текст по фактической ширине шрифта, с сохранением строки целиком.
(defun sx:text-fit (u v h s lay width / data box len)
  (if (and (> width 0.1) (/= (sx:s s) ""))
    (progn
      (setq data (list '(0 . "TEXT") (cons 8 lay) (cons 10 (sx:pt u v)) (cons 40 h)
                       (cons 1 (sx:gost (sx:s s))) (cons 50 sx:ang) (cons 7 sx:style))
            box (textbox data)
            len (if box (- (caadr box) (caar box)) (* h 0.8 (strlen (sx:s s)))))
      (if (> len width) (setq data (append data (list (cons 41 (max 0.01 (/ width len)))))))
      (entmake data))))
;;; ---------------------------------------------------------------- вставка блоков
;;; вставка с атрибутами по ТЕГАМ: pairs = (("TAG" . "value") ...)
(defun sx:ins (name u v pairs lay / ob tag val)
  (setq ob (vla-insertblock sx:ms (vlax-3d-point (sx:pt u v)) name 1.0 1.0 1.0 sx:ang))
  (vla-put-layer ob lay)
  (if (= (vla-get-hasattributes ob) :vlax-true)
    (foreach a (vlax-invoke ob 'GetAttributes)
      (setq tag (strcase (vla-get-tagstring a)))
      (vla-put-textstring a (sx:gost (if (setq val (assoc tag pairs)) (sx:s (cdr val)) "")))
      (if (setq val (assoc tag sx:fitlen)) (sx:attfit a (cdr val)))
      (if (setq val (assoc tag sx:cells))
        (progn
          (setq sx:bbctx (strcat name "|" tag))
          ;; Правую часть подписи общего кабеля оставляем выше нижнего разветвления.
          (sx:attclamp a (cadr (sx:pt u (+ v (if (and sx:hb-head (= tag "CAB2"))
                                               (+ sx:hb-fan 0.8) (cadr val)))))
                         (cadr (sx:pt u (+ v (caddr val)))))
          (setq sx:bbctx "")))))
  ob)

;;; ячейки нижней таблицы по высоте (от низа столбца): надпись обязана быть внутри
(setq sx:cells '(("NAME1" 0.8 29.2) ("NAME2" 0.8 29.2) ("NAME3" 0.8 29.2)
                 ("CUR" 30.4 37.6) ("POW" 38.4 45.6) ("PH" 46.4 53.6) ("LINE" 54.4 61.6)
                 ("CAB1" 75.8 104.2) ("CAB2" 75.8 104.2)))
;;; реальные габариты надписи (bounding box): если длиннее ячейки — сжать, если вылезает — сдвинуть внутрь
(setq sx:bbctx "" sx:bbcache nil sx:cccache nil sx:blkcache nil)
(defun sx:attbox-raw (a / mn mx r)
  (setq r (vl-catch-all-apply 'vla-getboundingbox (list a 'mn 'mx)))
  (if (not (vl-catch-all-error-p r)) (list (vlax-safearray->list mn) (vlax-safearray->list mx))))
;;; опорная точка надписи: точка вставки (выравнивание влево) или точка выравнивания
(defun sx:att-anchor (a kind / p)
  (setq p (vl-catch-all-apply 'vlax-get (list a (if (= kind 0) 'InsertionPoint 'TextAlignmentPoint))))
  (if (and (not (vl-catch-all-error-p p)) (listp p) (= (length p) 3)) p))
;;; bbox с кэшем: ключ = (блок|тег, текст, ширина); в кэше смещения углов bbox от опорной точки.
;;; sx:bbctx задаёт вызывающий (высота, стиль, поворот, выравнивание постоянны для блока|тега);
;;; при пустом контексте кэш не используется. Результат тот же, что у vla-getboundingbox.
(defun sx:attbox (a / key hit anc kind bb)
  (if (= sx:bbctx "")
    (sx:attbox-raw a)
    (progn
      (setq key (list sx:bbctx (vla-get-textstring a) (vla-get-scalefactor a))
            hit (assoc key sx:bbcache))
      (cond
        ((and hit (setq anc (sx:att-anchor a (cadr hit))))
         (list (mapcar '+ anc (nth 2 hit)) (mapcar '+ anc (nth 3 hit))))
        (t
         (setq bb (sx:attbox-raw a))
         (if (and bb (not hit))
           (progn
             (setq kind (vla-get-alignment a))
             (if (not (member kind '(3 5)))
               (progn
                 (setq kind (if (= kind 0) 0 1) anc (sx:att-anchor a kind))
                 (if anc
                   (setq sx:bbcache (cons (list key kind (mapcar '- (car bb) anc) (mapcar '- (cadr bb) anc))
                                          sx:bbcache)))))))
         bb)))))
(defun sx:attclamp (a y0 y1 / bb h dy)
  (if (and (/= (vla-get-textstring a) "") (setq bb (sx:attbox a)))
    (progn
      (setq h (- (cadr (cadr bb)) (cadr (car bb))))
      ;; повёрнутый текст (вдоль столбца): длина идёт по Y — сжимаем по ширине
      (if (and (> h (- y1 y0)) (> (abs (sin (vla-get-rotation a))) 0.7))
        (progn (vla-put-scalefactor a (* (vla-get-scalefactor a) (/ (- y1 y0) h)))
               (setq bb (sx:attbox a))))
      (if bb
        (progn
          (setq dy (cond ((< (cadr (car bb)) y0) (- y0 (cadr (car bb))))
                         ((> (cadr (cadr bb)) y1) (- y1 (cadr (cadr bb))))
                         (t 0.0)))
          (if (/= dy 0.0)
            (vla-move a (vlax-3d-point '(0.0 0.0 0.0)) (vlax-3d-point (list 0.0 dy 0.0)))))))))

;;; длина надписи не больше maxl (иначе сжать по ширине) — текст не выходит за ячейку
(setq sx:fitlen '(("NAME1" . 27.0) ("NAME2" . 27.0) ("NAME3" . 27.0) ("CAB1" . 27.0) ("CAB2" . 27.0)
                  ("LINE" . 18.0) ("CUR" . 18.0) ("POW" . 18.0) ("PH" . 18.0)))
;;; в шрифте ГОСТ тип А нет знака «№» -> заменяем на sx:numsign
(setq sx:numsign nil)   ; "N" — заменять «№», если в шрифте нет этого знака
(defun sx:gost (txt / k ns)
  (setq ns (chr (sx:cp 8470)))
  (while (and sx:numsign (setq k (vl-string-search ns txt)))
    (setq txt (strcat (substr txt 1 k) sx:numsign (substr txt (+ k 2)))))
  txt)
(defun sx:attfit (a maxl / tb w)
  (setq tb (vl-catch-all-apply 'textbox
             (list (list (cons 1 (vla-get-textstring a)) (cons 40 (vla-get-height a))
                         (cons 41 (vla-get-scalefactor a)) (cons 7 (vla-get-stylename a))))))
  (if (and tb (not (vl-catch-all-error-p tb)))
    (progn
      (setq w (- (car (cadr tb)) (car (car tb))))
      (if (> w maxl) (vla-put-scalefactor a (* (vla-get-scalefactor a) (/ maxl w)))))))

;;; вставка с масштабом/поворотом и атрибутами ПО ПОРЯДКУ: vals = ("знач1" "знач2" ...)
(defun sx:insv (name u v sc rot vals lay / ob k atts)
  (setq ob (vla-insertblock sx:ms (vlax-3d-point (sx:pt u v)) name sc sc sc (+ sx:ang (* pi (/ rot 180.0)))))
  (vla-put-layer ob lay)
  (if (and vals (= (vla-get-hasattributes ob) :vlax-true))
    (progn
      (setq k 0 atts (vlax-invoke ob 'GetAttributes))
      (foreach a atts
        (if (< k (length vals)) (vla-put-textstring a (sx:s (nth k vals))))
        (if (and (/= (vla-get-textstring a) "") (member name (list sx:bQF "SX_QF" "SX_QS" "SX_PSB" "SX_PSB104" "SX_PSU" "SX_PSK" "SX_DEV")))
          (sx:attfit a (max 3.0 (- (* 0.5 *sx-step*) (if (and (= name "SX_PSB") sxwd:feeding) 3.7 1.3)))))
        (setq k (1+ k)))))
  ob)

;;; динамические свойства
(defun sx:dynprop (ob pname / res)
  (if (= (vla-get-isdynamicblock ob) :vlax-true)
    (foreach p (vlax-invoke ob 'GetDynamicBlockProperties)
      (if (= (strcase (vla-get-propertyname p)) (strcase pname)) (setq res p))))
  res)
(defun sx:dynset (ob pname val / p)
  (if (setq p (sx:dynprop ob pname))
    (not (vl-catch-all-error-p
           (vl-catch-all-apply 'vla-put-value
             (list p (vlax-make-variant val (vlax-variant-type (vla-get-value p)))))))))
(defun sx:dynget (ob pname / p)
  (if (setq p (sx:dynprop ob pname)) (vlax-variant-value (vla-get-value p))))

(defun sx:bbox (ob / mn mx)
  (vla-getboundingbox ob 'mn 'mx)
  (list (vlax-safearray->list mn) (vlax-safearray->list mx)))

;;; подогнать линейное свойство так, чтобы край блока (axis 0 = X max, 1 = Y max) встал в target
(defun sx:fit (ob pname axis target / d0 cur delta ok)
  (if (setq d0 (sx:dynget ob pname))
    (progn
      (setq cur (nth axis (cadr (sx:bbox ob))) delta (- cur target))
      (if (> (abs delta) 0.2)
        (progn
          (sx:dynset ob pname (- d0 delta))
          (setq cur (nth axis (cadr (sx:bbox ob))))
          (if (> (abs (- cur target)) 0.3)
            (progn (sx:dynset ob pname (+ d0 delta))
                   (setq cur (nth axis (cadr (sx:bbox ob))))))))
      (setq ok (<= (abs (- cur target)) 0.3))))
  ok)


;;; верхняя точка подключения автомата QF1: самая верхняя видимая окружность на оси блока
;;; (в мировых Y). Берётся из определения (анонимного) блока — без учёта атрибутов.
(defun sx:dynkey (ob / res v)
  (setq res (list (vla-get-effectivename ob)))
  (if (= (vla-get-isdynamicblock ob) :vlax-true)
    (foreach p (vlax-invoke ob 'GetDynamicBlockProperties)
      (setq v (vlax-variant-value (vla-get-value p)))
      (if (= (type v) 'SAFEARRAY) (setq v (vlax-safearray->list v)))
      (setq res (cons v res))))
  res)
;;; определение блока: (Y верхней видимой окружности на оси, Y начала блока) или nil
(defun sx:circ-def (ob / bd org best c e)
  (setq bd (vl-catch-all-apply 'vla-item (list (vla-get-blocks sx:doc) (vla-get-name ob))))
  (if (not (vl-catch-all-error-p bd))
    (progn
      (setq org (vlax-get bd 'Origin))
      (vlax-for e bd
        (if (and (= (vla-get-objectname e) "AcDbCircle") (= (vla-get-visible e) :vlax-true))
          (progn
            (setq c (vlax-get e 'Center))
            (if (and (< (abs (- (car c) (car org))) 0.1) (or (null best) (> (cadr c) best)))
              (setq best (cadr c))))))
      (list best (cadr org)))))
;;; кэш по (имя эффективного блока + значения всех динамических свойств): геометрия от них зависит
(defun sx:circ-top (ob / key hit def)
  (setq key (vl-catch-all-apply 'sx:dynkey (list ob)))
  (if (vl-catch-all-error-p key) (setq key nil))
  (setq hit (if key (assoc key sx:cccache)))
  (if hit
    (setq def (cdr hit))
    (progn
      (setq def (sx:circ-def ob))
      (if (and def key) (setq sx:cccache (cons (cons key def) sx:cccache)))))
  (if (and def (car def))
    (+ (cadr (vlax-get ob 'InsertionPoint)) (* (- (car def) (cadr def)) (vla-get-yscalefactor ob)))))

;;; поставить точку подключения автомата ровно на шину (параметр Расстояние1)
(defun sx:qf-align (ob target / p0 c0 c1 k)
  (setq p0 (sx:dynget ob sx:pDist) c0 (sx:circ-top ob))
  (if (and (numberp p0) c0)
    (progn
      (sx:dynset ob sx:pDist (+ p0 1.0))
      (setq c1 (sx:circ-top ob))
      (if (and c1 (> (abs (setq k (- c1 c0))) 1e-4))
        (progn
          (sx:dynset ob sx:pDist (+ p0 1.0 (/ (- target c1) k)))
          (setq c1 (sx:circ-top ob))
          (if (and c1 (< (abs (- c1 target)) 0.2)) T c1))
        (progn (sx:dynset ob sx:pDist p0) c0)))))

;;; ---------------------------------------------------------------- слои
(defun sx:ltype (lt / lts)
  (setq lts (vla-get-linetypes sx:doc))
  (if (vl-catch-all-error-p (vl-catch-all-apply 'vla-item (list lts lt)))
    (vl-catch-all-apply 'vla-load (list lts lt "acadiso.lin")))
  (not (vl-catch-all-error-p (vl-catch-all-apply 'vla-item (list lts lt)))))

(defun sx:layer (name col lt / lays l)
  (setq lays (vla-get-layers sx:doc))
  (setq l (vl-catch-all-apply 'vla-item (list lays name)))
  (if (vl-catch-all-error-p l) (setq l (vla-add lays name)))
  (vla-put-color l col)
  (if (and lt (sx:ltype lt)) (vla-put-linetype l lt))
  name)

(defun sx:ensure-style ( / st r)
  (setq st (vl-catch-all-apply 'vla-item (list (vla-get-textstyles sx:doc) *sx-style*)))
  (if (vl-catch-all-error-p st)
    (setq st (vl-catch-all-apply 'vla-add (list (vla-get-textstyles sx:doc) *sx-style*))))
  (if (not (vl-catch-all-error-p st))
    (progn
      ;; шрифт задаётся по имени гарнитуры (TrueType), как в окне стилей AutoCAD
      (setq r (vl-catch-all-apply 'vla-setfont (list st *sx-face* :vlax-false :vlax-false 204 34)))
      (if (vl-catch-all-error-p r) (sx:log (strcat "style: setfont failed " (vl-catch-all-error-message r))))
      (vl-catch-all-apply 'vla-put-width (list st 1.0))
      (vl-catch-all-apply 'vla-put-height (list st 0.0))))
  (if (tblsearch "STYLE" *sx-style*) *sx-style* (getvar "TEXTSTYLE")))

(defun sx:layers ()
  (setq sx:L   (sx:layer "SX_LINES" 7 nil)
        sx:BL  (sx:layer "SX_BLOCKS" 7 nil)
        sx:TB  (sx:layer "SX_TABLE" 7 nil)
        sx:LN   (sx:layer "SX_N" 4 (if (sx:ltype sx:ltN) sx:ltN "HIDDEN2"))
        sx:PE  (sx:layer "SX_PE" 3 "CENTER2")
        sx:KNX (sx:layer "SX_KNX" 1 nil)
        sx:T   (sx:layer "SX_TEXT" 7 nil)
        sx:B   (sx:layer "SX_BOUND" 7 (if (sx:ltype sx:ltN) sx:ltN "DASHED2"))))

;;; ---------------------------------------------------------------- ваши блоки
;;; роль -> (имя блока, масштаб, поворот°, смещение v вставки, верх для кабеля/высота)
(defun sx:roles ()
  (setq sx:bQF     "QF1"
        sx:bBUS    (sx:ru '(1064 1080 1085 1072))
        sx:bHEAD   (sx:ru '(95 1041 1086 1082 1086 1074 1080 1082 95 1089 1093 1077 1084 1072 32 1070 1085 1080 1082 1086 1084))
        sx:bXT     "XT"
        sx:bXT2    (sx:ru '(88 84 32 1073 1077 1079 32 1079 1077 1084 1083 1080))   ; XT без земли: 2 кружка (L, N)
        sx:bOut    (sx:ru '(1042 1099 1074 1086 1076))                          ; кабельный вывод (динамический блок, диск с хвостом)
        sx:bT      (sx:ru '(1041 1055))          ; трансформатор: вставка сверху, высота 13.8
        sx:bPS     (sx:ru '(1044 1088 1072 1081 1074 1077 1088))         ; блок питания: вставка снизу, высота 13.7
        sx:bMK     "MK-5-1"         ; вставка сверху, масштаб 0.6111
        sx:bKUP    (sx:ru '(95 1050 1059 1055))   ; «_КУП» — коробка уравнивания потенциалов (ДСУП)
        sx:bDom    (sx:ru '(1044 1086 1084 46 49))   ; «Дом.1» — динамический блок потребителей (v3.24)
        sx:pVis    (sx:ru '(1042 1080 1076 1080 1084 1086 1089 1090 1100 49))        ; имя свойства видимости
        sx:pDist   (sx:ru '(1056 1072 1089 1089 1090 1086 1103 1085 1080 1077 49))       ; имя свойства длины
        sx:vBusVis (sx:ru '(1053 1072 1095 1072 1083 1086 45 1087 1088 1086 1076 1086 1083 1078 1077 1085 1080 1077)))    ; состояние шины
  ;; УГО: (символ блок масштаб поворот v-вставки v-верх)
  (setq sx:ugo
    (list (list "SOCKET" (sx:ru '(1056 1086 1079 1077 1090 1082 1072 49)) 0.042788 180.0 72.41 72.41)
          (list "LAMP"   "$RECOVER_230831092053-0" 1.0 0.0 68.10 72.40)
          (list "SERVO"  (sx:ru '(1057 1077 1088 1074 1086 1087 1088 1080 1074 1086 1076 45 49)) 0.79921 0.0 64.06 72.05)
          (list "VALVE"  "EK.1" 1.0 0.0 64.06 70.56)
          (list "MOTOR"  (sx:ru '(1055 1088 1080 1074 1086 1076)) 2.5 0.0 68.10 71.10)
          (list "HEAT"   "SX_UGO_HEAT" 1.0 0.0 68.10 70.60)   ; v3.24: свой значок (был кабельный вывод)
          ;; v3.24: ваш динамический блок «Дом.1» (02_Однолинейка, образец — ЩР-2): состояние видимости, голубой (4);
          ;; нет блока — запасной значок программы. Код начинается с MOTOR — двигатель для узла КМ (AC-3).
          ;; (символ блок масштаб поворот v-вставки v-верх состояние цвет запасной-блок)
          (list "MOTOR_AC"   sx:bDom 1.252 0.0 67.95 71.10 (sx:ru '(1042 1085 1091 1090 1088 1077 1085 1085 1080 1081 32 1073 1083 1086 1082)) 4 "SX_UGO_AC")
          (list "MOTOR_ACO"  sx:bDom 1.252 0.0 67.95 71.10 (sx:ru '(1042 1085 1077 1096 1085 1080 1081 32 1073 1083 1086 1082)) 4 "SX_UGO_ACO")
          (list "MOTOR_FAN"  sx:bDom 1.252 0.0 67.95 71.10 (sx:ru '(1042 1077 1085 1090 1080 1083 1103 1090 1086 1088)) 4 "SX_UGO_FAN")
          (list "MOTOR_PUMP" sx:bDom 1.252 0.0 67.95 71.10 (sx:ru '(1053 1072 1089 1086 1089)) 4 "SX_UGO_PUMP")
          (list "MOTOR_AHU"  sx:bDom 1.252 0.0 67.95 71.10 (sx:ru '(1055 1088 1080 1090 1086 1095 1082 1072)) 4 "SX_UGO_FAN")   ; приточная установка
          (list "PANEL"      "SX_UGO_PANEL" 1.0 0.0 68.10 70.60)  ; щит
          (list "BOX"    "SX_U_BOX" 1.0 0.0 68.50 75.0)))
  ;; аппараты: (код блок масштаб вставка-сверху? высота)
  (setq sx:devs
    (list (list "T"  sx:bT  1.0 T   13.8)
          (list "PS" "SX_PSB" 1.0 T 13.75)   ; v3.28: два круга, как ваш блок «БП»; подпись — из ячейки
          (list "PK" "SX_PSK" 1.0 T 12.0)
          (list "DIM" "SX_DIM4" 1.0 T 12.0)
          (list "MK" sx:bMK 0.6111 T 9.35)
          (list "KM" "SX_KM" 1.0 T 10.0)
          (list "X"  "SX_DEV" 1.0 T 10.0))))


;;; ---------------------------------------------------------------- служебные блоки
(defun bL (x1 y1 x2 y2) (list '(0 . "LINE") '(8 . "0") (list 10 x1 y1 0.0) (list 11 x2 y2 0.0)))
(defun bLc (x1 y1 x2 y2 c) (append (bL x1 y1 x2 y2) (list (cons 62 c))))
(defun bC (x y r) (list '(0 . "CIRCLE") '(8 . "0") (list 10 x y 0.0) (cons 40 r)))
(defun bCc (x y r c) (append (bC x y r) (list (cons 62 c))))
(defun bA (x y r a1 a2) (list '(0 . "ARC") '(8 . "0") (list 10 x y 0.0) (cons 40 r) (cons 50 a1) (cons 51 a2)))
(defun bR (x1 y1 x2 y2) (list (bL x1 y1 x2 y1) (bL x2 y1 x2 y2) (bL x2 y2 x1 y2) (bL x1 y2 x1 y1)))
(defun bT (x y h s just rot)
  (append (list '(0 . "TEXT") '(8 . "0") (list 10 x y 0.0) (cons 40 h) (cons 1 s) (cons 50 rot) (cons 7 sx:style))
          (cond ((= just "M") (list '(72 . 4) (list 11 x y 0.0)))
                ((= just "R") (list '(72 . 2) (list 11 x y 0.0)))
                (t '()))))
(defun bAtt (tag x y h just rot col)
  (append (list '(0 . "ATTDEF") '(8 . "0") (list 10 x y 0.0) (cons 40 h) '(1 . "") (cons 3 tag) (cons 2 tag)
                '(70 . 0) (cons 50 rot) (cons 7 sx:style))
          (if col (list (cons 62 col)) '())
          (cond ((= just "M") (list '(72 . 4) (list 11 x y 0.0)))
                ((= just "R") (list '(72 . 2) (list 11 x y 0.0)))
                (t '()))))

(defun sx:defblock (name ents force / hasatt)
  (if (or force (not (tblsearch "BLOCK" name)))
    (progn
      (setq hasatt (vl-some '(lambda (e) (= (cdr (assoc 0 e)) "ATTDEF")) ents))
      (entmake (list '(0 . "BLOCK") (cons 2 name) (cons 70 (if hasatt 2 0)) '(10 0.0 0.0 0.0)))
      (foreach e ents (entmake e))
      (entmake '((0 . "ENDBLK") (8 . "0"))))))

;;; геометрия «преобразователя»: выводы, квадрат 9x9, диагональ, «~» слева сверху;
;;; dim = T — диммер: вместо «=» стрелка регулирования через знак и число каналов «4»
(defun sx:conv-ents (dim)
  (append
    (list (bL 0.0 0.0 0.0 -1.5) (bL 0.0 -10.5 0.0 -12.0))
    (bR -4.5 -10.5 4.5 -1.5)
    (list (bA -2.9 -3.9 0.8 0.0 pi) (bA -1.3 -3.9 0.8 pi (* 2 pi)))
    (if dim
      (list (bL -3.8 -9.8 3.8 -2.2) (bL 3.8 -2.2 2.3 -2.4) (bL 3.8 -2.2 3.6 -3.7)
            (bT 2.4 -8.9 2.2 "4" nil 0.0))
      (list (bL -4.5 -10.5 4.5 -1.5) (bL 1.0 -7.4 3.4 -7.4) (bL 1.0 -8.4 3.4 -8.4)))
    (list (bAtt "POS" -5.6 -4.6 2.5 "R" 0.0 nil) (bAtt "N" -5.6 -8.4 2.0 "R" 0.0 nil))))

    ;;; SMART-DALI DC outputs. The sheet and panel identifiers come from Excel.
(defun sx:ld-104-model (d)
  (wcmatch (strcase (sx:clean (sx:c d sx:cModel))) "SMART-DALI-104*,DALI-104,DALI-104-*"))
(defun sx:ld-p (d)
  (and (sx:has d sx:cMod) (sx:c d sx:cCh)
       (or (sx:ld-104-model d) (wcmatch (strcase (sx:clean (sx:c d sx:cModel))) "SMART-DALI2-301*"))))
(defun sx:ld-sheet (d) (sx:sheet (sx:i d)))
(defun sx:ld-index (draw / r groups found key ds item runs eligible singles members q)
  (setq sx:ld-104 nil sx:ld-sources nil sx:ld-ps nil sx:ld-heads nil sx:ld-pages nil sx:ld-da nil)
  (foreach r draw
    (if (sx:da-ref r) (setq sx:ld-da (cons (sx:da-ref r) (vl-remove (sx:da-ref r) sx:ld-da))))
    (if (and (sx:ld-p r) (/= (sx:s (sx:c r sx:cChT)) "="))
      (progn
        (setq key (list (sx:ld-sheet r) (sx:c r sx:cGrp) (sx:c r sx:cMod))
              found (assoc key groups)
              groups (cons (cons key (cons r (cdr found))) (vl-remove found groups))))))
  (foreach item groups
    (setq sx:ld-pages (cons (caar item) sx:ld-pages))
    (setq runs (sx:mod-runs (cdr item) draw))
    (foreach ds runs
      (setq sx:ld-heads (cons (sx:i (car ds)) sx:ld-heads))
      ;; Сначала проверяем каждый корпус, затем всю группу питания.
      (if (null (cdr runs))
        (cond ((sx:ld-104-run ds draw)
               (setq eligible (append (mapcar 'sx:i ds) eligible)))
              ((and (null (cdr ds)) (sx:ld-301-single (car ds) draw))
               (setq singles (cons (sx:i (car ds)) singles)))))))
  (foreach q draw
    (if (and (sx:ld-inline-p q) (or (member (sx:i q) eligible) (member (sx:i q) singles)))
      (progn
        (setq members (vl-remove-if-not
          '(lambda (r) (and (equal (sx:c q sx:cQFown) (sx:c r sx:cGrp))
                           (sx:c r sx:cCh) (/= "=" (sx:s (sx:c r sx:cChT))))) draw))
        ;; Общий БП допускает отдельный 301. Его корпус и выход остаются штатными.
        (if (and (member q members) (vl-some '(lambda (r) (member (sx:i r) eligible)) members)
                 (vl-every '(lambda (r)
                   (and (or (member (sx:i r) eligible) (member (sx:i r) singles))
                        (= (sx:ld-sheet q) (sx:ld-sheet r))
                        (>= (sx:u r) (sx:u q))
                        (or (= (sx:i r) (sx:i q))
                            (and (not (sx:has r sx:cQFown))
                                 (not (sx:has r sx:cDevC1))
                                 (not (sx:has r (1+ sx:cDevC1)))
                                 (not (sx:has r (+ sx:cDevC1 2))))))) members))
          (setq sx:ld-sources (cons (sx:i q) sx:ld-sources)
                sx:ld-104 (append (vl-remove-if-not '(lambda (i) (member i eligible))
                                   (mapcar 'sx:i members)) sx:ld-104))))))
  (foreach r draw
    (if (and (sx:has r sx:cQFown) (not (sx:is1 r sx:cXT)) (not (sx:c r sx:cCh))
             (= "MK" (sx:s (sx:c r sx:cDevC1))) (= "PS" (sx:s (sx:c r (1+ sx:cDevC1))))
             (not (sx:has r (+ sx:cDevC1 2))) (not (sx:has r sx:cCab))
             (vl-some '(lambda (key) (and (= (caar key) (sx:ld-sheet r))
                                        (equal (cadar key) (sx:c r sx:cQFown)))) groups))
      (setq sx:ld-ps (cons (sx:i r) sx:ld-ps)))))
(defun sx:ld-ps-p (d) (member (sx:i d) sx:ld-ps))
;;; Ostrov: MK, supply and first driver on one outgoing channel.
;;; Keep the existing separate-row path for older spreadsheets.
(defun sx:ld-inline-p (d)
  (and (sx:ld-p d) (sx:has d sx:cQFown) (sx:is1 d sx:cXT)
       (= "MK" (sx:s (sx:c d sx:cDevC1)))
       (= "PS" (sx:s (sx:c d (1+ sx:cDevC1))))
       (not (sx:has d (+ sx:cDevC1 2))) (member (sx:i d) sx:ld-heads)))
(defun sx:ld-301-single (d draw)
  (and (wcmatch (strcase (sx:clean (sx:c d sx:cModel))) "SMART-DALI2-301*")
       (sx:is1 d sx:cXT) (= 1 (sx:n (sx:c d sx:cCh)))
       (not (vl-some '(lambda (r)
         (and (/= (sx:i r) (sx:i d)) (sx:c r sx:cCh)
              (/= "=" (sx:s (sx:c r sx:cChT)))
              (= (sx:ld-sheet r) (sx:ld-sheet d))
              (equal (sx:c r sx:cMod) (sx:c d sx:cMod)))) draw))))
(defun sx:ld-source-p (q) (member (sx:i q) sx:ld-sources))
(defun sx:ld-104-p (d) (member (sx:i d) sx:ld-104))
(defun sx:ld-104-run (ds draw / head ch prev ok row)
  (setq head (car ds) prev 0 ok T)
  (foreach row ds
    (setq ch (sx:n (sx:c row sx:cCh)))
    (if (not (and (sx:ld-104-model row)
                  (sx:is1 row sx:cXT) (> ch prev) (<= ch 4) (= ch (fix ch))
                  (or (> prev 0) (= ch 1))))
      (setq ok nil))
    (setq prev ch))
  (and ok (not (vl-some '(lambda (r)
    (and (sx:c r sx:cCh) (/= "=" (sx:s (sx:c r sx:cChT)))
         (not (member r ds))
         (= (sx:ld-sheet head) (sx:ld-sheet r))
         (equal (sx:c head sx:cMod) (sx:c r sx:cMod)))) draw))))

;;; Один выход БП. Подъём справа от БП, общая линия выше флажков DALI.
(defun sx:ld-input (d) (if (sx:ld-104-p d) (+ sx:vXTtop 23.89) 149.75))
(defun sx:ld-104-feed (q top rows / u heads input tap riser bus end x d)
  (setq u (sx:u q) input (sx:ld-input q)
        heads (vl-remove-if-not '(lambda (r) (member (sx:i r) sx:ld-heads)) rows)
        end (apply 'max (mapcar 'sx:u heads)))
  (sx:line u top u input sx:L)
  (if (> end u)
    (progn
      (setq tap (/ (+ top input) 2.0) riser (+ u 6.0) bus (+ sx:vXTtop 44.0))
      (sx:dot u tap sx:L)
      (sx:line u tap riser tap sx:L)
      (sx:line riser tap riser bus sx:L)
      (sx:line riser bus end bus sx:L)
      (foreach d heads
        (setq x (sx:u d))
        (if (> x u)
          (progn
            (if (< x end) (sx:dot x bus sx:L))
            (sx:line x bus x (sx:ld-input d) sx:L)))))))

;;; Геометрия FB764–FB779 из 02.9 ЩБП11. Начало блока на входе питания.
(defun sx:ld-104-block (force / ents x k label box factor)
  (setq ents (list (bLc -2.97 0 17.03 0 0) (bLc -2.97 0 -2.97 -9.62 0)
                   (bLc 17.03 0 17.03 -9.62 0) (bLc -2.97 -9.62 17.03 -9.62 0)
                   (bLc -2.97 -4.62 17.03 -4.62 0)
                   (bLc 14.53 0 14.53 5.74 0) (bLc 14.53 5.74 12.53 9.23 0)
                   (bLc 14.53 5.74 16.53 9.23 0) (bLc 12.53 9.23 12.53 17.23 0)
                   (bLc 16.53 9.23 16.53 17.23 0) (bLc 12.53 17.23 16.53 17.23 0)
                   (bAtt "REF" 14.53 13.23 2.5 "M" (/ pi 2) 0))
        k 1 x -0.47)
  (repeat 4
    (if (> k 1) (setq ents (cons (bLc (- x 2.5) -4.62 (- x 2.5) -9.62 0) ents)))
    (setq label (bT x -7.12 2.5 (strcat "CH" (itoa k)) "M" 0.0)
          box (textbox label)
          factor (min 1.0 (/ 4.35 (max 0.1 (- (caadr box) (caar box)))))
          ents (cons (append label (list (cons 41 factor) '(62 . 0))) ents)
          x (+ x 5.0) k (1+ k)))
  (sx:defblock "SX_LD104" ents force))

(defun sx:ld-104-lines (ds / u r ch x y out)
  (setq u (sx:u (car ds)))
  (foreach r ds
    (setq ch (fix (sx:n (sx:c r sx:cCh))) x (sx:u r)
          out (+ u (nth (1- ch) '(0.0 4.53 9.05 13.57)))
          y (+ sx:vXTtop (nth (1- ch) '(0.0 4.23 8.75 13.28))))
    (sx:line out (+ sx:vXTtop 14.27) out y sx:L)
    (if (> ch 1)
      (progn (sx:line out y x y sx:L) (sx:line x y x sx:vXTtop sx:L)))))

(defun sx:ld-104-insert (x y ref / ob a)
  (setq ob (sx:insv "SX_LD104" x y 1.0 0.0 (list ref) sx:BL))
  (sx:red ob)
  (foreach a (vlax-invoke ob 'GetAttributes) (sx:attfit a 7.6)))
(defun sx:ld-104-module (ds / d pos ref)
  (setq d (car ds) pos (sx:s (sx:c d sx:cMod)) ref pos)
  (if (= (length sx:ld-da) 1)
    (progn
      (setq ref (car sx:ld-da))
      (sx:text-fit (- (sx:u d) 1.8) (+ sx:vXTtop 20.25) 2.5 pos sx:T 15.5)))
  (sx:ld-104-insert (sx:u d) (+ sx:vXTtop 23.89) ref)
  (sx:ld-104-lines ds))

(defun sx:ld-inline-feed (u top heads / bus end x)
  (setq bus 152.0 end (apply 'max heads))
  (sx:line u top u 149.75 sx:L)
  (if (> end u)
    (progn
      (sx:dot u bus sx:L)
      (sx:line u bus (- end 1.25) bus sx:L)
      (foreach x heads
        (if (> x u)
          (progn
            (if (= x end)
              (sx:line (- x 1.25) bus x (- bus 1.25) sx:L)
              (progn (sx:dot x bus sx:L) (sx:line x bus x (- bus 1.25) sx:L)))
            (sx:line x (- bus 1.25) x 149.75 sx:L)))))))



;;; Arlight: use the native driver and coil blocks from the project library.
(setq sx:bDaliDriver (sx:ru '(1044 1088 1072 1081 1074 1077 1088))
      sx:bCoil (sx:ru '(1050 1084 1082 1072)))
(defun sx:ld-blocks (force)
  (sx:ld-104-block force)

  (sx:defblock "SX_UGO_PS_REF"
    (list (bLc -5.2 -3.0 -5.2 3.0 0)
          (bLc -6.4 1.0 -5.2 3.0 0) (bLc -4.0 1.0 -5.2 3.0 0)
          (bAtt "POS" -2.8 -1.25 2.5 "L" 0.0 nil)) force))
(defun sx:ld-ps-ugo (d u / pos)
  (setq pos (car (sx:ps-label (sx:c d (1+ sx:cDev1)) "PS")))
  (sx:red (sx:insv "SX_UGO_PS_REF" u 68.10 1.0 0.0 (list pos) sx:BL)))


;;; The power supply stays in its own column. One DC feed per driver.
(defun sx:ld-supply (u top heads / x end bus)
  (setq bus 152.0 end (apply 'max heads))
  (sx:line u top u (+ bus 1.25) sx:L)
  (sx:line u (+ bus 1.25) (+ u 1.25) bus sx:L)
  (sx:line (+ u 1.25) bus (- end 1.25) bus sx:L)
  (foreach x heads
    (if (= x end) (sx:line (- x 1.25) bus x (- bus 1.25) sx:L)
      (progn (sx:dot x bus sx:L) (sx:line x bus x (- bus 1.25) sx:L)))
    (sx:line x (- bus 1.25) x 149.75 sx:L)))
(defun sx:ld-driver-insert (u mod / driver attr)
  (setq driver (sx:insv sx:bDaliDriver u 136.0 1.0 0.0 (list (substr mod 2)) sx:BL))
  (foreach attr (vlax-invoke driver 'GetAttributes) (sx:attfit attr 2.02) (vla-move attr (vlax-3d-point '(0.0 0.0 0.0)) (vlax-3d-point '(-0.2 0.0 0.0)))))
(defun sx:ld-module (ds left right / d u model mod x lastx r)
  (setq d (car ds) u (sx:u d) model (sx:s (sx:c d sx:cModel)) mod (sx:s (sx:c d sx:cMod))
        lastx (apply 'max (mapcar 'sx:u ds)))
  (sx:ld-driver-insert u mod)
  (sx:text-fit (+ u 3.2) 146.0 2.2 model sx:T 22.0)
  (sx:text (+ u 3.2) 142.6 2.1 "+/-" sx:T)
  (if (> lastx u) (sx:line u 136.0 (- lastx 1.4) 136.0 sx:L))
  (foreach r ds
    (setq x (sx:u r))
    (if (> x u) (sx:line (- x 1.4) 136.0 x 134.6 sx:L)
      (sx:line x 136.0 x 134.6 sx:L))
    (sx:text (+ x 2.8) 136.7 2.5 (sx:s (sx:c r sx:cCh)) sx:T))
  (sx:line (- u 2.5) 132.7 u 136.0 sx:KNX)
  (sx:line (- u 2.45) 134.45 (- u 0.9) 133.28 sx:KNX) (sx:line (- u 1.8) 135.3 (- u 0.25) 134.13 sx:KNX))

;;; Carry KNX over the existing uninterrupted sheets. Use separate, labelled
;;; bus entries on each mixed sheet. Never infer a gateway when several exist.
(defun sx:ld-buses (segs draw / entry ds d x y page items old branch feeds left right pre)
  (setq y sx:vKNX)
  (foreach entry segs
   (foreach ds (sx:mod-runs (cdr entry) draw)
    (setq d (car ds) page (sx:ld-sheet d) x (- (sx:u d) 4.3))
    (cond ((sx:ld-104-p d) nil)
          ((sx:ld-p d)
           (setq x (+ x 1.8) old (assoc page items) items (cons (cons page (cons x (cdr old))) (vl-remove old items))))
          ((>= page (apply 'min sx:ld-pages))
           (sx:line (- x 12.0) y x y sx:KNX) (sx:arr (- x 10.0) y 1 sx:KNX)
           (sx:text-fit (- x 9.0) (+ y 0.7) 2.2 "KNX" sx:KNX 8.5))
          (t (setq pre (cons (list x (+ (apply 'max (mapcar 'sx:u ds)) 6.9)) pre))))))
  (if pre (sx:hline (apply 'min (mapcar 'car pre)) (apply 'max (mapcar 'cadr pre)) y sx:KNX))
  (foreach feeds items
    (setq y 132.7 left (apply 'min (cdr feeds)) right (apply 'max (cdr feeds)))
    (sx:line (- left 13.0) y right y sx:KNX)
    (sx:arr (- left 11.0) y 1 sx:KNX)
    (if (= (length sx:ld-da) 1) (sx:text-fit (- left 10.0) (+ y 0.55) 2.1 (car sx:ld-da) sx:KNX 8.8))
    (sx:text-fit (- left 10.0) (+ y 3.7) 2.1 "DALI" sx:KNX 8.8)
    (foreach x (cdr feeds) (if (< x right) (sx:dot x y sx:KNX)))))


(defun sx:make-ps (force)
  (sx:defblock "SX_PSB" (list (bLc 0.0 0.0 0.0 -2.5 0) (bCc 0.0 -5.0 2.5 0) (bCc 0.0 -8.75 2.5 0)
                              (bLc 0.0 -11.25 0.0 -13.75 0)
                              (bAtt "POS" -3.4 -5.48 2.5 "R" 0.0 nil) (bAtt "W" -3.4 -9.14 2.5 "R" 0.0 nil)
                              (bAtt "V" -3.4 -12.91 2.5 "R" 0.0 nil)) force))

;;; HDL: узел датчиков протечки. Строки модуля могут переходить на другой лист.
(defun sxwd:cap (d / m)
  (setq m (strcase (sx:clean (sx:c d sx:cModel))))
  (cond ((member m '("HDL M/S24.1" "M/S24.1")) 24)
        ((member m '("HDL M/S48.1" "M/S48.1")) 48)))
(defun sxwd:id (d) (sx:s (sx:c d sx:cMod)))
(defun sxwd:line-p (d)
  (wcmatch (strcase (sx:clean (sx:c d sx:cLine))) "WD,WD.*,WD-*,WD#*"))
(defun sxwd:active (d)
  (and (sx:has d sx:cLine)
       (not (member (strcase (sx:clean (sx:c d sx:cLine))) (list (sx:ru '(1056 1045 1047 1045 1056 1042)) (sx:ru '(1056 1077 1079 1077 1088 1074)) "RESERVE")))))
(defun sxwd:member (d)
  (and (assoc (sxwd:id d) sxwd:groups)
       (or (sx:has d sx:cCh) (sx:has d sx:cLine) (sx:has d sx:cQFown))))
(defun sxwd:channel (d) (sx:n (sx:c d sx:cCh)))
(defun sxwd:valid-ps (s / p)
  (setq p (sx:ps-label s "PS"))
  (and (> (atof (cadr p)) 0) (= 12.0 (atof (caddr p)))))
(defun sxwd:index (draw / sxwd:groups d id g q prev ch item)
  (foreach d draw
    (if (and (sxwd:cap d) (sxwd:line-p d) (not (assoc (sxwd:id d) sxwd:groups)))
      (setq sxwd:groups (cons (list (sxwd:id d)) sxwd:groups))))
  (foreach item sxwd:groups
    (setq id (car item)
          g (vl-remove-if-not '(lambda (d) (and (= id (sxwd:id d)) (sxwd:member d))) draw)
          q (car g) prev nil)
    (if (or (= id "") (not (sx:has q sx:cQFown))
            (/= (sx:s (sx:c q sx:cDevC1)) "PS")
            (not (sxwd:valid-ps (sx:c q sx:cDev1))))
      (sx:node-problem (strcat id (sx:ru '(32 87 68 46 32 1042 32 1087 1077 1088 1074 1086 1081 32 1089 1090 1088 1086 1082 1077 32 1085 1091 1078 1085 1099 32 1072 1074 1090 1086 1084 1072 1090 32 69 32 1080 32 1041 1055 32 1074 32 73 44 32 1085 1072 1087 1088 1080 1084 1077 1088 32 1041 1055 32 80 83 46 52 124 54 48 32 87 124 49 50 32 86 32 68 67)))))
    (foreach d g
      (setq ch (sxwd:channel d))
      (if (or (not (sxwd:cap d)) (/= (sxwd:cap d) (sxwd:cap q))
              (< ch 1) (> ch (sxwd:cap d)) (/= ch (fix ch))
              (and prev (or (/= (sx:i d) (1+ (sx:i prev))) (<= ch (sxwd:channel prev))
                            (sx:has d sx:cQFown) (sx:has d 9)))
              (not (sx:modkey d)) (sx:has d 10) (sx:has d 11)
              (and (sxwd:active d) (not (sxwd:line-p d))))
        (sx:node-problem (strcat id " WD B" (itoa (1+ (sx:i d))) (sx:ru '(46 32 1055 1088 1086 1074 1077 1088 1100 1090 1077 32 1087 1086 1088 1103 1076 1086 1082 32 1084 1077 1089 1090 44 32 1085 1086 1084 1077 1088 1072 32 1082 1072 1085 1072 1083 1086 1074 32 1080 32 1072 1087 1087 1072 1088 1072 1090 1099 46 32 1056 1077 1079 1077 1088 1074 32 1091 1082 1072 1078 1080 1090 1077 32 1074 32 78 46)))))
      (setq prev d))
    (setq sxwd:groups (subst (cons id g) item sxwd:groups)))
  sxwd:groups)

;;; Вид четырёхпроводного датчика из SkyView, блок *U173. Без скрытого атрибута.
(defun sxwd:blocks (/ shapes)
  (if (not (tblsearch "BLOCK" "SX_WD_SENSOR"))
    (progn
      (setq shapes '(
        ((0 . "ARC") (100 . "AcDbEntity") (67 . 0) (8 . "0") (370 . 25) (100 . "AcDbCircle") (10 0.0 -7.5 0.0) (40 . 7.5) (210 0.0 0.0 1.0) (100 . "AcDbArc") (50 . 3.14159) (51 . 0.0))
        ((0 . "LWPOLYLINE") (100 . "AcDbEntity") (67 . 0) (8 . "0") (370 . 25) (100 . "AcDbPolyline") (90 . 6) (70 . 0) (43 . 0.0) (38 . 0.0) (39 . 0.0) (10 7.5 -7.5) (10 7.5 -0.75) (10 6.75 0.0) (10 -6.75 0.0) (10 -7.5 -0.75) (10 -7.5 -7.5) (210 0.0 0.0 1.0))
        ((0 . "MTEXT") (100 . "AcDbEntity") (67 . 0) (8 . "0") (370 . 25) (100 . "AcDbMText") (10 0.0 -8.32 0.0) (40 . 2.15) (41 . 10.9771) (46 . 0.0) (71 . 5) (72 . 5) (1 . "\\pxsm0.6;{\\W0.68;\\U+0434\\U+0430\\U+0442\\U+0447\\U+0438\\U+043A \\U+043F\\U+0440\\U+043E\\U+0442\\U+0435\\U+0447\\U+043A\\U+0438}") (7 . "UNC_A") (210 0.0 0.0 1.0) (11 1.0 0.0 0.0) (42 . 9.29235) (43 . 5.00134) (50 . 0.0) (73 . 1) (44 . 1.0))
        ((0 . "MTEXT") (100 . "AcDbEntity") (67 . 0) (8 . "0") (370 . 25) (100 . "AcDbMText") (10 -4.83684 -4.5074 0.0) (40 . 1.7) (41 . 4.58149) (46 . 0.0) (71 . 1) (72 . 5) (1 . "12V+") (7 . "UNC_A") (210 0.0 0.0 1.0) (11 6.12323e-17 1.0 0.0) (42 . 3.71108) (43 . 1.70122) (50 . 1.5708) (73 . 1) (44 . 1.0))
        ((0 . "MTEXT") (100 . "AcDbEntity") (67 . 0) (8 . "0") (370 . 25) (100 . "AcDbMText") (10 -2.21184 -4.5074 0.0) (40 . 1.7) (41 . 4.58149) (46 . 0.0) (71 . 1) (72 . 5) (1 . "12V-") (7 . "UNC_A") (210 0.0 0.0 1.0) (11 6.12323e-17 1.0 0.0) (42 . 3.71108) (43 . 1.70122) (50 . 1.5708) (73 . 1) (44 . 1.0))
        ((0 . "MTEXT") (100 . "AcDbEntity") (67 . 0) (8 . "0") (370 . 25) (100 . "AcDbMText") (10 0.413164 -4.5074 0.0) (40 . 1.7) (41 . 4.58149) (46 . 0.0) (71 . 1) (72 . 5) (1 . "REL") (7 . "UNC_A") (210 0.0 0.0 1.0) (11 6.12323e-17 1.0 0.0) (42 . 2.67334) (43 . 1.70122) (50 . 1.5708) (73 . 1) (44 . 1.0))
        ((0 . "LWPOLYLINE") (100 . "AcDbEntity") (67 . 0) (8 . "0") (370 . 25) (100 . "AcDbPolyline") (90 . 4) (70 . 1) (43 . 0.0) (38 . 0.0) (39 . 0.0) (10 -5.25 -4.90654) (10 -5.25 0.0) (10 -2.625 0.0) (10 -2.625 -4.90654) (210 0.0 0.0 1.0))
        ((0 . "LWPOLYLINE") (100 . "AcDbEntity") (67 . 0) (8 . "0") (370 . 25) (100 . "AcDbPolyline") (90 . 4) (70 . 1) (43 . 0.0) (38 . 0.0) (39 . 0.0) (10 -2.625 -4.90654) (10 -2.625 0.0) (10 0.0 0.0) (10 0.0 -4.90654) (210 0.0 0.0 1.0))
        ((0 . "LWPOLYLINE") (100 . "AcDbEntity") (67 . 0) (8 . "0") (370 . 25) (100 . "AcDbPolyline") (90 . 4) (70 . 1) (43 . 0.0) (38 . 0.0) (39 . 0.0) (10 0.0 -4.90654) (10 0.0 0.0) (10 2.625 0.0) (10 2.625 -4.90654) (210 0.0 0.0 1.0))
        ((0 . "MTEXT") (100 . "AcDbEntity") (67 . 0) (8 . "0") (370 . 25) (100 . "AcDbMText") (10 3.03816 -4.5074 0.0) (40 . 1.7) (41 . 4.58149) (46 . 0.0) (71 . 1) (72 . 5) (1 . "REL") (7 . "UNC_A") (210 0.0 0.0 1.0) (11 6.12323e-17 1.0 0.0) (42 . 2.67334) (43 . 1.70122) (50 . 1.5708) (73 . 1) (44 . 1.0))
        ((0 . "LWPOLYLINE") (100 . "AcDbEntity") (67 . 0) (8 . "0") (370 . 25) (100 . "AcDbPolyline") (90 . 4) (70 . 1) (43 . 0.0) (38 . 0.0) (39 . 0.0) (10 2.625 -4.90654) (10 2.625 0.0) (10 5.25 0.0) (10 5.25 -4.90654) (210 0.0 0.0 1.0))
        ((0 . "MTEXT") (100 . "AcDbEntity") (67 . 0) (8 . "0") (370 . 25) (100 . "AcDbMText") (10 -1.55 -11.2 0.0) (40 . 1.875) (41 . 3.11627) (46 . 0.0) (71 . 1) (72 . 5) (1 . "YE") (7 . "UNC_A") (210 0.0 0.0 1.0) (11 1.0 0.0 0.0) (42 . 2.14573) (43 . 1.87634) (50 . 0.0) (73 . 1) (44 . 1.0))
        ((0 . "HATCH") (100 . "AcDbEntity") (67 . 0) (8 . "0") (62 . 1) (370 . 25) (100 . "AcDbHatch") (10 0.0 0.0 0.0) (210 0.0 0.0 1.0) (2 . "SOLID") (70 . 1) (71 . 0) (91 . 1) (92 . 7) (72 . 0) (73 . 1) (93 . 4) (10 -1.3125 0.0 0.0) (10 -1.3125 1.14161 0.0) (10 -3.9375 1.14161 0.0) (10 -3.9375 0.0 0.0) (97 . 0) (75 . 1) (76 . 1) (47 . 0.00758987) (98 . 1) (10 -2.11272 0.567015 0.0) (450 . 0) (451 . 0) (460 . 0.0) (461 . 0.0) (452 . 0) (462 . 0.0) (453 . 2) (463 . 0.0) (63 . 5) (421 . 255) (463 . 1.0) (63 . 2) (421 . 16776960) (470 . "LINEAR"))
        ((0 . "LWPOLYLINE") (100 . "AcDbEntity") (67 . 0) (8 . "0") (370 . 25) (100 . "AcDbPolyline") (90 . 4) (70 . 1) (43 . 0.0) (38 . 0.0) (39 . 0.0) (10 -3.9375 0.0) (10 -3.9375 1.14161) (10 -1.3125 1.14161) (10 -1.3125 0.0) (210 0.0 0.0 1.0))
        ((0 . "HATCH") (100 . "AcDbEntity") (67 . 0) (8 . "0") (62 . 82) (370 . 25) (100 . "AcDbHatch") (10 0.0 0.0 0.0) (210 0.0 0.0 1.0) (2 . "SOLID") (70 . 1) (71 . 0) (91 . 1) (92 . 7) (72 . 0) (73 . 1) (93 . 4) (10 -1.3125 1.14161 0.0) (10 -1.3125 0.0 0.0) (10 1.3125 0.0 0.0) (10 1.3125 1.14161 0.0) (97 . 0) (75 . 1) (76 . 1) (47 . 0.0194181) (98 . 1) (10 0.0721171 0.624264 0.0) (450 . 0) (451 . 0) (460 . 0.0) (461 . 0.0) (452 . 0) (462 . 0.0) (453 . 2) (463 . 0.0) (63 . 5) (421 . 255) (463 . 1.0) (63 . 2) (421 . 16776960) (470 . "LINEAR"))
        ((0 . "LWPOLYLINE") (100 . "AcDbEntity") (67 . 0) (8 . "0") (370 . 25) (100 . "AcDbPolyline") (90 . 4) (70 . 1) (43 . 0.0) (38 . 0.0) (39 . 0.0) (10 -1.3125 0.0) (10 -1.3125 1.14161) (10 1.3125 1.14161) (10 1.3125 0.0) (210 0.0 0.0 1.0))
        ((0 . "LWPOLYLINE") (100 . "AcDbEntity") (67 . 0) (8 . "0") (370 . 25) (100 . "AcDbPolyline") (90 . 4) (70 . 1) (43 . 0.0) (38 . 0.0) (39 . 0.0) (10 1.3125 0.0) (10 1.3125 1.14161) (10 3.9375 1.14161) (10 3.9375 0.0) (210 0.0 0.0 1.0))
        ((0 . "HATCH") (100 . "AcDbEntity") (67 . 0) (8 . "0") (62 . 1) (370 . 25) (100 . "AcDbHatch") (10 0.0 0.0 0.0) (210 0.0 0.0 1.0) (2 . "SOLID") (70 . 1) (71 . 0) (91 . 1) (92 . 7) (72 . 0) (73 . 1) (93 . 4) (10 -2.625 0.0 0.0) (10 -2.625 1.14161 0.0) (10 -5.25 1.14161 0.0) (10 -5.25 0.0 0.0) (97 . 0) (75 . 1) (76 . 1) (47 . 0.00758987) (98 . 1) (10 -3.42522 0.567015 0.0) (450 . 0) (451 . 0) (460 . 0.0) (461 . 0.0) (452 . 0) (462 . 0.0) (453 . 2) (463 . 0.0) (63 . 5) (421 . 255) (463 . 1.0) (63 . 2) (421 . 16776960) (470 . "LINEAR"))
        ((0 . "LWPOLYLINE") (100 . "AcDbEntity") (67 . 0) (8 . "0") (370 . 25) (100 . "AcDbPolyline") (90 . 4) (70 . 1) (43 . 0.0) (38 . 0.0) (39 . 0.0) (10 -5.25 0.0) (10 -5.25 1.14161) (10 -2.625 1.14161) (10 -2.625 0.0) (210 0.0 0.0 1.0))
        ((0 . "HATCH") (100 . "AcDbEntity") (67 . 0) (8 . "0") (62 . 82) (370 . 25) (100 . "AcDbHatch") (10 0.0 0.0 0.0) (210 0.0 0.0 1.0) (2 . "SOLID") (70 . 1) (71 . 0) (91 . 1) (92 . 7) (72 . 0) (73 . 1) (93 . 4) (10 2.625 1.14161 0.0) (10 2.625 0.0 0.0) (10 5.25 0.0 0.0) (10 5.25 1.14161 0.0) (97 . 0) (75 . 1) (76 . 1) (47 . 0.0194181) (98 . 1) (10 4.00962 0.624264 0.0) (450 . 0) (451 . 0) (460 . 0.0) (461 . 0.0) (452 . 0) (462 . 0.0) (453 . 2) (463 . 0.0) (63 . 5) (421 . 255) (463 . 1.0) (63 . 2) (421 . 16776960) (470 . "LINEAR"))
        ((0 . "LWPOLYLINE") (100 . "AcDbEntity") (67 . 0) (8 . "0") (370 . 25) (100 . "AcDbPolyline") (90 . 4) (70 . 1) (43 . 0.0) (38 . 0.0) (39 . 0.0) (10 2.625 0.0) (10 2.625 1.14161) (10 5.25 1.14161) (10 5.25 0.0) (210 0.0 0.0 1.0))
        ((0 . "HATCH") (100 . "AcDbEntity") (67 . 0) (8 . "0") (62 . 30) (420 . 16292126) (370 . 25) (100 . "AcDbHatch") (10 0.0 0.0 0.0) (210 0.0 0.0 1.0) (2 . "SOLID") (70 . 1) (71 . 0) (91 . 1) (92 . 7) (72 . 0) (73 . 1) (93 . 4) (10 2.625 0.0 0.0) (10 2.625 1.14161 0.0) (10 0.0 1.14161 0.0) (10 0.0 0.0 0.0) (97 . 0) (75 . 1) (76 . 1) (47 . 0.0486481) (98 . 1) (10 1.14837 0.774466 0.0) (450 . 0) (451 . 0) (460 . 0.0) (461 . 0.0) (452 . 0) (462 . 0.0) (453 . 2) (463 . 0.0) (63 . 5) (421 . 255) (463 . 1.0) (63 . 2) (421 . 16776960) (470 . "LINEAR"))
        ((0 . "LWPOLYLINE") (100 . "AcDbEntity") (67 . 0) (8 . "0") (370 . 25) (100 . "AcDbPolyline") (90 . 4) (70 . 1) (43 . 0.0) (38 . 0.0) (39 . 0.0) (10 0.0 0.0) (10 0.0 1.14161) (10 2.625 1.14161) (10 2.625 0.0) (210 0.0 0.0 1.0))
        ((0 . "HATCH") (100 . "AcDbEntity") (67 . 0) (8 . "0") (62 . 160) (370 . 25) (100 . "AcDbHatch") (10 0.0 0.0 0.0) (210 0.0 0.0 1.0) (2 . "SOLID") (70 . 1) (71 . 0) (91 . 1) (92 . 7) (72 . 0) (73 . 1) (93 . 4) (10 2.22045e-16 0.0 0.0) (10 -2.22045e-16 1.14161 0.0) (10 -2.625 1.14161 0.0) (10 -2.625 0.0 0.0) (97 . 0) (75 . 1) (76 . 1) (47 . 0.0321448) (98 . 1) (10 -1.38924 0.324684 0.0) (450 . 0) (451 . 0) (460 . 0.0) (461 . 0.0) (452 . 0) (462 . 0.0) (453 . 2) (463 . 0.0) (63 . 5) (421 . 255) (463 . 1.0) (63 . 2) (421 . 16776960) (470 . "LINEAR"))
        ((0 . "LWPOLYLINE") (100 . "AcDbEntity") (67 . 0) (8 . "0") (370 . 25) (100 . "AcDbPolyline") (90 . 4) (70 . 1) (43 . 0.0) (38 . 0.0) (39 . 0.0) (10 -2.625 0.0) (10 -2.625 1.14161) (10 0.0 1.14161) (10 0.0 0.0) (210 0.0 0.0 1.0))
      ))
      (sx:defblock "SX_WD_SENSOR"
        (mapcar '(lambda (e) (if (assoc 7 e) (subst (cons 7 sx:style) (assoc 7 e) e) e)) shapes) nil)))
  (sx:defblock "SX_WD_X4"
    (append
      (list (bL -3.0 -1.3 3.0 -1.3) (bL 0 -1.3 0 -2.0))
      (apply 'append (mapcar '(lambda (x)
        (list (bC x 0 0.78) (bL (- x 0.64) -0.64 (+ x 0.64) 0.64))) '(-3.0 -1.0 1.0 3.0)))) nil))
(defun sxwd:wire (x y a b col)
  (entmake (list '(0 . "LINE") (cons 8 sx:L) (cons 62 col)
                 (cons 10 (sx:pt x y)) (cons 11 (sx:pt a b)))))
(defun sxwd:insert (name x y scale)
  (entmake (list '(0 . "INSERT") (cons 8 sx:BL) (cons 2 name) (cons 10 (sx:pt x y))
                 (cons 41 scale) (cons 42 scale) (cons 43 scale))))
(defun sxwd:pin (x y)
  (entmake (list '(0 . "CIRCLE") (cons 8 sx:L) (cons 10 (sx:pt x y)) '(40 . 1.0)))
  (sx:line (- x 0.85) (+ y 0.85) (+ x 0.85) (- y 0.85) sx:L))
(defun sxwd:drop (x n active / a p)
  (sx:text-fit (- x 1.0) 149.7 2.5 (itoa n) sx:T 5.0)
  (sx:line x 148.8 x 143.0 sx:L)
  (sxwd:pin x 142.0)
  (sx:text-fit (+ x 1.6) 140.9 2.0 "IN" sx:T 4.0)
  (if active
    (progn
      (sxwd:wire x 141.0 x 139.0 30)
      (sxwd:wire x 139.0 (+ x 1.0) 137.5 30)
      (foreach p '((-3.0 136.5 1) (-1.0 134.5 5) (1.0 137.5 30) (3.0 132.5 3))
        (setq a (+ x (car p)))
        (sxwd:wire a (cadr p) a 130.0 (caddr p)))
      (sxwd:insert "SX_WD_X4" x 129.22 1.0)
      (sx:line x 127.22 x 73.1 sx:L)
      (sxwd:insert "SX_WD_SENSOR" x 73.1 (/ 2.0 3.0)))))
;;; cells = ((x channel wired) ...), one segment per sheet.
(defun sxwd:segment (cells id cap before after / x a b left right rail y col c)
  (sxwd:blocks)
  (setq x (caar cells) a (- x 6.0) b (+ (car (last cells)) 7.5)
        left (- x 9.0) right (+ b 1.0))
  (sx:line a 146 b 146 sx:L)
  (sx:line a 156 b 156 sx:L)
  (if before (sx:breakv a 147.5 154.5 sx:L) (sx:line a 146 a 156 sx:L))
  (if after (sx:breakv b 147.5 154.5 sx:L) (sx:line b 146 b 156 sx:L))
  (sx:text-fit (+ a 3.2) 153.15 2.5 (strcat "M/S" (itoa cap) ".1  " id) sx:T (min 35.0 (- b a 3.8)))
  (sx:line left sx:vKNX right sx:vKNX sx:KNX)
  (sx:line (- x 4.5) sx:vKNX (- x 4.5) 153.8 sx:KNX)
  (entmake (list '(0 . "CIRCLE") (cons 8 sx:KNX) (cons 10 (sx:pt (- x 4.5) 153.0)) '(40 . 0.8)))
  (sx:text-fit (- x 3) 157 2.5 "KNX" sx:KNX 8.0)
  (if (and (= cap 48) (not before))
    (progn
      (sx:line (+ x 6) 156 (+ x 6) 164 sx:L)
      (sxwd:pin (+ x 6) 165)
      (if (cdr cells)
        (sx:text-fit (+ x 8) 164 2.5 "20-30 V DC" sx:T 15.0)
        (sx:textr (+ x 7) 166.7 2.5 "20-30 V DC" sx:T 90))))
  (if (not before)
    (progn
      (sx:line x 162.94 (+ left 0.75) 162.94 sx:L)
      ;; Переход однолинейного вывода в пару проводников.
      (sx:rect (- left 0.35) 162.0 (+ left 1.85) 162.94 sx:L)
      (sxwd:wire left 162.0 left 136.5 1)
      (sxwd:wire (+ left 1.5) 162.0 (+ left 1.5) 134.5 5)
      (sx:text-fit (+ x 2.0) 137.6 2.0 "12V" sx:T 4.8)
      (sxwd:wire (- x 4.5) 146 (- x 4.5) 132.5 3)
      (sx:text-fit (+ a 0.6) 146.6 1.8 "COM" sx:T 4.4)))
  (foreach rail '((136.5 1 0.0) (134.5 5 1.5) (132.5 3 4.5))
    (setq y (car rail) col (cadr rail))
    (sxwd:wire (if before left (+ left (caddr rail))) y right y col)
    (if after
      (progn (sxwd:wire (- right 1.4) (+ y 0.7) right y col)
             (sxwd:wire (- right 1.4) (- y 0.7) right y col))))
  (foreach c cells (apply 'sxwd:drop c)))
(defun sxwd:draw (groups / item q ds d cells key before sx:gHasCh sx:qflow sxwd:feeding)
  (foreach item groups
    (setq ds (cdr item) q (car ds) sx:gHasCh T before nil sxwd:feeding T)
    (if (and (sx:wantG (sx:i q)) (not (member (strcat "G|" (itoa (sx:i q))) sx:keep-keys)))
      (sx:ttry (strcat "G|" (itoa (sx:i q)))
        (function (lambda () (sx:draw-qf q (sx:u q) nil nil))) "WD PS"))
    (while ds
      (setq key (sx:modkey (car ds)) cells nil)
      (while (and ds (= key (sx:modkey (car ds))))
        (setq d (car ds) ds (cdr ds)
              cells (cons (list (sx:u d) (fix (sxwd:channel d)) (sxwd:active d)) cells)))
      (if (sx:wantM key)
        (sx:ttry (strcat "M|" key)
          (function (lambda () (sxwd:segment (reverse cells) (car item) (sxwd:cap q) before ds))) "WD HDL"))
      (setq before T))))

;;; Ручная вставка под существующий автомат. Точка привязки — вход штатного БП.
(defun sxwd:manual (cap id n spare ps / i cells)
  (sx:make-ps nil)
  (sx:red (sx:insv "SX_PSB" 0.0 176.69 1.0 0.0 ps sx:BL))
  (setq i 0)
  (repeat n
    (setq cells (cons (list (* i *sx-step*) (1+ i) (not (member (1+ i) spare))) cells)
          i (1+ i)))
  (sxwd:segment (reverse cells) id cap nil nil))
(defun c:SXLEAK (/ *error* sx:doc sx:ms sx:style sx:P0 sx:R sx:D sx:ang sx:L sx:T sx:KNX sx:BL
                   cap id n spare k p pos watts undo)
  (defun *error* (msg)
    (if undo (vla-endundomark sx:doc))
    (princ msg) (princ))
  (initget "24 48")
  (setq cap (if (= (getkword (sx:ru '(72 68 76 32 91 50 52 47 52 56 93 32 60 50 52 62 32))) "48") 48 24)
        id (getstring T (sx:ru '(10 1054 1073 1086 1079 1085 1072 1095 1077 1085 1080 1077 32 1084 1086 1076 1091 1083 1103 32 60 73 78 46 49 62 32))))
  (if (= id "") (setq id "IN.1"))
  (while (or (not n) (> n cap))
    (initget 6)
    (setq n (cond ((getint (strcat (sx:ru '(10 1055 1086 1082 1072 1079 1072 1090 1100 32 1082 1072 1085 1072 1083 1099 32 1089 32 49 32 1087 1086 32 60)) (itoa cap) "> "))) (cap))))
  (initget 6)
  (while (setq k (getint (sx:ru '(10 1053 1086 1084 1077 1088 32 1088 1077 1079 1077 1088 1074 1085 1086 1075 1086 32 1082 1072 1085 1072 1083 1072 44 32 69 110 116 101 114 32 1076 1083 1103 32 1079 1072 1074 1077 1088 1096 1077 1085 1080 1103 32))))
    (if (<= k n) (setq spare (cons k spare)) (princ (sx:ru '(10 1050 1072 1085 1072 1083 32 1079 1072 32 1087 1088 1077 1076 1077 1083 1072 1084 1080 32 1091 1079 1083 1072 46))))
    (initget 6))
  (setq pos (getstring (sx:ru '(10 1055 1086 1079 1080 1094 1080 1103 32 1041 1055 32 60 80 83 46 49 62 32))))
  (if (= pos "") (setq pos "PS.1"))
  (initget 6)
  (setq watts (cond ((getreal (sx:ru '(10 1052 1086 1097 1085 1086 1089 1090 1100 32 1041 1055 44 32 1042 1090 32 60 54 48 62 32)))) (60)))
  (if (setq p (getpoint (sx:ru '(10 1042 1077 1088 1093 1085 1080 1081 32 1074 1099 1074 1086 1076 32 1041 1055 32 49 50 32 1042 32 1087 1086 1076 32 1072 1074 1090 1086 1084 1072 1090 1086 1084 32))))
    (progn
      (setq sx:doc (vla-get-activedocument (vlax-get-acad-object))
            sx:ms (vla-get-modelspace sx:doc)
            sx:P0 (mapcar '- (trans p 1 0) '(0.0 176.69 0.0))
            sx:R '(1.0 0.0) sx:D '(0.0 1.0) sx:ang 0.0)
      (vla-startundomark sx:doc)
      (setq undo T sx:style (sx:ensure-style))
      (setq sx:L (sx:layer "WD_LINES" 7 nil) sx:T (sx:layer "WD_TEXT" 7 nil)
            sx:KNX (sx:layer "WD_KNX" 1 nil) sx:BL (sx:layer "WD_BLOCKS" 7 nil))
      (sxwd:manual cap id n spare (list pos (strcat (sx:s watts) " W") "12 V DC"))
      (vla-endundomark sx:doc)
      (setq undo nil)))
  (princ))

(defun sx:make-blocks (force / hp)
  (setq hp (/ pi 2.0))
  ;; канал модуля — геометрия канала из вашего блока «24-1»; вставка в низ провода OUT
    (sx:ld-blocks force)
  (sx:defblock "SX_CH"
    (list (bL 0.0 0.0 0.0 3.86) (bC 0.0 4.86 1.0) (bL 1.1 4.3 -1.1 5.42) (bL 0.0 5.86 0.0 8.96)
          (bL 0.0 14.96 3.69 8.57) (bL 0.0 17.84 0.0 14.96) (bC 0.0 18.84 1.0) (bL 1.1 19.4 -1.1 18.28)
          (bL 0.0 19.84 0.0 23.7) (bT 1.82 17.78 2.5 "IN" "L" 0.0) (bT 1.82 3.8 2.5 "OUT" "L" 0.0)
          (bAtt "CH" -0.6 11.02 2.5 "R" 0.0 nil)) force)
  (sx:defblock "SX_HBIN"
    (list (bC 0.0 0.0 1.0) (bL 1.1 -0.56 -1.1 0.56) (bT 1.65 -0.9 2.1 "IN" "L" 0.0)) force)
  (sx:defblock "SX_HBOUT"
    (list (bC 0.0 0.0 1.0) (bL 1.1 -0.56 -1.1 0.56) (bT 1.65 -0.9 2.1 "OUT" "L" 0.0)) force)
  ;; заменители (если вашего блока нет ни в чертеже, ни в библиотеке)
  (sx:defblock "SX_QF"
    (list (bL -0.8 -37.1 0.8 -35.5) (bL -0.8 -35.5 0.8 -37.1) (bL 0.0 -45.0 -3.8 -36.9) (bL 0.0 -45.0 0.0 -54.3)
          (bT -6.2 -27.4 2.5 "QF" "L" 0.0)
          (bAtt "N" -3.2 -27.4 2.5 "L" 0.0 nil) (bAtt "P" -6.6 -30.4 2.5 "L" 0.0 nil)
          (bAtt "A" -7.6 -33.3 2.5 "L" 0.0 nil) (bAtt "MA" -9.4 -36.1 2.5 "L" 0.0 nil)) force)
  ;; выключатель-разъединитель QS в стиле QF1 (нож и подписи как у QF1; у неподвижного контакта
  ;; кружок и черта, как в виде QSD; без расцепителя и УЗО). Вставка — как QF1: низ на -54.31,
  ;; верхний вывод (-36.27) до точки подключения тянет программа.
  (sx:defblock "SX_QS"
    (list (bL 0.0 -54.31 0.0 -42.79) (bL 0.0 -42.79 -3.51 -36.72)
          (bC 0.0 -36.77 0.5) (bL -0.5 -36.27 0.5 -36.27)
          (bT -6.21 -27.4 2.5 "QS" "L" 0.0)
          (bAtt "N" -3.15 -27.4 2.5 "L" 0.0 nil) (bAtt "P" -3.4 -30.43 2.5 "R" 0.0 nil)
          (bAtt "A" -1.7 -33.28 2.5 "R" 0.0 nil)) force)
  (sx:defblock "SX_T" (list (bL 0.0 0.0 0.0 -2.5) (bC 0.0 -5.0 2.5) (bC 0.0 -8.8 2.5) (bL 0.0 -11.3 0.0 -13.8)
                            (bAtt "N" -6.2 -5.5 2.5 "L" 0.0 nil) (bAtt "W" -10.3 -9.1 2.5 "L" 0.0 nil)
                            (bAtt "V" -8.8 -12.9 2.5 "L" 0.0 nil)) force)
  (sx:defblock "SX_PS" (append (list (bL 0.0 0.0 0.0 2.5) (bL 0.0 11.2 0.0 13.7)) (bR -2.2 2.5 2.2 11.2)
                               (list (bT 0.0 6.85 2.0 "=" "M" 0.0) (bAtt "N" -4.8 8.3 2.5 "L" 0.0 nil))) force)
  ;; блок питания (ГОСТ 2.721: преобразователь ~/=), БП KNX, диммер 4-канальный: вставка сверху, высота 12
  (sx:defblock "SX_PSU" (sx:conv-ents nil) force)
  ;; v3.28: блок питания — геометрия вашего блока «БП» (два круга r 2.5, выводы 2.5), вставка сверху, высота 13.75.
  ;; Три строки подписи — атрибуты (POS «PS1», W «150 W», V «24 V»), выравнивание вправо. Линии — ПоБлоку (sx:red).
  (sx:make-ps force)
  (sx:defblock "SX_PSB104" (list (bLc -2.97 0 2.98 0 0) (bLc -2.97 0 -2.97 -13.75 0)
                              (bLc 2.98 0 2.98 -13.75 0) (bLc -2.97 -13.75 2.98 -13.75 0)
                              (bLc 0.0 0.0 0.0 -2.5 0) (bCc 0.0 -5.0 2.5 0) (bCc 0.0 -8.75 2.5 0)
                              (bLc 0.0 -11.25 0.0 -13.75 0)
                              (bAtt "POS" -3.4 -5.48 2.5 "R" 0.0 nil) (bAtt "W" -3.4 -9.14 2.5 "R" 0.0 nil)
                              (bAtt "V" -3.4 -12.91 2.5 "R" 0.0 nil)) force)
  (sx:defblock "SX_PSK" (append (sx:conv-ents nil) (list (bT 5.6 -6.9 2.0 "KNX" nil 0.0))) force)
  (sx:defblock "SX_DIM4" (sx:conv-ents T) force)
  ;; Резерв по геометрии MK-5-1 из ЩБП11 (5F0B1–5F0BB). Старые SX_MKX не меняем.
  (sx:defblock "SX_MK51" (append
    (list (bL 0 -14.22047 0 -10.39639) (bL 0 -10.39639 3.68915 -4.00660)
          (bL 0 -4.39639 0 -0.5) (bC 0 0 0.5) (bC 0 -14.72047 0.5)
          (bL -0.53033 -0.53033 0.53033 0.53033) (bL -0.53033 -15.2508 0.53033 -14.19014)
          (bL 0 0 6.72166 0) (bL 6.72166 0 6.72166 -4.58424)
          (bL 6.72166 -10.13623 6.72166 -14.72047) (bL 6.72166 -14.72047 0 -14.72047))
    (bR 5.80266 -10.13623 7.64066 -4.58424)
    (list (bAtt "N" 8.39071 -7.55379 2.5 "L" 0.0 nil))) force)
  (sx:defblock "SX_KM" (list (bL 0.0 0.0 0.0 -1.5) (bL 0.0 -8.5 0.0 -10.0) (bL 0.0 -8.5 -3.0 -2.0)
                             (bA 0.0 -1.5 0.8 pi (* 2 pi)) (bAtt "N" -9.0 -6.0 2.5 "L" 0.0 nil)) force)
  (sx:defblock "SX_DEV" (append (list (bL 0.0 0.0 0.0 -1.0) (bL 0.0 -9.0 0.0 -10.0)) (bR -3.0 -9.0 3.0 -1.0)
                                (list (bAtt "N" -9.0 -6.0 2.2 "L" 0.0 nil))) force)
  (sx:defblock "SX_XT" (list (bCc 0.0 -1.0 1.0 30) (bCc 0.0 -3.0 1.0 5) (bCc 0.0 -5.0 1.0 3)
                             (bAtt "N" 1.7 0.1 2.5 "L" 0.0 nil)) force)
  ;; двухуровневая клемма без земли (2 проводника на одну клемму) и отдельный кружок PE
  (sx:defblock "SX_XT2" (list (bCc 0.0 -1.0 1.0 30) (bCc 0.0 -3.0 1.0 5)
                              (bAtt "N" 1.7 0.1 2.5 "L" 0.0 nil)) force)
  ;; клемма цепи управления узла КМ: один оранжевый кружок
  (sx:defblock "SX_XTC" (list (bCc 0.0 -1.0 1.0 30) (bAtt "N" 1.7 0.1 2.0 "L" 0.0 nil)) force)
  (sx:defblock "SX_XTPE" (list (bCc 0.0 0.0 1.0 3) (bLc 1.003 0.753 -0.753 -1.003 3) (bLc 0.753 1.003 -1.003 -0.753 3)) force)
  ;; кабельный вывод (если блока «Вывод» нет): линия вниз со стрелкой, вставка в верхней точке
  (sx:defblock "SX_U_OUT" (list (bLc 0.0 0.0 0.0 -9.0 0) (bLc 0.0 -9.0 -1.2 -6.6 0) (bLc 0.0 -9.0 1.2 -6.6 0)) T)
  (sx:defblock "SX_U_HEAT" (append (list (bL 0.0 6.5 0.0 2.5)) (bR -3.0 -2.5 3.0 2.5)
                                   (list (bL -2.0 0.0 -1.0 1.2) (bL -1.0 1.2 0.0 -1.2) (bL 0.0 -1.2 1.0 1.2) (bL 1.0 1.2 2.0 0.0))) force)
  (sx:defblock "SX_U_BOX" (append (list (bL 0.0 6.5 0.0 2.5)) (bR -3.0 -2.5 3.0 2.5)
                                  (list (bAtt "CODE" 0.0 0.0 1.6 "M" 0.0 nil))) force)
  (sx:defblock "SX_U_LAMP" (list (bC 0.0 0.0 4.3) (bL -2.9 -2.9 2.9 2.9) (bL -2.9 2.9 2.9 -2.9)) force)
  (sx:defblock "SX_U_SOCKET" (list (bL 0.0 0.0 0.0 -3.8) (bA 0.0 -6.77 3.0 0.0 pi) (bL -3.0 -6.77 3.0 -6.77)) force)
  (sx:defblock "SX_U_M" (list (bC 0.0 0.0 1.2) (bT 0.0 0.0 1.2 "M" "M" 0.0)) force)
  ;; v3.24: значки потребителей (центр в 0,0; верх — v-верх в sx:ugo). Цвет — ПоБлоку (тёмно-красный, sx:red)
  ;; кондиционер (внутренний блок): прямоугольник 8x6 и снежинка
  (sx:defblock "SX_UGO_AC" (append (bR -4.0 -3.0 4.0 3.0)
                                   (list (bL 0.0 -2.2 0.0 2.2) (bL -1.9 -1.1 1.9 1.1) (bL -1.9 1.1 1.9 -1.1))) T)
  ;; наружный блок / ККБ: прямоугольник 8x6, вентилятор (круг и лопасти)
  (sx:defblock "SX_UGO_ACO" (append (bR -4.0 -3.0 4.0 3.0)
                                    (list (bC 0.0 0.0 2.3) (bL -1.6 -1.6 1.6 1.6) (bL -1.6 1.6 1.6 -1.6))) T)
  ;; вентилятор: круг и две лопасти («бабочка»)
  (sx:defblock "SX_UGO_FAN" (list (bC 0.0 0.0 3.1) (bL 0.0 0.0 -2.2 1.5) (bL -2.2 1.5 -2.2 -1.5) (bL -2.2 -1.5 0.0 0.0)
                                  (bL 0.0 0.0 2.2 1.5) (bL 2.2 1.5 2.2 -1.5) (bL 2.2 -1.5 0.0 0.0)) T)
  ;; насос: круг и две хорды к выходу справа
  (sx:defblock "SX_UGO_PUMP" (list (bC 0.0 0.0 3.1) (bL -1.9 2.45 3.1 0.0) (bL -1.9 -2.45 3.1 0.0)) T)
  ;; щит (ГОСТ 21.210): прямоугольник 8x5, диагональ, нижний треугольник залит
  (sx:defblock "SX_UGO_PANEL" (append (bR -4.0 -2.5 4.0 2.5)
                                      (list (bL -4.0 -2.5 4.0 2.5)
                                            (list '(0 . "SOLID") '(8 . "0") '(10 -4.0 -2.5 0.0) '(11 4.0 -2.5 0.0)
                                                  '(12 4.0 2.5 0.0) '(13 4.0 2.5 0.0)))) T)
  ;; нагреватель: прямоугольник 6x5 и зигзаг
  (sx:defblock "SX_UGO_HEAT" (append (bR -3.0 -2.5 3.0 2.5)
                                     (list (bL -2.0 0.0 -1.0 1.2) (bL -1.0 1.2 0.0 -1.2) (bL 0.0 -1.2 1.0 1.2)
                                           (bL 1.0 1.2 2.0 0.0))) T)
  ;; две доп. клеммы фаз (оранжевые, как в блоке XT) над XT — для трёхфазных линий
  (sx:defblock "SX_XT3"
    (apply 'append
      (mapcar '(lambda (dy)
                 (list (list '(0 . "CIRCLE") '(8 . "0") (list 10 0.0 (- dy 1.0) 0.0) '(40 . 1.0) '(62 . 32) '(420 . 13461800))
                       (list '(0 . "LINE") '(8 . "0") (list 10 1.0033 (- dy 0.2467) 0.0) (list 11 -0.7533 (- dy 2.0033) 0.0) '(62 . 32) '(420 . 13461800))
                       (list '(0 . "LINE") '(8 . "0") (list 10 0.7533 (+ dy 0.0033) 0.0) (list 11 -1.0033 (- dy 1.7533) 0.0) '(62 . 32) '(420 . 13461800))))
              '(2.0 4.0))) force)
  ;; столбец нижней таблицы (ширина 20): вставка в центре низа столбца
  (sx:defblock "SX_TCOL"
    (append
      ;; ячейки таблицы до строки «номер линии» (62); строка УГО (62..75) без рамки —
      ;; символ УГО стоит над таблицей; марка кабеля — просто текстом, без ячейки
      (list (bL 10.0 0.0 10.0 62.0))
      (mapcar '(lambda (y) (bL -10.0 y 10.0 y)) '(0.0 30.0 38.0 46.0 54.0 62.0))
      (list (bAtt "NAME1" -3.6 15.0 2.5 "M" hp nil) (bAtt "NAME2" 0.0 15.0 2.5 "M" hp nil)
            (bAtt "NAME3" 3.6 15.0 2.5 "M" hp nil)
            (bAtt "CUR" 0.0 34.0 2.5 "M" 0.0 nil) (bAtt "POW" 0.0 42.0 2.5 "M" 0.0 nil)
            (bAtt "PH" 0.0 50.0 2.5 "M" 0.0 nil) (bAtt "LINE" 0.0 58.0 2.5 "M" 0.0 nil)
            (bAtt "CAB1" -2.6 90.0 2.5 "M" hp nil) (bAtt "CAB2" 2.6 90.0 2.5 "M" hp nil))) force)
  (princ))

;;; ЩР01, 02.2, 15.12.2026. Корпуса и клеммы по СИАЙ (5ECDB), БП111
;;; (5ECFC), MS48.1-1 (7FC69), далишка (5F041), Линейник (FA84B).
;;; Начало блока — середина нижней грани. Верхний ряд на y=17.05.
(defun sxk:types () '("DC" "Power" "Logic" "Input" "Dali" "Coupler"))
(defun sxk:name (kind) (strcat "SX_KNX_" (strcase kind)))
(defun sxk:att (tag x y h value color / a)
  (setq a (bAtt tag x y h "M" 0.0 color))
  (subst (cons 1 value) (assoc 1 a) a))
(defun sxk:port (x upper tag caption bus / y edge end sign)
  (setq sign (if upper 1.0 -1.0) y (if upper 12.19 -1.79)
        edge (if upper 10.0 0.0) end (if upper 17.05 -6.65))
  (list (bL x edge x (- y sign)) (bC x y 1.0)
        (bL (- x 1.10) (- y 0.56) (+ x 1.10) (+ y 0.56))
        (if bus (bLc x (+ y sign) x end 1) (bL x (+ y sign) x end))
        (sxk:att tag (+ x 5.3) y 2.0 caption nil)))
(defun sxk:body (width / half)
  (setq half (/ width 2.0))
  (append (bR (- half) 0.0 half 10.0)
          (list (sxk:att "POS" 0 7.0 2.5 "" 1)
                (sxk:att "MODEL" 0 3.0 2.5 "" 1))))
(defun sxk:geometry (kind)
  (cond
    ((= kind "DC")
     (list (bCc 0 7.5 2.5 1) (bCc 0 3.75 2.5 1) (bLc 0 1.25 0 0 1)
           (sxk:att "POS" -9.0 8.0 2.5 "" nil) (sxk:att "RATING" -9.0 4.0 2.5 "" nil)
           (sxk:att "MODEL" -3.0 -7.5 2.5 "" nil)))
    ((= kind "Power")
     (append (sxk:body 32.0) (sxk:port -12.0 T "POWER" "L/N" nil)
             (sxk:port 4.0 T "BUS" "KNX" T)
             (list (sxk:att "LINE" -7.5 -3.2 2.5 "" nil)
                   (sxk:att "RATING" 7.5 -3.2 2.5 "" nil))))
    ((= kind "Logic")
     (append (sxk:body 28.62) (sxk:port -11.0 T "POWER" "" nil)
             (sxk:port 2.81 T "BUS" "KNX" T) (sxk:port -5.0 nil "NETWORK" "LAN" nil)))
    ((= kind "Input")
     (append (sxk:body 20.0) (sxk:port -5.0 T "BUS" "KNX" T)))
    ((= kind "Dali")
     (append (sxk:body 24.0) (sxk:port -9.0 T "POWER" "L/N" nil)
             (sxk:port 2.0 T "BUS" "KNX" T)
             (sxk:port -9.0 nil "DA_PLUS" "DA+" nil)
             (sxk:port 2.0 nil "DA_MINUS" "DA-" nil)))
    ((= kind "Coupler")
     (append (bR -4.25 0 4.25 16.0)
       (list (bLc 0 16.0 0 17.05 1) (bLc 0 0 0 -6.65 1)
             (bL -4.25 4 4.25 4) (bL -4.25 12 4.25 12)
             (bL -3.6 9 -0.5 9) (bL -0.5 9 -2.05 7) (bL -2.05 7 -3.6 9)
             (bL 0.5 7 3.6 7) (bL 3.6 7 2.05 9) (bL 2.05 9 0.5 7)
             (sxk:att "POS" 0 19.7 2.5 "" 1) (sxk:att "MODEL" 9.0 -7.3 2.5 "" nil)
             (sxk:att "MAIN" 0 14 2.0 "HL" nil) (sxk:att "SUB" 0 2 2.0 "UL" nil))))))
(defun sxk:define (kind)
  (if (member kind (sxk:types)) (sx:defblock (sxk:name kind) (sxk:geometry kind) nil)))
(defun sxk:width (kind tag)
  (cond ((= kind "DC") (if (= tag "MODEL") 21.0 10.5))
        ((= kind "Coupler") (if (member tag '("MAIN" "SUB")) 7.0 13.0))
        ((member tag '("POS" "MODEL")) (cond ((= kind "Power") 30.0) ((= kind "Logic") 26.0) ((= kind "Dali") 22.0) (t 18.0)))
        ((member tag '("LINE" "RATING")) 14.0) (t 7.4)))
(defun sxk:fit (txt h width / box)
  (setq box (textbox (list '(0 . "TEXT") (cons 1 txt) (cons 7 sx:style) (cons 40 h))))
  (if box (min 1.0 (/ width (max 0.1 (- (caadr box) (caar box))))) 1.0))
;;; Обычная вставка AutoCAD с редактируемыми атрибутами. Схема SX
;;; не владеет ручной вставкой и не удаляет её при повторном построении.
(defun sxk:insert (kind pt values lay / name a ed tag txt h p)
  (sxk:define kind)
  (setq name (sxk:name kind))
  (if (and (setq a (tblobjname "BLOCK" name))
           (entmake (list '(0 . "INSERT") (cons 8 lay) (cons 2 name) '(66 . 1) (cons 10 pt))))
    (progn
      (while (and (setq a (entnext a)) (/= "ENDBLK" (cdr (assoc 0 (setq ed (entget a))))))
        (if (= "ATTDEF" (cdr (assoc 0 ed)))
          (progn
            (setq tag (cdr (assoc 2 ed)) txt (cond ((cdr (assoc tag values))) (t (cdr (assoc 1 ed))))
                  h (cdr (assoc 40 ed)) p (mapcar '+ pt (cdr (assoc 11 ed))))
            (entmake (append
              (list '(0 . "ATTRIB") (cons 8 lay) (cons 1 txt) (cons 2 tag)
                    (cons 10 p) (cons 11 p) (cons 40 h) (assoc 7 ed)
                    (cons 41 (sxk:fit txt h (sxk:width kind tag))) '(70 . 0) '(72 . 4) '(74 . 0))
              (if (assoc 62 ed) (list (assoc 62 ed))))))))
      (entmake '((0 . "SEQEND")))
      (entlast))))
(defun c:SXKNX (/ sx:style kind pt vals a tag val)
  (setq sx:style (if (tblsearch "STYLE" *sx-style*) *sx-style* (getvar "TEXTSTYLE")))
  (initget "DC Power Logic Input Dali Coupler")
  (if (and (setq kind (getkword (strcat "\n" (sx:ru '(75 78 88 46 32 1041 1055 32 68 67 32 47 32 1041 1055 32 75 78 88 32 47 32 1082 1086 1085 1090 1088 1086 1083 1083 1077 1088 32 47 32 1074 1093 1086 1076 1099 32 47 32 1096 1083 1102 1079 32 68 65 76 73 32 47 32 1089 1086 1077 1076 1080 1085 1080 1090 1077 1083 1100)) " [DC/Power/Logic/Input/Dali/Coupler] ")))
           (setq pt (getpoint (strcat "\n" (sx:ru '(1057 1077 1088 1077 1076 1080 1085 1072 32 1085 1080 1078 1085 1077 1081 32 1075 1088 1072 1085 1080 32 1082 1086 1088 1087 1091 1089 1072)) " "))))
    (progn
      (foreach a (sxk:geometry kind)
        (if (= (cdr (assoc 0 a)) "ATTDEF")
          (progn
            (setq tag (cdr (assoc 2 a)))
            (if (member tag '("POS" "MODEL" "LINE" "RATING" "POWER" "MAIN" "SUB"))
              (progn
                (setq val (getstring T (strcat "\n" tag " <" (cdr (assoc 1 a)) "> ")))
                (if (/= val "") (setq vals (cons (cons tag val) vals))))))))
      (sxk:insert kind (trans pt 1 0) vals (getvar "CLAYER"))))
  (princ))

;;; SX_KNX A:H. Каждая группа содержит один Feed и устройства в порядке на листе.
;;; Тип, позиция, модель, источник, линия, параметр. Изделия не добавляем в СО.
(defun sxk:span (kind)
  (cdr (assoc kind '(("DC" . 24.0) ("Logic" . 34.0) ("Power" . 38.0)
                     ("Input" . 24.0) ("Dali" . 28.0) ("Coupler" . 20.0)))))
(defun sxk:slots (devices / width row)
  (setq width 8.0)
  (foreach row devices (setq width (+ width (sxk:span (car row)))))
  (1+ (fix (/ (- width 0.001) *sx-step*))))
(defun sxk:parse (rows / groups row pos kind data found keys result item devs feed line supplies
                       tag src param prev key primary secondary)
  (foreach row rows
    (setq pos (sx:n (cadr row)) data (mapcar 'sx:clean (cddr row))
          kind (vl-some '(lambda (a) (if (= (strcase a) (strcase (car data))) a))
                        (cons "Feed" (sxk:types)))
          tag (cadr data) key (strcat "SX_KNX/" (sx:s pos) "/" tag))
    (cond
      ((or (< pos 1) (> pos 1000000) (/= pos (fix pos)) (not kind)
           (= tag "") (= (nth 2 data) "") (member (strcase tag) keys))
       (sxpr:problem key (sx:ru '(1055 1088 1086 1074 1077 1088 1100 1090 1077 32 1084 1077 1089 1090 1086 44 32 1090 1080 1087 44 32 1084 1086 1076 1077 1083 1100 32 1080 32 1091 1085 1080 1082 1072 1083 1100 1085 1086 1089 1090 1100 32 1087 1086 1079 1080 1094 1080 1080 46))))
      (t
       (setq keys (cons (strcase tag) keys) pos (fix pos) found (assoc pos groups)
             groups (cons (cons pos (cons (cons kind (cdr data)) (cdr found))) (vl-remove found groups))))))
  (foreach item groups
    (setq data (reverse (cdr item)) feed (car data) devs (cdr data)
          key (strcat "SX_KNX/" (itoa (car item))) primary nil secondary nil supplies nil line nil)
    (if (or (/= (car feed) "Feed") (not devs) (vl-some '(lambda (r) (= (car r) "Feed")) devs)
            (not (wcmatch (strcase (cadr feed)) "QF#*")) (not (member (cadr (sx:qf-vals (cadr feed) (nth 2 feed))) '("1P" "2P" "3P" "4P"))))
      (sxpr:problem key (sx:ru '(1053 1072 1095 1085 1080 1090 1077 32 1091 1079 1077 1083 32 1089 32 1086 1076 1085 1086 1075 1086 32 70 101 101 100 32 1080 32 1091 1082 1072 1078 1080 1090 1077 32 1072 1074 1090 1086 1084 1072 1090 32 81 70 46)))
      (progn
        (setq prev nil)
        (foreach row devs
          (setq kind (car row) tag (cadr row) src (nth 3 row) line (nth 4 row) param (nth 5 row)
                key (strcat "SX_KNX/" (itoa (car item)) "/" tag))
          (if (not (cond
            ((member kind '("DC" "Power" "Dali")) (= src (cadr feed)))
            ((= kind "Logic") (and prev (= (car prev) "DC") (= src (cadr prev))
                (/= param "") (= param (nth 5 prev))))
            (t (= src ""))))
            (sxpr:problem key (sx:ru '(1055 1088 1086 1074 1077 1088 1100 1090 1077 32 1080 1089 1090 1086 1095 1085 1080 1082 46 32 1055 1077 1088 1077 1076 32 76 111 103 105 99 32 1085 1091 1078 1077 1085 32 1077 1075 1086 32 1041 1055 32 68 67 32 1089 32 1090 1077 1084 32 1078 1077 32 1085 1072 1087 1088 1103 1078 1077 1085 1080 1077 1084 46))))
          (if (= kind "DC")
            (if (or (/= line "") (= param "")) (sxpr:problem key (sx:ru '(1059 1082 1072 1078 1080 1090 1077 32 1085 1072 1087 1088 1103 1078 1077 1085 1080 1077 32 68 67 32 1074 32 72 32 1080 32 1086 1089 1090 1072 1074 1100 1090 1077 32 71 32 1087 1091 1089 1090 1086 1081 46))))
            (progn
              (if (not primary) (setq primary line))
              (if (or (= line "") (/= line (if secondary secondary primary)))
                (sxpr:problem key (sx:ru '(1055 1088 1086 1074 1077 1088 1100 1090 1077 32 1083 1080 1085 1080 1102 32 75 78 88 32 1080 32 1087 1086 1088 1103 1076 1086 1082 32 1091 1089 1090 1088 1086 1081 1089 1090 1074 32 1086 1090 1085 1086 1089 1080 1090 1077 1083 1100 1085 1086 32 67 111 117 112 108 101 114 46))))
              (if (= kind "Power")
                (progn
                  (if (member line supplies) (sxpr:problem key (sx:ru '(1053 1072 32 1086 1076 1085 1086 1081 32 1083 1080 1085 1080 1080 32 1091 1082 1072 1079 1072 1085 1099 32 1076 1074 1072 32 1041 1055 32 75 78 88 46))))
                  (setq supplies (cons line supplies))))
              (if (= kind "Coupler")
                (progn
                  (if (or secondary (= param "") (= param primary)) (sxpr:problem key (sx:ru '(1053 1091 1078 1085 1099 32 1088 1072 1079 1085 1099 1077 32 1083 1080 1085 1080 1080 32 1074 32 71 32 1080 32 72 32 1080 32 1086 1076 1080 1085 32 1089 1086 1077 1076 1080 1085 1080 1090 1077 1083 1100 32 1085 1072 32 1075 1088 1091 1087 1087 1091 46))))
                  (setq secondary param)))))
          (setq prev row))
        (if (or (not primary) (not (member primary supplies))
                (and secondary (not (member secondary supplies))))
          (sxpr:problem key (sx:ru '(1044 1083 1103 32 1082 1072 1078 1076 1086 1081 32 1083 1080 1085 1080 1080 32 1085 1091 1078 1077 1085 32 1089 1074 1086 1081 32 1041 1055 32 75 78 88 46))))
        (setq result (cons (list (car item) "KNX" data (sxk:slots devs)) result)))))
  (reverse result))
(defun sxk:dc (x y row)
  (sxk:insert "DC" (sx:pt x y)
    (list (cons "POS" (cadr row)) (cons "MODEL" (nth 2 row)) (cons "RATING" (nth 5 row))) sx:BL))
(defun sxk:bus (xs y label / a b x)
  (setq a (apply 'min xs) b (apply 'max xs))
  (if (> b a) (sx:line a y b y sx:KNX))
  (foreach x xs (sx:dot x y sx:KNX))
  (if (> (- b a) 14.0)
    (sx:text-fit (+ a 1.0) (+ y 0.8) 2.2 label sx:KNX (min 15.0 (- b a 2.0)))))
(defun sxk:out (x y)
  (sx:line (- x 1.0) (+ y 1.5) x y sx:L)
  (sx:line (+ x 1.0) (+ y 1.5) x y sx:L))
(defun sxk:draw (axis data / feed rows cursor y ky ly x kind width row a b pos params label
                        tap taps first second coupling main sub lastdc right hx start end)
  (setq feed (car data) rows (cdr data) cursor (+ (- axis (/ *sx-step* 2.0)) 4.0)
        y 140.0 ky (+ y 17.05) ly 166.0)
  (foreach row rows
    (setq kind (car row) width (sxk:span kind) x (+ cursor (/ width 2.0))
          cursor (+ cursor width) pos (cadr row) label (nth 4 row)
          params (list (cons "POS" pos) (cons "MODEL" (nth 2 row)))
          tap nil hx nil)
    (cond
      ((= kind "DC")
       (setq x (+ x 4.0) tap x lastdc x)
       (sxk:dc x y row)
       (sx:line x ky x (+ y 10.0) sx:L)
       (sx:line x y x (- y 4.0) sx:L)
       (sxk:out x (- y 4.0)))
      ((= kind "Logic")
       (setq hx (+ x 2.81) a (- x 11.0) b (+ lastdc 5.0)
             params (cons (cons "POWER" (nth 5 row)) params))
       (sx:dot lastdc (- y 1.5) sx:L)
       (sx:line lastdc (- y 1.5) b (- y 1.5) sx:L)
       (sx:line b (- y 1.5) b ky sx:L)
       (sx:line b ky a ky sx:L))
      ((= kind "Power")
       (setq tap (- x 12.0) hx (+ x 4.0)
             params (append params (list (cons "LINE" label) (cons "RATING" (nth 5 row))))))
      ((= kind "Dali") (setq tap (- x 9.0) hx (+ x 2.0)))
      ((= kind "Input") (setq hx (- x 5.0)))
      ((= kind "Coupler") (setq hx x)))
    (if tap
      (progn
        (setq taps (cons tap taps))
        (sx:line tap ly tap ky sx:L)
        (sx:dot tap ly sx:L)))
    (if hx
      (progn
        (sxk:insert kind (sx:pt x y) params sx:BL)
        (cond ((= kind "Logic") (sxk:out (- x 5.0) (- y 6.65)))
              ((= kind "Dali") (sxk:out (- x 9.0) (- y 6.65)) (sxk:out (+ x 2.0) (- y 6.65))))
        (if coupling (setq second (cons hx second)) (setq first (cons hx first) main label))
        (if (= kind "Coupler") (setq coupling x sub (nth 5 row))))))
  (setq start (apply 'min taps) end (apply 'max taps) a (nth (fix (/ (length taps) 2)) taps))
  (sxpr:breaker a sx:vBusL ly (cadr feed) (nth 2 feed))
  (if (< start end) (sx:line start ly end ly sx:L))
  (sxk:bus first ky main)
  (if coupling
    (progn
      (sx:arr (- coupling 7.0) ky 1 sx:KNX)
      (setq right (+ cursor 1.0) b (- y 12.5))
      (sx:line coupling (- y 6.65) coupling b sx:KNX)
      (sx:line coupling b right b sx:KNX)
      (sx:line right b right ky sx:KNX)
      (sx:line (apply 'max second) ky right ky sx:KNX)
      (sxk:bus second ky sub)
      (sx:text-fit (+ coupling 2.0) (+ b 0.8) 2.2 sub sx:KNX (- right coupling 4.0)))))

(defun c:SXBLOCKS (/ kind)
  (setq sx:doc (vla-get-activedocument (vlax-get-acad-object)))
  (setq sx:style (if (tblsearch "STYLE" *sx-style*) *sx-style* (getvar "TEXTSTYLE")))
  (sx:make-blocks T)
  (foreach kind (sxk:types) (sxk:define kind))
  (princ (strcat "\n" (sx:ru '(1057 1083 1091 1078 1077 1073 1085 1099 1077 32 1073 1083 1086 1082 1080 32 83 88 95 42 32 1087 1077 1088 1077 1089 1086 1079 1076 1072 1085 1099 46))))
  (princ))

;;; ---------------------------------------------------------------- библиотека блоков
;;; библиотека блоков: DWG открывается один раз (проверка + импорт) и закрывается в sx:lib-close.
;;; Если библиотека открыта в этом же AutoCAD — берём открытый документ
;;; (ObjectDBX не может открыть файл, который открыт в редакторе).
(setq sx:libsrc nil sx:libdbx nil)
(defun sx:lib-close ()
  (if sx:libdbx (vl-catch-all-apply 'vlax-release-object (list sx:libdbx)))
  (setq sx:libsrc nil sx:libdbx nil))

(defun sx:lib-open (path / full dbx r d)
  (if (null sx:libsrc)
    (if (setq full (findfile path))
      (progn
        (vlax-for d (vla-get-documents (vlax-get-acad-object))
          (if (and (null sx:libsrc) (= (strcase (vla-get-fullname d)) (strcase full)) (not (equal d sx:doc)))
            (setq sx:libsrc d)))
        (if sx:libsrc
          (sx:log "lib: taken from the open document")
          (progn
            (setq dbx (vl-catch-all-apply 'vla-getinterfaceobject
                        (list (vlax-get-acad-object) (strcat "ObjectDBX.AxDbDocument." (substr (getvar "ACADVER") 1 2)))))
            (cond
              ((or (null dbx) (vl-catch-all-error-p dbx))
               (sx:log (strcat "lib: ObjectDBX not available " (if dbx (vl-catch-all-error-message dbx) ""))))
              ((vl-catch-all-error-p (setq r (vl-catch-all-apply 'vla-open (list dbx full))))
               (sx:log (strcat "lib: cannot open " full ": " (vl-catch-all-error-message r)))
               (vl-catch-all-apply 'vlax-release-object (list dbx)))
              (t (setq sx:libdbx dbx sx:libsrc dbx))))))))
  sx:libsrc)

;;; какие из names есть в библиотеке (без копирования)
;;; запасная библиотека: 02_Однолинейка.dwg в папке выбранной (если выбрана другая)
(defun sx:lib-fallback (path / f)
  (if (and path (/= path "") (findfile path)
           (setq f (findfile (strcat (vl-filename-directory (findfile path)) "\\" (sx:ru '(48 50 95 1054 1076 1085 1086 1083 1080 1085 1077 1081 1082 1072 46 100 119 103)))))
           (/= (strcase f) (strcase (findfile path))))
    f))

;;; v3.27: библиотека по умолчанию — SX_База_блоков.dwg (чего в ней нет — из 02_Однолинейка.dwg рядом,
;;; sx:lib-fallback). Берётся, если путь не задан или файла нет (переехал, путь с другого ПК).
;;; Папка: ..\Блоки рядом с SX_Schema.lsp или папка проекта на рабочем столе.
;;; Без библиотеки нет «Розетка1» и др., и все УГО — кабельные выводы
(defun sx:lib-fix ( / f dirs)
  (if (not (and sx:lib (/= sx:lib "") (findfile sx:lib)))
    (progn
      (if (setq f (findfile "SX_Schema.lsp"))
        (setq dirs (list (strcat (vl-filename-directory f) "\\..\\" (sx:ru '(1041 1083 1086 1082 1080))))))
      (if (getenv "USERPROFILE")   ; \Desktop\02_Справочники_CAD_Revit\odnolineyka\2_AutoCAD\Блоки
        (setq dirs (append dirs (list (strcat (getenv "USERPROFILE")
          (sx:ru '(92 68 101 115 107 116 111 112 92 48 50 95 1057 1087 1088 1072 1074 1086 1095 1085 1080 1082 1080 95 67 65 68 95 82 101 118 105 116 92 111 100 110 111 108 105 110 101 121 107 97 92 50 95 65 117 116 111 67 65 68 92 1041 1083 1086 1082 1080)))))))
      (setq f nil)
      (foreach n (list (sx:ru '(83 88 95 1041 1072 1079 1072 95 1073 1083 1086 1082 1086 1074 46 100 119 103))        ; SX_База_блоков.dwg
                       (sx:ru '(48 50 95 1054 1076 1085 1086 1083 1080 1085 1077 1081 1082 1072 46 100 119 103)))  ; 02_Однолинейка.dwg
        (foreach dr dirs
          (if (and (null f) (findfile (strcat dr "\\" n))) (setq f (findfile (strcat dr "\\" n))))))
      (if f
        (progn (sx:log (strcat "lib: " (sx:str sx:lib) " not found, using " f))
               (setq sx:lib f)))))
  sx:lib)

;;; какие из names есть в библиотеке или в запасной
(defun sx:lib-found (path names / res rest fb)
  (setq res (sx:lib-found1 path names)
        rest (vl-remove-if '(lambda (n) (member n res)) names))
  (if (and rest (setq fb (sx:lib-fallback path)))
    (progn (sx:lib-close) (setq res (append res (sx:lib-found1 fb rest))) (sx:lib-close)))
  res)

(defun sx:lib-found1 (path names / src blks b res)
  (if (and names path (/= path "") (findfile path) (setq src (sx:lib-open path)))
    (progn
      (setq blks (vla-get-blocks src))
      (foreach n names
        (setq b (vl-catch-all-apply 'vla-item (list blks n)))
        (if (not (vl-catch-all-error-p b))
          (progn (setq res (cons n res)) (vl-catch-all-apply 'vlax-release-object (list b)))))))
  (reverse res))

;;; скопировать недостающие блоки из DWG-библиотеки
(defun sx:import-blocks (path names / src objs b sa r blks fb)
  (setq names (vl-remove-if '(lambda (n) (tblsearch "BLOCK" n)) names))
  (cond
    ((null names) nil)
    ((and path (findfile path))
     (if (setq src (sx:lib-open path))
       (progn
         (setq objs '() blks (vla-get-blocks src))
         (foreach n names
           (setq b (vl-catch-all-apply 'vla-item (list blks n)))
           (if (not (vl-catch-all-error-p b)) (setq objs (cons b objs))))
         (sx:log (strcat "lib: found " (itoa (length objs)) " of " (itoa (length names))))
         (if objs
           (progn
             (setq sa (vlax-make-safearray vlax-vbobject (cons 0 (1- (length objs)))))
             (vlax-safearray-fill sa objs)
             (setq r (vl-catch-all-apply 'vla-copyobjects (list src sa (vla-get-blocks sx:doc))))
             (if (vl-catch-all-error-p r) (sx:log (strcat "lib: copy error " (vl-catch-all-error-message r))))
             (foreach b objs (vl-catch-all-apply 'vlax-release-object (list b))))))))
    (t (sx:log (strcat "lib: file not found: " (sx:str path)))))
  (sx:lib-close)
  ;; чего нет в выбранной библиотеке — из запасной (02_Однолинейка.dwg рядом)
  (setq names (vl-remove-if '(lambda (n) (tblsearch "BLOCK" n)) names))
  (if (and names (setq fb (sx:lib-fallback path)))
    (progn (sx:log (strcat "lib: fallback " fb)) (sx:import-blocks fb names))))

;;; наличие блока в чертеже с кэшем (кэш сбрасывается в sx:main и после импорта)
(defun sx:blk-p (n / hit)
  (setq hit (assoc n sx:blkcache))
  (if (null hit)
    (setq hit (cons n (if (tblsearch "BLOCK" n) T nil)) sx:blkcache (cons hit sx:blkcache)))
  (cdr hit))

(defun sx:blk (name fallback) (if (sx:blk-p name) name fallback))


;;; ---------------------------------------------------------------- Excel
(setq sx:xl nil sx:xl-created nil sx:wb nil sx:wb-opened nil
      sx:sheets nil sx:si 0 sx:panels nil sx:pi 0 sx:path "" sx:open-err nil)

;;; «Не удалось открыть файл Excel.» + причина от Excel
(defun sx:open-msg ()
  (strcat (sx:ru '(1053 1077 32 1091 1076 1072 1083 1086 1089 1100 32 1086 1090 1082 1088 1099 1090 1100 32 1092 1072 1081 1083 32 69 120 99 101 108 46))
          (if sx:open-err (strcat " " sx:open-err) "")))

;;; Excel ещё отвечает (после закрытия процесса ссылка даёт «Сервер RPC недоступен»)
(defun sx:xl-alive (xl)
  (and xl (= (type xl) 'VLA-OBJECT)
       (not (vl-catch-all-error-p (vl-catch-all-apply 'vlax-get-property (list xl 'Version))))))
(defun sx:xl-visible (xl / v)
  (setq v (vl-catch-all-apply 'vlax-get-property (list xl 'Visible)))
  (and (not (vl-catch-all-error-p v)) (= (sx:v v) :vlax-true)))

;;; v3.24: мёртвая ссылка сбрасывается; скрытый Excel (/automation скриптов update_book, patch_*) не берём —
;;; он закрывается в любой момент. Тогда — свой экземпляр.
(defun sx:xl-app ( / xl)
  (if (and sx:xl (not (sx:xl-alive sx:xl)))
    (progn (sx:log "Excel: old reference is dead (RPC) - reconnect")
           (setq sx:xl nil sx:xl-created nil sx:wb nil sx:wb-opened nil sx:sheets nil)))
  (if (null sx:xl)
    (progn
      (if (not sx:batch) (setq xl (vl-catch-all-apply 'vlax-get-object (list "Excel.Application"))))
      (if (and xl (not (vl-catch-all-error-p xl)) (not (sx:xl-visible xl)))
        (progn (sx:log "Excel: running instance is hidden (script) - skip")
               (sx:rel xl) (setq xl nil)))
      (if (or (null xl) (vl-catch-all-error-p xl))
        (setq xl (vlax-create-object "Excel.Application") sx:xl-created T))
      (setq sx:xl xl)
      (if (and sx:batch sx:xl-created)
        (progn
          (vlax-put-property xl 'DisplayAlerts :vlax-false)
          (vlax-put-property xl 'AutomationSecurity 3)))))
  sx:xl)

;;; освободить COM-объект (не бросает ошибку)
(defun sx:rel (o)
  (if (and o (= (type o) 'VLA-OBJECT)) (vl-catch-all-apply 'vlax-release-object (list o)))
  nil)

(defun sx:cell (sh addr / rg r)
  (setq rg (vl-catch-all-apply 'vlax-get-property (list sh 'Range addr)))
  (if (vl-catch-all-error-p rg) (error (vl-catch-all-error-message rg)))
  (setq r (vl-catch-all-apply 'vlax-get-property (list rg 'Value2)))
  (sx:rel rg)
  (if (vl-catch-all-error-p r) (error (vl-catch-all-error-message r)))
  (sx:v r))

;;; освободить листы и книгу, взятые в sx:open-wb (книги, открытые нами, закрываются в sx:xl-release)
(defun sx:free-book ()
  (foreach p sx:sheets (sx:rel (cdr p)))
  (if (and sx:wb (not (member sx:wb sx:wb-opened))) (sx:rel sx:wb))
  (setq sx:sheets nil sx:wb nil))

;;; имя файла без папки: Excel не держит две книги с одним именем из разных папок
(defun sx:fname (p) (strcase (strcat (vl-filename-base p) (vl-filename-extension p))))

(defun sx:wb-try-open (wbs path / wb)
  (setq wb (vl-catch-all-apply 'vlax-invoke-method (list wbs 'Open path :vlax-false :vlax-true)))
  (if (vl-catch-all-error-p wb)
    (progn (setq sx:open-err (vl-catch-all-error-message wb))
           (sx:log (strcat "Excel: Open failed: " sx:open-err))
           nil)
    wb))

(defun sx:open-wb (path / xl wbs wb full w sh shs)
  (setq xl (sx:xl-app) wb nil sx:open-err nil)
  (sx:free-book)
  ;; v3.25: наша книга с тем же именем из другой папки мешает открыть новую — закрыть её
  (foreach o sx:wb-opened
    (setq full (vl-catch-all-apply 'vlax-get-property (list o 'FullName)))
    (if (and (not (vl-catch-all-error-p full))
             (/= (strcase full) (strcase path))
             (= (sx:fname full) (sx:fname path)))
      (progn (sx:log (strcat "Excel: close same-name book " full))
             (vl-catch-all-apply 'vlax-invoke-method (list o 'Close :vlax-false))
             (sx:rel o)
             (setq sx:wb-opened (vl-remove o sx:wb-opened)))))
  (setq wbs (vlax-get-property xl 'Workbooks))
  (vlax-for w wbs
    (if (null wb)
      (progn
        (setq full (vlax-get-property w 'FullName))
        (if (= (strcase full) (strcase path)) (setq wb w) (sx:rel w)))
      (sx:rel w)))
  (if (null wb)
    (progn
      (setq wb (sx:wb-try-open wbs path))
      ;; чужой Excel (книга пользователя с тем же именем, режим правки ячейки) — свой экземпляр
      (if (and (null wb) (not sx:xl-created))
        (progn (sx:log "Excel: retry in own instance")
               (sx:rel wbs)
               (setq xl (vl-catch-all-apply 'vlax-create-object (list "Excel.Application")))
               (if (and xl (not (vl-catch-all-error-p xl)))
                 (progn (sx:rel sx:xl)
                        (setq sx:xl xl sx:xl-created T
                              wbs (vlax-get-property xl 'Workbooks)
                              wb (sx:wb-try-open wbs path)))
                 (setq xl sx:xl wbs (vlax-get-property xl 'Workbooks)))))
      (if (null wb)
        nil
        (progn (setq sx:open-err nil) (setq sx:wb-opened (cons wb sx:wb-opened))
               (vl-catch-all-apply 'vlax-invoke-method (list xl 'Calculate))))))
  (sx:rel wbs)
  (setq sx:wb wb sx:sheets nil sx:si 0 sx:panels nil sx:pi 0)
  (if wb
    (progn
      (setq sx:path path)
      (setq shs (vlax-get-property wb 'Worksheets))
      (vlax-for sh shs
        (setq sx:sheets (append sx:sheets (list (cons (vlax-get-property sh 'Name) sh)))))
      (sx:rel shs)
      (foreach p sx:sheets
        (if (= (sx:s (sx:cell (cdr p) "BC1")) "SX_DATA")
          (setq sx:si (vl-position p sx:sheets))))
      (sx:load-panels)))
  wb)

(defun sx:load-panels ( / sh rg vals p)
  (setq sx:panels nil sx:pi 0)
  (if (and sx:sheets (setq sh (cdr (nth sx:si sx:sheets))))
    (progn
      (setq rg (vl-catch-all-apply 'vlax-get-property (list sh 'Range "A3:A1000")))
      (if (not (vl-catch-all-error-p rg))
        (progn
          (setq vals (vl-catch-all-apply
                       '(lambda ()
                          (vlax-safearray->list (vlax-variant-value (vlax-get-property rg 'Value2))))
                       nil))
          (sx:rel rg)
          (if (not (vl-catch-all-error-p vals))
            (foreach row vals
              (setq p (sx:s (sx:v (car row))))
              (if (and (/= p "") (not (member p sx:panels))) (setq sx:panels (append sx:panels (list p))))))))))
  (if (and (getenv "SX_LastPanel") (member (getenv "SX_LastPanel") sx:panels))
    (setq sx:pi (vl-position (getenv "SX_LastPanel") sx:panels)))
  sx:panels)

(defun sx:read-data ( / sh rg vals)
  (if (setq sh (cdr (nth sx:si sx:sheets)))
    (progn
      (setq rg (vlax-get-property sh 'Range *sx-range*))
      (setq vals (vl-catch-all-apply
                   '(lambda ()
                      (vlax-safearray->list (vlax-variant-value (vlax-get-property rg 'Value2))))
                   nil))
      (sx:rel rg)
      (if (vl-catch-all-error-p vals) (error (vl-catch-all-error-message vals)))
      (mapcar '(lambda (row) (mapcar 'sx:v row)) vals))))

;;; Итоги берутся из вычисленной таблицы, включая коэффициенты спроса.
;;; Пустые таблицы (даже с заполненным cos и ошибками фаз) не рисуются.
(defun sx:summary-values (vals panel / r c row val found metrics)
  (setq r 0)
  (foreach row vals
    (setq c 0)
    (foreach val row
      (if (and (not found) (> r 0) (>= c 3)
               (= (sx:s val) (sx:ru '(1056 1091 1089 1090 61)))
               (= (sx:s (nth (- c 3) (nth (1- r) vals))) panel))
        (progn
          (setq metrics (list (nth (1+ c) row)
                         (nth (1+ c) (nth (1+ r) vals))
                         (nth (1+ c) (nth (+ r 2) vals))
                         (nth (1+ c) (nth (+ r 3) vals))
                         (nth (1+ c) (nth (+ r 4) vals))
                         (nth (+ c 4) row)
                         (nth (+ c 4) (nth (1+ r) vals))
                         (nth (+ c 4) (nth (+ r 2) vals))))
          (if (not (vl-some '(lambda (v) (not (numberp v))) metrics))
            (setq found metrics)
            (if (car metrics) (sx:log (strcat "summary: invalid values for " panel))))))
      (setq c (1+ c)))
    (setq r (1+ r)))
  found)

(defun sx:read-summary (panel / sh rg vals)
  (if (setq sh (cdr (assoc (sx:ru '(1053 1072 1075 1088 1091 1079 1082 1072 95 1097 1080 1090 1086 1074)) sx:sheets)))
    (progn
      (setq rg (vlax-get-property sh 'Range "A1:AQ1000"))
      (setq vals (vl-catch-all-apply
                   '(lambda () (vlax-safearray->list
                      (vlax-variant-value (vlax-get-property rg 'Value2)))) nil))
      (sx:rel rg)
      (if (vl-catch-all-error-p vals) (error (vl-catch-all-error-message vals)))
      (sx:summary-values (mapcar '(lambda (row) (mapcar 'sx:v row)) vals) panel))))

(defun sx:xl-release ()
  (sx:free-book)
  (foreach wb sx:wb-opened
    (vl-catch-all-apply 'vlax-invoke-method (list wb 'Close :vlax-false))
    (sx:rel wb))
  (if (and sx:xl sx:xl-created) (vl-catch-all-apply 'vlax-invoke-method (list sx:xl 'Quit)))
  (if sx:xl (sx:rel sx:xl))
  (setq sx:xl nil sx:xl-created nil sx:wb nil sx:wb-opened nil sx:sheets nil))

;;; ---------------------------------------------------------------- метки и выборочное обновление
;;; каждый построенный объект получает xdata SX_SCHEMA: (щит, кусок схемы)
;;;   H — боковик, S|лист — шины и границы листа, T|i — столбец таблицы места i,
;;;   G|i — автомат группы в месте i с перемычками и N, M|модуль|лист — контур модуля,
;;;   U — итоги щита, K — шина KNX, R|i — канал, клемма, линия и УГО места i (i = № места - 1)
(setq sx:app "SX_SCHEMA" sx:part nil sx:onlyP nil sx:onlyG nil sx:onlyM nil sx:onlyS nil sx:tagpanel "")
(defun sx:wantP (i) (or (not sx:part) (member i sx:onlyP)))
(defun sx:wantG (i) (or (not sx:part) (member i sx:onlyG)))
(defun sx:wantM (k) (or (not sx:part) (member k sx:onlyM)))
(defun sx:wantS (k) (or (not sx:part) (member k sx:onlyS)))
;; лист схемы (с 0), к которому относится кусок
(defun sx:key-sheet (k / i)
  (cond ((wcmatch k "T|*,R|*,G|*") (sx:sheet (sx:key-n k)))
        ((wcmatch k "S|*") (sx:key-n k))
        ((wcmatch k "M|*") (setq i (vl-string-position 124 k nil T)) (atoi (substr k (+ i 2))))
        ((member k '("H" "U")) 0)))
;; SXUPDSHEET: куски -> листы целиком ("S|лист")
(defun sx:keys->sheets (keys / res s)
  (foreach k keys
    (if (and (setq s (sx:key-sheet k)) (not (member (strcat "S|" (itoa s)) res)))
      (setq res (cons (strcat "S|" (itoa s)) res))))
  res)
(defun sx:mark-data (e / xd)
  (if (setq xd (assoc -3 (entget e (list sx:app))))
    (mapcar 'cdr (vl-remove-if-not '(lambda (p) (= (car p) 1000)) (cdadr xd)))))
(defun sx:write-mark (e data)
  (regapp sx:app)
  (entmod (append (entget e) (list (list -3 (cons sx:app (mapcar '(lambda (s) (cons 1000 s)) data)))))))
(defun sx:shape-dxf (ed)
  (vl-remove-if '(lambda (p) (member (car p) '(-1 -2 5 102 330 360))) ed))
;;; Anonymous dynamic names and attribute alignment caches are rewritten by
;;; AutoCAD on save. Compare the effective block, parameters and user values.
(defun sx:dyn-shape (e / ed ob props atts a d)
  (setq ed (entget e) ob (vlax-ename->vla-object e)
        props (list (sx:dynkey ob) (mapcar '(lambda (k) (assoc k ed)) '(8 10 41 42 43 50 62 420 210))))
  (if (= (vla-get-hasattributes ob) :vlax-true)
    (foreach a (vlax-invoke ob 'GetAttributes)
      (setq d (entget (vlax-vla-object->ename a))
            atts (cons (mapcar '(lambda (k) (assoc k d)) '(1 2 7 8 40 41 50 62 70 72 74)) atts))))
  (strcat "SX2:" (itoa (sx:signature (list props atts)))))
(defun sx:entity-shape (e / ed)
  (setq ed (entget e))
  (if (and sx:ref-profile (= "INSERT" (cdr (assoc 0 ed))) (= :vlax-true (vla-get-isdynamicblock (vlax-ename->vla-object e))))
    (sx:dyn-shape e)
    (sx:raw-shape e)))
(defun sx:raw-shape (e / ed parts child attr s hash)
  (setq ed (entget e) parts (list (sx:shape-dxf ed)))
  (if (and (= (cdr (assoc 0 ed)) "INSERT") (= (cdr (assoc 66 ed)) 1))
    (progn
      (setq child (entnext e))
      (while (and child (setq attr (entget child)) (= (cdr (assoc 0 attr)) "ATTRIB"))
        (setq parts (cons (sx:shape-dxf attr) parts) child (entnext child)))))
  (setq s (vl-prin1-to-string parts) hash 0)
  ;; Модуль оставляет промежуточное произведение в диапазоне целых AutoLISP.
  (foreach c (vl-string->list s) (setq hash (rem (+ (* hash 131) c) 16000057)))
  (strcat (itoa (strlen s)) ":" (itoa hash)))
(defun sx:xd-set (e key)
  ;; Handle хранится строкой, чтобы COPY не заменял его на handle новой вставки.
  (sx:write-mark e (list sx:tagpanel key (cdr (assoc 5 (entget e))) (if (= key "U") "" (sx:entity-shape e)))))
(defun sx:manual-state (e data / ed owner original)
  (setq ed (entget e) owner (nth 2 data) original (nth 3 data))
  (cond ((not (wcmatch (strcase (cdr (assoc 8 ed))) "SX_*")) 'copy)
        ((and owner (/= owner (cdr (assoc 5 ed)))) 'copy)
        ((and original (/= original "") (/= original (if (wcmatch original "SX2:*") (sx:dyn-shape e) (sx:raw-shape e)))) 'edited)))
;;; Older SX builds stored K1 signatures and custom, tagged UPS and KNX
;;; assemblies. Only trust the recorded drawing baseline. Keep these complete
;;; assemblies when their source slots and topology match. Stop before clear
;;; on changed topology rather than substituting generic device symbols.
(defun sx:ref-state (rows / r nd)
  (list sx:P0 (sx:page-params) sx:breaks
        (mapcar '(lambda (r) (cons (sx:i r) (mapcar '(lambda (c) (sx:c r c))
                    '(4 5 7 8 9 10 11 12 13 14 15 16 18 22)))) 
                (vl-remove-if-not '(lambda (r) (< (sx:i r) 17)) rows))
        (mapcar '(lambda (nd) (list nd (sx:node-span (car nd) rows))) sx:nodes)))
(defun sx:ref-capture (rows / ss j e mark key old ids keep)
  (setq ss (ssget "_X" (list '(410 . "Model") (list -3 (list sx:app)))) j 0)
  (repeat (sslength ss)
    (setq e (ssname ss j) j (1+ j) mark (sx:mark-data e) key (cadr mark) old (nth 3 mark))
    (if (and (= (car mark) sx:tagpanel) (= (nth 2 mark) (cdr (assoc 5 (entget e)))))
      (progn
        (if (member key sx:keep-keys) (setq keep (cons (list (nth 2 mark) key) keep)))
        (if (and old (wcmatch old "K1:*"))
          (setq ids (cons (list (nth 2 mark) old (sx:entity-shape e)) ids))))))
  (list sx:tagpanel (sx:ref-state rows) ids keep))
(defun sx:ref-check (rows / ref a e)
  (setq ref (vlax-ldata-get "SX_Schema" "assemblyRef1"))
  (if (and ref (= (car ref) sx:tagpanel))
    (progn
      (setq sx:ref-profile ref sx:keep-keys '("G|5" "G|9" "S|0" "S|4" "S|5" "S|6" "S|7"))
      (if (not (equal (cadr ref) (sx:ref-state rows) 1e-6))
        (sx:node-problem "SX: UPS/KNX or parent bus topology changed. Review retained assemblies before update."))
      (foreach a (nth 3 ref)
        (if (not (and (setq e (handent (car a))) (entget e)
                      (equal (list sx:tagpanel (cadr a)) (list (car (sx:mark-data e)) (cadr (sx:mark-data e))))))
          (sx:node-problem "SX: incomplete reference assembly. Check original drawing.")))
      (sx:log "Reference assemblies: UPS, KNX and feeder buses verified."))))
;; Keep an edited table column once, even if its old shape signature differs.
;; Compare only a new SX_TCOL with a retained original for the same panel and key.
(defun sx:col-signature (e / a ed vals)
  (setq ed (entget e))
  (if (and (= "INSERT" (cdr (assoc 0 ed))) (= "SX_TCOL" (cdr (assoc 2 ed))) (= 1 (cdr (assoc 66 ed))))
    (progn
      (while (and (setq e (entnext e)) (= "ATTRIB" (cdr (assoc 0 (setq a (entget e))))))
        (setq vals (cons (cons (cdr (assoc 2 a)) (cdr (assoc 1 a))) vals)))
      (if (= (length vals) 9)
        (list (mapcar '(lambda (k) (cdr (assoc k ed))) '(8 10 41 42 43 50 410))
              (vl-sort vals '(lambda (x y) (< (car x) (car y)))))))))

;;; Keep manual placement. Refresh NAME fields only when all other attributes
;;; and the source mark agree. Never merge unrelated or moved columns.
(defun sx:col-refresh-name (p e s / prior old tag data vals changed target)
  (setq prior (nth 2 p) old (nth 3 p) vals (cadr s))
  (if (and old (equal (car prior) (car s) 1e-6)
           (equal (vl-remove-if '(lambda (a) (wcmatch (car a) "NAME#")) (cadr prior))
                  (vl-remove-if '(lambda (a) (wcmatch (car a) "NAME#")) vals))
           (/= (sx:s (cdr (assoc "LINE" vals))) ""))
    (progn
      (setq target old)
      (while (= "ATTRIB" (cdr (assoc 0 (setq data (entget (setq target (entnext target)))))))
        (setq tag (cdr (assoc 2 data)))
        (if (and (wcmatch tag "NAME#") (assoc tag vals))
          (entmod (subst (assoc 1 (entget (sx:col-attr e tag))) (assoc 1 data) data))))
      (entupd old)
      (equal (sx:col-signature old) s 1e-6))))
(defun sx:col-attr (e tag / a result)
  (while (and (not result) (= "ATTRIB" (cdr (assoc 0 (setq a (entget (setq e (entnext e))))))))
    (if (= (cdr (assoc 2 a)) tag) (setq result e)))
  result)
;; Retained columns get the same name width limit as new SX_TCOLs.
;; Never enlarge a manual width or change its placement.
(defun sx:fit-kept-names (e / tag attr obj limit)
  (foreach tag '("NAME1" "NAME2" "NAME3")
    (if (and (setq attr (sx:col-attr e tag)) (setq limit (cdr (assoc tag sx:fitlen)))
             (/= "" (cdr (assoc 1 (entget attr)))))
      (progn
        (setq obj (vlax-ename->vla-object attr))
        (sx:attfit obj limit))))
  (entupd e)
  T)
(defun sx:col-same (e key / s)
  (and sx:kept-cols (setq s (sx:col-signature e))
       (vl-some '(lambda (p) (and (= (car p) sx:tagpanel) (= (cadr p) key)
                         (or (equal (nth 2 p) s 1e-6) (sx:col-refresh-name p e s))
                         (sx:fit-kept-names (nth 3 p)))) sx:kept-cols)))

(defun sx:erase-managed (e data / state ref sig)
  (setq state (if data (sx:manual-state e data)))
  (if (and sx:ref-profile (= (car data) sx:tagpanel) (= state 'edited)
           (setq ref (assoc (nth 2 data) (nth 2 sx:ref-profile)))
           (= (nth 3 data) (cadr ref)) (= (sx:raw-shape e) (nth 2 ref)))
    (setq state nil))
  (cond ((and sx:ref-profile (= (car data) sx:tagpanel) (member (cadr data) sx:keep-keys)) nil)
        ((= state 'edited)
         (setq sx:retained (cons (list (car data) (cadr data) (nth 3 data)) sx:retained))
         (if (and (wcmatch (cadr data) "T|*") (setq sig (sx:col-signature e)))
           (setq sx:kept-cols (cons (list (car data) (cadr data) sig e) sx:kept-cols)))
         nil)
        ((= state 'copy) nil)
        (t (entdel e))))
(defun sx:later-handle-p (a b)
  (or (> (strlen a) (strlen b)) (and (= (strlen a) (strlen b)) (> a b))))
;; В старом формате ищем поздние копии уже существовавших частей. U создаётся в конце построения.
(defun sx:mark-legacy-copies ( / ss i e data handle last bounds earlier key late candidate)
  (if (setq ss (ssget "_X" (list '(8 . "SX_*") (list -3 (list sx:app)))))
    (progn
      (setq i (sslength ss))
      (repeat i
        (setq e (ssname ss (setq i (1- i))) data (sx:mark-data e))
        (if (and (= (cadr data) "U") (not (sx:manual-state e data)))
          (progn
            (setq handle (cdr (assoc 5 (entget e))) last (assoc (car data) bounds))
            (cond ((null last) (setq bounds (cons (cons (car data) handle) bounds)))
                  ((sx:later-handle-p handle (cdr last)) (setq bounds (subst (cons (car data) handle) last bounds)))))))
      (setq i (sslength ss))
      (repeat i
        (setq e (ssname ss (setq i (1- i))) data (sx:mark-data e) last (assoc (car data) bounds)
              handle (cdr (assoc 5 (entget e))))
        (if (and last (or (null (nth 2 data)) (= (nth 2 data) handle)))
          (progn
            (setq key (list (car data) (cadr data)))
            (cond ((not (sx:later-handle-p handle (cdr last)))
                   (if (not (member key earlier)) (setq earlier (cons key earlier))))
                  ((= (length data) 2) (setq late (cons (cons e key) late)))))))
      (foreach candidate late
        (if (member (cdr candidate) earlier) (sx:write-mark (car candidate) (append (cdr candidate) '("KEEP" ""))))))))
(defun sx:mark-built (e key / expected removed)
  (if sx:retained (setq expected (list sx:tagpanel key (sx:entity-shape e))))
  (if (or (member expected sx:retained) (and sx:kept-cols key (wcmatch key "T|*") (sx:col-same e key)))
    (progn
      (entdel e)
      (setq sx:retained (vl-remove-if '(lambda (item) (and (not removed) (equal item expected) (setq removed T))) sx:retained)))
    (sx:xd-set e key)))
;; пометить всё, что создано после mark (атрибуты и концы вставок не трогаем)
(defun sx:tag-new (mark key / e ed)
  (regapp sx:app)
  (setq e (if mark (entnext mark) (entnext)))
  (while e
    (setq ed (entget e))
    (if (and ed (= (cdr (assoc 410 ed)) "Model")
             (not (member (cdr (assoc 0 ed)) '("ATTRIB" "SEQEND" "VERTEX" "BLOCK" "ENDBLK" "ATTDEF"))))
      (sx:xd-set e key))
    (setq e (entnext e))))
;; sx:try + метка куска схемы
(defun sx:ttry (key fn label / first count result err e generated)
  ;; Только новые объекты ModelSpace. entnext может заходить в определения блоков.
  (setq first (vla-get-count sx:ms))
  (sx:try fn label)
  (regapp sx:app)
  (setq count (vla-get-count sx:ms))
  (while (< first count)
    (setq generated (cons (vlax-vla-object->ename (vla-item sx:ms first)) generated)
          first (1+ first)))
  (foreach e (reverse generated)
    (setq result (vl-catch-all-apply
      'sx:mark-built (list e key)))
    (if (vl-catch-all-error-p result)
      (progn
        (setq err (strcat "tag " label ": " (vl-catch-all-error-message result)))
        (sx:log err) (setq sx:errs (cons err sx:errs))))))
;; (щит кусок) из метки объекта или nil
(defun sx:xd-get (e / xd)
  (if (setq xd (sx:mark-data e)) (list (car xd) (cadr xd))))
(defun sx:key-n (k) (atoi (substr k 3)))
;; ключ модуля строки (как в sx:draw-modules) или nil
(defun sx:modkey (d)
  (if (and (sx:has d sx:cMod) (sx:c d sx:cCh) (/= (sx:s (sx:c d sx:cChT)) "="))
    (strcat (sx:s (sx:c d sx:cMod)) "|" (itoa (sx:sheet (sx:i d))))))
;; выбор объектов: (щиты куски непомеченных) или nil
(defun sx:pick-keys ( / ss k e xd pans keys bare)
  (setq ss (ssget "_I" '((8 . "SX_*"))))
  (if (null ss)
    (progn (princ (strcat "\n" (sx:ru '(1042 1099 1073 1077 1088 1080 1090 1077 32 1086 1073 1098 1077 1082 1090 1099 32 1089 1093 1077 1084 1099 44 32 1082 1086 1090 1086 1088 1099 1077 32 1085 1091 1078 1085 1086 32 1087 1077 1088 1077 1089 1090 1088 1086 1080 1090 1100 58 32))))
           (setq ss (ssget '((8 . "SX_*"))))))
  (sssetfirst nil nil)
  (if ss
    (progn
      (setq k (sslength ss) bare 0)
      (repeat k
        (setq e (ssname ss (setq k (1- k))))
        (if (and (setq xd (sx:mark-data e)) (not (sx:manual-state e xd)))
          (progn
            (if (not (member (car xd) pans)) (setq pans (cons (car xd) pans)))
            (if (not (member (cadr xd) keys)) (setq keys (cons (cadr xd) keys))))
          (setq bare (1+ bare))))
      (list pans keys bare))))
;; что перестроить по выбранным кускам: ставит sx:onlyP/G/M, возвращает куски к удалению
(defun sx:sel-units (keys draw / pl gl ml sl dk gid q mk i s insl hot)
  ;; ввод задаёт левый край шин/границ: обновлять вместе с его листом.
  (foreach d draw
    (if (and (sx:input-p d)
             (vl-some '(lambda (k) (and (wcmatch k "T|*,R|*,G|*") (= (sx:key-n k) (sx:i d)))) keys))
      (setq insl (cons (sx:sheet (sx:i d)) insl))))
  ;; лист целиком: все его места
  (foreach k keys
    (if (and (wcmatch k "S|*") (not (member (sx:key-n k) sl)))
      (progn
        (setq sl (cons (sx:key-n k) sl))
        (foreach d (append (if recs recs draw) (if oldstate (nth 3 oldstate)))
          (if (and (= (sx:sheet (sx:i d)) (sx:key-n k)) (not (member (sx:i d) pl)))
            (setq pl (cons (sx:i d) pl)))))))
  (foreach k keys
    (cond ((wcmatch k "T|*,R|*,G|*") (if (not (member (sx:key-n k) pl)) (setq pl (cons (sx:key-n k) pl))))
          ((wcmatch k "M|*")
           (setq ml (cons (substr k 3) ml))
           (foreach d draw
             (if (and (= (sx:modkey d) (substr k 3)) (not (member (sx:i d) pl))) (setq pl (cons (sx:i d) pl)))))))
  (foreach k keys (if (and (wcmatch k "G|*") (not (member (sx:key-n k) gl))) (setq gl (cons (sx:key-n k) gl))))
  (foreach d draw
    (if (and (member (sx:i d) pl) (setq mk (sx:modkey d)) (not (member mk ml))) (setq ml (cons mk ml))))
  (foreach d draw
    (if (and (member (sx:modkey d) ml) (not (member (sx:i d) pl))) (setq pl (cons (sx:i d) pl))))
  ;; Общая магистраль и отводы хранятся под разными R|i. Захватываем продолжение на другом листе.
  (foreach d draw
    (if (and (member (sx:i d) pl) (or (sx:heat d) (sxwd:member d)))
      (setq hot (cons (sx:s (sx:c d sx:cMod)) hot))))
  (if hot
    (foreach d draw
      (if (and (member (sx:s (sx:c d sx:cMod)) hot) (sx:modkey d) (not (member (sx:i d) pl)))
        (setq pl (cons (sx:i d) pl)))))
  ;; автомат группы и модуль перерисовываются, если затронуто любое их место
  (foreach d draw
    (if (member (sx:i d) pl)
      (progn
        (if (and (sx:has d sx:cQFown) (not (member (sx:i d) gl))) (setq gl (cons (sx:i d) gl)))
        (if (/= (setq gid (sx:s (sx:c d sx:cGrp))) "")
          (foreach q draw
            (if (and (= (sx:s (sx:c q sx:cQFown)) gid) (not (member (sx:i q) gl))) (setq gl (cons (sx:i q) gl)))))
        (if (and (setq mk (sx:modkey d)) (not (member mk ml))) (setq ml (cons mk ml))))))
  ;; Для ввода обновить геометрию шин, сохраняя остальные места листа.
  (foreach s insl (if (not (member s sl)) (setq sl (cons s sl))))
  (setq sx:onlyP pl sx:onlyG gl sx:onlyM ml sx:onlyS sl)
  (foreach s sl (setq dk (cons (strcat "S|" (itoa s)) dk)))
  (if (member 0 sl) (setq dk (cons "H" dk)))
  (foreach i pl (setq dk (cons (strcat "T|" (itoa i)) (cons (strcat "R|" (itoa i)) dk))))
  (foreach i gl (setq dk (cons (strcat "G|" (itoa i)) dk)))
  (foreach mk ml (setq dk (cons (strcat "M|" mk) dk)))
  (if ml (setq dk (cons "K" dk)))
  (cons "U" dk))
;; удалить помеченные куски щита; число удалённых
(defun sx:del-keys (panel keys / ss k e xd n)
  (setq n 0)
  (if (setq ss (ssget "_X" (list (list -3 (list sx:app)))))
    (progn
      (setq k (sslength ss))
      (repeat k
        (setq e (ssname ss (setq k (1- k))) xd (sx:mark-data e))
        (if (and xd (= (car xd) panel) (member (cadr xd) keys) (sx:erase-managed e xd))
          (setq n (1+ n))))))
  n)

;;; Однократный переход с ручного образца: взять под управление только его
;;; две точные линии кабеля и левую границу. Остальные пользовательские объекты
;;; (питающий щит, аппарат, УГО отходящих линий) не затрагиваются.
(defun sx:path-equal (pts expected)
  (and (= (length pts) (length expected))
       (not (vl-some '(lambda (a b) (> (distance a b) 0.15)) pts expected))))
(defun sx:adopt-inputs (draw / ss k e ed pts u xs cable1 cable2 bound key)
  (if (setq ss (ssget "_X" '((0 . "LINE,LWPOLYLINE") (410 . "Model"))))
    (foreach d draw
      (if (and (sx:input-p d) (sx:wantP (sx:i d)))
        (progn
          (setq u (sx:u d) xs (- u sx:inDx)
                cable1 (list (sx:pt xs sx:inLow) (sx:pt xs sx:inFeed))
                cable2 (list (sx:pt xs sx:inLow) (sx:pt u sx:inLow) (sx:pt u sx:vOutTop))
                bound (list (sx:pt (- u sx:inLeft) sx:vTop) (sx:pt (- u sx:inLeft) sx:vBottom))
                k (sslength ss))
          (repeat k
            (setq e (ssname ss (setq k (1- k))) ed (entget e) key nil)
            (setq pts (if (= (cdr (assoc 0 ed)) "LINE")
                        (list (cdr (assoc 10 ed)) (cdr (assoc 11 ed)))
                        (mapcar '(lambda (p) (append (cdr p) '(0.0)))
                                (vl-remove-if-not '(lambda (p) (= (car p) 10)) ed))))
            (cond
              ((and (= (cdr (assoc 8 ed)) "0") (null (sx:xd-get e))
                    (or (sx:path-equal pts cable1) (sx:path-equal pts cable2)))
               (vla-put-layer (vlax-ename->vla-object e) sx:L)
               (setq key (strcat "R|" (itoa (sx:i d)))))
              ((and (= (cdr (assoc 8 ed)) sx:B) (null (sx:xd-get e)) (sx:path-equal pts bound))
               (setq key (strcat "S|" (itoa (sx:sheet (sx:i d)))))))
            (if key (sx:xd-set e key))))))))

;;; Итоги под первым листом: блок SX_SUMMARY 120 x 40 мм, восемь атрибутов.
;;; При обновлении сохраняем положение; старую таблицу заменяем блоком.
(defun sx:summary-capture ( / ob e xd pt target)
  (setq sx:sumpt (sx:pt 7.56437443444702 -5.3734190440593)
        sx:sumscale '(1.0 1.0 1.0) sx:sumang sx:ang)
  (setq target sx:sumpt)
  (vlax-for ob sx:ms
    (if (or (and (= (vla-get-objectname ob) "AcDbTable")
                 (= (vla-get-rows ob) 5) (= (vla-get-columns ob) 6))
            (and (= (vla-get-objectname ob) "AcDbBlockReference")
                 (= (strcase (vla-get-effectivename ob)) "SX_SUMMARY")))
      (progn
        (setq e (vlax-vla-object->ename ob) xd (sx:xd-get e)
              pt (vlax-safearray->list (vlax-variant-value (vla-get-insertionpoint ob))))
        (if (or (and (equal xd (list sx:tagpanel "U")) (not (sx:manual-state e (sx:mark-data e))))
                (and (null xd) (< (distance pt target) 0.15)))
          (progn
            (setq sx:sumpt pt)
            (if (= (vla-get-objectname ob) "AcDbBlockReference")
              (setq sx:sumscale (list (vla-get-xscalefactor ob) (vla-get-yscalefactor ob) (vla-get-zscalefactor ob))
                    sx:sumang (vla-get-rotation ob)))
            (vla-put-layer ob sx:TB)
            (sx:xd-set e "U")))))))

(defun sx:summary-num (v / oldz text)
  ;; Два знака после запятой, как в Excel, независимо от DIMZIN чертежа.
  (setq oldz (getvar "DIMZIN")) (setvar "DIMZIN" 0)
  (setq text (if (and (> (abs v) 0.0) (< (abs v) 0.01))
               (sx:power v) (vl-string-translate "." "," (rtos v 2 2))))
  (setvar "DIMZIN" oldz)
  text)

(defun sx:summary-block ( / ents y x r labels tags label)
  (setq ents (bR 0.0 -40.0 120.0 0.0))
  (foreach y '(-8.0 -16.0 -24.0 -32.0)
    (setq ents (append ents (list (bL 0.0 y 120.0 y)))))
  (setq ents (append ents (list (bL 20.0 0.0 20.0 -40.0))))
  (foreach x '(40.0 60.0 80.0 100.0)
    (setq ents (append ents (list (bL x 0.0 x -24.0)))))
  (setq labels (list (sx:ru '(1056 1091 1089 1090 61)) (sx:ru '(1056 1088 61)) (sx:ru '(73 1088 61))
                     (sx:ru '(67 111 115 40 1092 41 61)) (sx:ru '(1050 1089 61)))
        tags '("PUST" "PR" "IR" "COS" "KS") r 0)
  (foreach label labels
    (setq y (- -4.0 (* r 8.0))
          ents (append ents (list (bT 10.0 y 2.5 label "M" 0.0)
                                   (bAtt (nth r tags) (if (< r 3) 30.0 70.0) y 2.5 "M" 0.0 nil))))
    (if (< r 3)
      (setq ents (append ents
        (list (bT 50.0 y 2.5 (if (= r 2) (sx:ru '(1040)) (sx:ru '(1082 1042 1090))) "M" 0.0)
              (bT 70.0 y 2.5 (strcat "L" (itoa (1+ r)) "p=") "M" 0.0)
              (bAtt (strcat "L" (itoa (1+ r))) 90.0 y 2.5 "M" 0.0 nil)
              (bT 110.0 y 2.5 (sx:ru '(1082 1042 1090)) "M" 0.0)))))
    (setq r (1+ r)))
  (sx:defblock "SX_SUMMARY" ents nil))

(defun sx:draw-summary ( / ob pairs tags tag k a)
  (if sx:summary
    (progn
      (sx:summary-block)
      (setq ob (vla-insertblock sx:ms (vlax-3d-point sx:sumpt) "SX_SUMMARY"
                 (nth 0 sx:sumscale) (nth 1 sx:sumscale) (nth 2 sx:sumscale) sx:sumang))
      ;; Сразу пометить объект: следующий запуск удалит и незавершённый блок.
      (vla-put-layer ob sx:TB) (sx:xd-set (vlax-vla-object->ename ob) "U")
      (setq tags '("PUST" "PR" "IR" "COS" "KS" "L1" "L2" "L3") pairs nil k 0)
      (foreach tag tags
        (setq pairs (cons (cons tag (sx:summary-num (nth k sx:summary))) pairs) k (1+ k)))
      (foreach a (vlax-invoke ob 'GetAttributes)
        (vla-put-textstring a (cdr (assoc (strcase (vla-get-tagstring a)) pairs))))
      (vla-update ob))))

;;; ---- таблицы по источникам (v3.21): рядом с итогами щита, по одной на источник с нагрузкой.
;;; Цифры — лист «Режимы», нормальный режим (Руст, Кс, cos, Рр, Iр); категория — «Сеть_щита» I69:K71
;;; (блок «ДГУ и ИБП», patch_categories.py). Рисуются, если источников с нагрузкой два и больше или есть ДГУ / ИБП.
(defun sx:read-sources (panel / sh rg vals cell net idx k res nm ust cat)
  (setq res nil sx:cats nil)
  (if (and (setq sh (cdr (assoc (sx:ru '(1056 1077 1078 1080 1084 1099)) sx:sheets)))
           (setq net (cdr (assoc (sx:ru '(1057 1077 1090 1100 95 1097 1080 1090 1072)) sx:sheets))))
    (progn
      (setq rg (vlax-get-property sh 'Range "B4:G21"))
      (setq vals (vl-catch-all-apply
                   '(lambda () (vlax-safearray->list (vlax-variant-value (vlax-get-property rg 'Value2)))) nil))
      (sx:rel rg)
      (if (and (not (vl-catch-all-error-p vals))
               (= (sx:s (sx:v (nth 1 (car vals)))) panel))     ; «Режимы» C4 — этот щит
        (progn
          (setq vals (mapcar '(lambda (rw) (mapcar 'sx:v rw)) vals))
          (defun cell (r c) (nth c (nth (- r 4) vals)))         ; r — строка листа, c — 0 = B, 1 = C ...
          ;; категории шин щита: «Сеть_щита» B6:B8 (щит), I69:K71 (Ввод, ДГУ, ИБП)
          (setq rg (vlax-get-property net 'Range "B6:K71"))
          (setq net (vl-catch-all-apply
                      '(lambda () (vlax-safearray->list (vlax-variant-value (vlax-get-property rg 'Value2)))) nil))
          (sx:rel rg)
          (if (not (vl-catch-all-error-p net))
            (progn
              (setq net (mapcar '(lambda (rw) (mapcar 'sx:v rw)) net) k 0)
              (repeat 3 (if (and (null idx) (= (sx:s (nth 0 (nth k net))) panel)) (setq idx k)) (setq k (1+ k)))))
          (setq k 1)
          (repeat 5
            (setq nm (sx:s (cell 11 k)) ust (cell 14 k))
            (if (and (numberp ust) (> ust 0.0))
              (progn
                (setq cat (if (and idx (listp net))
                            (sx:s (nth (+ 7 idx) (nth (cond ((wcmatch (strcase nm) (strcase (sx:ru '(1044 1043 1059 42)))) 64)
                                                             ((wcmatch (strcase nm) (strcase (sx:ru '(1048 1041 1055 42)))) 65)
                                                             (t 63))
                                                       net)))
                            ""))
                (setq res (append res (list (list nm ust (cell 15 k) (cell 16 k) (cell 18 k) (cell 21 k) cat))))))
            (setq k (1+ k)))
          (setq sx:cats (sx:read-cats sh))))))
  (if (or (> (length res) 1)
          (vl-some '(lambda (r) (not (wcmatch (strcase (car r)) (strcase (sx:ru '(1042 1074 1086 1076 42)))))) res))
    res))

;;; «Режимы» B103:G106 «По категориям»: (категория Руст Кс cos Рр Iр «») по категориям с нагрузкой.
;;; Iр = Sр / (√3 · 0,38 кВ), cos = Рр / Sр, Кс = Рр / Руст. Нужны две категории и больше.
(defun sx:read-cats (sh / rg vals res ust pr sr)
  (setq rg (vlax-get-property sh 'Range "B103:G106"))
  (setq vals (vl-catch-all-apply
               '(lambda () (vlax-safearray->list (vlax-variant-value (vlax-get-property rg 'Value2)))) nil))
  (sx:rel rg)
  (if (not (vl-catch-all-error-p vals))
    (foreach rw (mapcar '(lambda (r) (mapcar 'sx:v r)) vals)
      (setq ust (nth 2 rw) pr (nth 3 rw) sr (nth 5 rw))
      (if (and (numberp ust) (> ust 0.0) (numberp pr) (numberp sr) (> sr 0.0))
        (setq res (append res (list (list (sx:s (nth 0 rw)) ust (/ pr ust) (/ pr sr) pr (/ sr (* (sqrt 3.0) 0.38)) "")))))))
  (if (> (length res) 1) res))

;;; блок таблицы источника 60 x 40 мм: заголовок над таблицей, Руст, Рр, Iр, cos, Кс
(defun sx:source-block ( / ents y r labels tags)
  (setq ents (append (bR 0.0 -40.0 60.0 0.0)
                     (list (bL 0.0 -8.0 60.0 -8.0) (bL 0.0 -16.0 60.0 -16.0) (bL 0.0 -24.0 60.0 -24.0)
                           (bL 0.0 -32.0 60.0 -32.0) (bL 20.0 0.0 20.0 -40.0) (bL 45.0 0.0 45.0 -24.0)
                           (bAtt "TITLE" 0.0 1.5 2.5 "L" 0.0 nil))))
  (setq labels (list (sx:ru '(1056 1091 1089 1090 61)) (sx:ru '(1056 1088 61)) (sx:ru '(73 1088 61))
                     (sx:ru '(67 111 115 40 1092 41 61)) (sx:ru '(1050 1089 61)))
        tags '("PUST" "PR" "IR" "COS" "KS") r 0)
  (foreach lab labels
    (setq y (- -4.0 (* r 8.0))
          ents (append ents (list (bT 10.0 y 2.5 lab "M" 0.0)
                                  (bAtt (nth r tags) (if (< r 3) 32.5 40.0) y 2.5 "M" 0.0 nil))))
    (if (< r 3)
      (setq ents (append ents (list (bT 52.5 y 2.5 (if (= r 2) (sx:ru '(1040)) (sx:ru '(1082 1042 1090))) "M" 0.0)))))
    (setq r (1+ r)))
  (sx:defblock "SX_SOURCE" ents T))

(defun sx:draw-sources ( / k x ob pairs src ttl)
  (if (and (or sx:sources sx:cats) sx:summary)
    (progn
      (sx:source-block)
      ;; над итогами щита — подпись «щит в целом»
      (setq ob (entmake (list '(0 . "TEXT") (cons 8 sx:TB) (cons 10 (list (car sx:sumpt) (+ (cadr sx:sumpt) 1.5) 0.0))
                              (cons 40 2.5) (cons 1 (strcat sx:tagpanel (sx:ru '(32 8212 32 1074 1077 1089 1100 32 1097 1080 1090))))
                              (cons 50 0.0) (cons 7 sx:style))))
      (if ob (sx:xd-set (entlast) "U"))
      (setq k 0)
      (foreach src (append sx:sources (mapcar '(lambda (c) (cons 'cat c)) sx:cats))
        ;; категория: заголовок «I особая категория — итого»
        (setq ttl (if (= (car src) 'cat)
                    (strcat (nth 1 src) (sx:ru '(32 1082 1072 1090 1077 1075 1086 1088 1080 1103 32 8212 32 1080 1090 1086 1075 1086)))
                    (strcat (nth 0 src) (sx:ru '(32 8212 32)) (nth 6 src)
                            (if (/= (nth 6 src) "") (sx:ru '(32 1082 1072 1090 1077 1075 1086 1088 1080 1103)) "")))
              src (if (= (car src) 'cat) (cdr src) src)
              x (+ (car sx:sumpt) (* (+ 125.0 (* k 65.0)) (car sx:sumscale))))
        (setq ob (vla-insertblock sx:ms (vlax-3d-point (list x (cadr sx:sumpt) 0.0)) "SX_SOURCE"
                   (nth 0 sx:sumscale) (nth 1 sx:sumscale) (nth 2 sx:sumscale) 0.0))
        (vla-put-layer ob sx:TB) (sx:xd-set (vlax-vla-object->ename ob) "U")
        (setq pairs (list (cons "TITLE" ttl)
                          (cons "PUST" (sx:summary-num (sx:n (nth 1 src)))) (cons "KS" (sx:summary-num (sx:n (nth 2 src))))
                          (cons "COS" (sx:summary-num (sx:n (nth 3 src)))) (cons "PR" (sx:summary-num (sx:n (nth 4 src))))
                          (cons "IR" (sx:summary-num (sx:n (nth 5 src))))))
        (foreach a (vlax-invoke ob 'GetAttributes)
          (vla-put-textstring a (cdr (assoc (strcase (vla-get-tagstring a)) pairs))))
        (vla-update ob)
        (setq k (1+ k))))))

;;; ---------------------------------------------------------------- очистка
(defun sx:clear ( / ss k e data legacy)
  (setq legacy (null (ssget "_X" (list '(8 . "SX_*") (list -3 (list sx:app))))))
  (if (setq ss (ssget "_X" '((8 . "SX_*"))))
    (progn
      (setq k (sslength ss))
      (repeat k
        (setq e (ssname ss (setq k (1- k))) data (sx:mark-data e))
        (if (or legacy (and data (or (not sx:clear-panel) (= sx:clear-panel (car data))))) (sx:erase-managed e data))))))

(defun c:SXCLEAR ( / sx:kept-cols sx:retained) (sx:mark-legacy-copies) (sx:clear) (princ))

;;; ---------------------------------------------------------------- отрисовка
(defun sx:content-p (d)
  (or (sx:has d sx:cQFown) (sx:c d sx:cCh) (sx:is1 d sx:cXT)))

(defun sx:page-blanks ( / brk prev delta start n)
  (setq prev 0)
  (foreach brk (reverse sx:breaks)
    (setq delta (- (cdr brk) prev) start (+ (car brk) prev) n (/ start *sx-sheet*))
    (if (sx:wantS n)
      (sx:ttry (strcat "S|" (itoa n))
        (function (lambda ()
          (repeat delta
            (sx:ins "SX_TCOL" (* (+ start 0.5) *sx-step*) 0.0 nil sx:TB)
            (setq start (1+ start)))))
        "automatic page padding"))
    (setq prev (cdr brk))))
;; SX page map in the existing log. Source positions only, no automatic moves.
;; A dot is an unassigned row, not permission to move a protected assembly.
(defun sx:page-map (recs / d i ix pg prev pos row k aps)
  (sx:log "SX slots: L=line D=device K=coil A=APS +=paired C=control .=check drawing")
  (setq prev -1 aps -1)
  (foreach d recs
    (setq i (sx:i d) ix (sx:slot i) pg (sx:sheet i))
    (if (/= pg prev)
      (progn
        (if row (sx:log (strcat "SX slots " (itoa (1+ prev)) " " row)))
        (setq row "" prev pg pos 0)
        (repeat *sx-sheet* (setq row (strcat row ".")))))
    (setq pos (rem ix *sx-sheet*))
    (if (sx:kma-p d) (setq aps (+ i 2)))
    (setq k (cond ((<= i aps) "A")
                  ((assoc (1- i) sx:coils) "K")
                  ((sx:has d sx:cLine) "L")
                  ((= "+" (sx:s (sx:c d 14))) "+")
                  ((or (sx:has d sx:cDev1) (sx:has d 5)) "D")
                  ((or (sx:has d sx:cMod) (sx:has d sx:cCh)) "C")
                  (t ".")))
    (setq row (strcat (substr row 1 pos) k (substr row (+ pos 2)))))
  (if row (sx:log (strcat "SX slots " (itoa (1+ prev)) " " row))))
(defun sx:draw-table (recs / nm cab k kn kk ln cur sx:hb-head title)
  (sx:page-blanks)
  (if (and (sx:wantS 0) (sx:blk-p sx:bHEAD))
    (sx:ttry "H" (function (lambda () (sx:insv sx:bHEAD sx:vHeadDx 0.0 1.0 0.0 nil sx:TB))) "head"))
  (foreach d recs
   (if (sx:wantP (sx:i d))
   (sx:ttry (strcat "T|" (itoa (sx:i d))) (function (lambda ()
    (setq nm (sx:wrap (sx:s (sx:c d sx:cName)) 20 3)
          sx:hb-head (sx:heat-trunk d)
          cab (sx:row-cable d)
          k (vl-string-search " L=" cab))
    (if (= (length nm) 1) (setq nm (list "" (car nm))))
    (setq nm (list (sx:nth0 0 nm) (sx:nth0 1 nm) (sx:nth0 2 nm))
          ln (sx:s (sx:c d sx:cLine)) cur (sx:num (sx:c d sx:cI)))
    ;; узел КМ (АПС): три места — сигнал АПС, реле АПС, контактор
    (setq kn (car (vl-remove-if-not '(lambda (n) (and (sx:kma-p n) (<= 0 (- (sx:i d) (sx:i n)) 2))) recs)))
    (if (and kn (= ln ""))
      (progn
        (setq kk (- (sx:i d) (sx:i kn)))
        (cond ((= kk 0) (setq nm (list "" (sx:ru '(1057 1080 1075 1085 1072 1083 32 1040 1055 1057)) "") ln (sx:ru '(1040 1055 1057))))
              ((= kk 1) (setq nm (list "" (sx:ru '(1056 1077 1083 1077 32 1040 1055 1057)) "") ln (sx:ru '(1056 1077 1083 1077))))
              (t (setq nm (list (sx:ru '(1050 1086 1085 1090 1072 1082 1090 1086 1088)) (sx:s (sx:c kn sx:cKMmod)) "")
                       ln (sx:kma-name kn) cur (sx:num (/ (sx:n (sx:c kn sx:cKMcur)) 1.1)))))))
    (if (and (sxwd:member d) (sx:has d sx:cCh) (= ln ""))
      (setq ln (sx:ru '(1056 1077 1079 1077 1088 1074))))
    (if (setq title (sxpr:caption (sx:i d)))
      (setq ln (car title) nm (list "" (cadr title) "")))
    (sx:ins "SX_TCOL" (sx:u d) 0.0
            (list (cons "NAME1" (nth 0 nm)) (cons "NAME2" (nth 1 nm)) (cons "NAME3" (nth 2 nm))
                  (cons "CUR" cur) (cons "POW" (sx:power (sx:c d sx:cPow)))
                  (cons "PH" (sx:s (sx:c d sx:cPh))) (cons "LINE" ln)
                  (cons "CAB1" (vl-string-translate "." "," (if k (substr cab 1 k) cab)))
                  (cons "CAB2" (vl-string-translate "." "," (if k (substr cab (+ k 2)) ""))))
            sx:TB)))
    (strcat "table " (sx:rowinfo d))))))

;;; шина: ваш динамический блок «Шина» (L и N) или две линии
(defun sx:bus (us ue vL vN name / ob)
  (if (sx:blk-p sx:bBUS)
    (progn
      (setq ob (sx:insv sx:bBUS (+ us 5.0) vL 1.0 0.0 (list name) sx:L))
      (sx:dynset ob sx:pVis sx:vBusVis)
      (if (not (sx:fit ob sx:pDist 0 (car (sx:pt (- ue 1.0) vL))))
        (progn (sx:line (+ us 5) vL (- ue 1) vL sx:L) (sx:line (+ us 5) vN (- ue 1) vN sx:LN))))
    (progn
      (sx:line (+ us 3) vL (- ue 1) vL sx:L) (sx:line (+ us 3) vN (- ue 1) vN sx:LN)
      (sx:text (+ us 4) (+ vL 1) 2.5 name sx:T) (sx:text (+ us 4) (+ vN 1) 2.5 "N" sx:T))))

(defun sx:draw-sheets (draw panel / item sheets s us ue onsheet b2 segs k input left busus fd g xr notch q bus2us sp nd)
  (setq sheets '())
  (foreach item sxpr:details
    (if (not (member (sx:sheet (1- (car item))) sheets))
      (setq sheets (cons (sx:sheet (1- (car item))) sheets))))
  (foreach d draw
    (if (and (or (sx:content-p d) (sx:dsup-p d)) (not (member (sx:sheet (sx:i d)) sheets)))
      (setq sheets (cons (sx:sheet (sx:i d)) sheets))))
  (sx:log (strcat "sheets=" (sx:str sheets)))
  (foreach s sheets
   (if (and (sx:wantS s) (not (member (strcat "S|" (itoa s)) sx:keep-keys)))
   (sx:ttry (strcat "S|" (itoa s)) (function (lambda ()
    (setq us (* s *sx-sheet* *sx-step*) ue (* (1+ s) *sx-sheet* *sx-step*))
    (setq onsheet (vl-remove-if-not '(lambda (d) (= (sx:sheet (sx:i d)) s)) draw)
          fd (sx:sheet-feed draw s))
    (if fd
      ;; ввод с питающим щитом: шина начинается от петли ввода, граница обходит рамку питающего щита
      (progn
        (setq g (cadr fd) left (nth 1 g) xr (+ (nth 2 g) 3.5) notch (- (nth 7 g) 6.0) input fd
              q (car (vl-remove-if-not '(lambda (d) (and (sx:feed-p d) (not (sx:is1 d sx:cBus2)))) onsheet))
              busus (- (nth 3 (if q (sx:feed-geo q draw) g)) 5.0)
              q (car (vl-remove-if-not '(lambda (d) (and (sx:feed-p d) (sx:is1 d sx:cBus2))) onsheet))
              bus2us (if q (- (nth 3 (sx:feed-geo q draw)) 5.0)))
        (sxpr:mainbus s busus ue)
        (sx:text-fit (+ xr 1.0) (+ sx:vTop 1.5) 2.5 panel sx:T (- ue xr 3.0))
        (sx:line xr sx:vTop (- ue 2) sx:vTop sx:B)
        (sx:line xr sx:vTop xr notch sx:B)
        (sx:line left notch xr notch sx:B)
        (sx:line left notch left sx:vBottom sx:B)
        (sx:line left sx:vBottom (- ue 2) sx:vBottom sx:B))
      (progn
        (setq input (sx:sheet-input draw s)
              left (if input (- (sx:u input) sx:inLeft) (+ us 2.0))
              busus (if input (+ left sx:inBus -5.0) us) bus2us nil)
        (sxpr:mainbus s busus ue)
        (sx:text-fit left (+ sx:vTop 1.5) 2.5 panel sx:T (- ue left 2.0))
        (sx:line left sx:vTop (- ue 2) sx:vTop sx:B)
        (sx:line left sx:vBottom (- ue 2) sx:vBottom sx:B)   ; граница щита снизу
        (if input (sx:line left sx:vTop left sx:vBottom sx:B))))
    ;; На листе с ИБП вторую шину ведём от переключателя. Не дублируем её от левого края.
    (setq b2 (if (not (sxpr:ups-on s))
               (mapcar '(lambda (d) (list (sx:s (sx:c d sx:cBusName)) (sx:u d)))
                       (vl-remove-if-not '(lambda (d) (and (sx:has d sx:cQFown) (sx:is1 d sx:cBus2) (not (sx:node-of d)))) onsheet))))
    ;; узел КМ на листе: его шина начинается от силового контакта (третий элемент T)
    (foreach d onsheet
      (if (and (sx:kma-p d) (sx:has d sx:cQFown)) (setq b2 (cons (list (sx:kma-name d) (sx:kma-x d) T) b2))))
    ;; вторые шины — до конца листа; если на листе несколько разных, каждая до начала следующей
    (setq segs '())
    (foreach sg (vl-sort b2 '(lambda (a b) (< (cadr a) (cadr b))))
      (if (or (null segs) (/= (car (car segs)) (car sg)))
        (setq segs (cons sg segs))))
    (setq segs (reverse segs) k 0)
    (foreach sg segs
      (sx:bus (cond ((caddr sg) (- (cadr sg) 5.0))
                    ((= k 0) (if bus2us bus2us busus))
                    (t (- (cadr sg) 9.0)))
              (cond ((cadddr sg) (cadddr sg))                     ; v3.25: узел — до своей последней линии
                    ((< (1+ k) (length segs))
                     (- (cadr (nth (1+ k) segs)) (if (caddr (nth (1+ k) segs)) 6.0 11.0)))
                    (t ue))
              sx:vBus2L sx:vBus2N
              (cond ((sx:kma-find (car sg) draw) (strcat "L1,L2,L3 (" (car sg) ")"))
                    (t (car sg))))
      (setq k (1+ k)))
    (sx:node-buses onsheet draw us ue)
    ;; шина PE — одна на уровне sx:vPE: для клемм и для линий ДСУП
    (if (or (sxpr:ups-on s)
            (vl-some '(lambda (d) (or (and (sx:is1 d sx:cXT) (not (sx:heat-shared d))) (sx:dsup-p d))) onsheet))
      (sx:line (if input (+ left 7.0) (+ us 3)) sx:vPE (- ue 1) sx:vPE sx:PE))))
    (strcat "sheet " (itoa (1+ s)))))))

;;; «2P С16А 30мА» -> (полюса номинал утечка)
(defun sx:qf-parts (q / toks p a ma)
  (setq toks (sx:split (sx:s (sx:c q sx:cQFtxt))) p "" a "" ma "")
  (foreach tk toks
    (cond ((wcmatch (strcase tk) "#P") (setq p tk))
          ((= a "") (setq a tk))
          (t (setq ma (if (= ma "") tk (strcat ma " " tk))))))
  (list p a ma))

(defun sx:digits (s / r ch k)
  (setq r "" k 1)
  (while (<= k (strlen s))
    (setq ch (substr s k 1))
    (if (wcmatch ch "#") (setq r (strcat r ch)))
    (setq k (1+ k)))
  r)

;;; аппараты группы: список (код текст) по порядку
;;; One NCH8 contactor with its coil and KNX output occupies I:K.
(defun sx:coil-p (q)
  (= (strcase (sx:s (sx:c q 9))) (strcat (sx:ru '(1050 1052)) " NCH8-20/20")))
;; K = relay/channel@control-breaker. Bare references retain the legacy feed.
(defun sx:coil-ref (q / raw pos)
  (setq raw (sx:s (sx:c q 11)) pos (vl-string-search "@" raw))
  (if pos (substr raw 1 pos) raw))
(defun sx:coil-feed (q rows / raw pos src hits feed)
  (setq raw (sx:s (sx:c q 11)) pos (vl-string-search "@" raw))
  (if (null pos) q
    (progn
      (setq src (substr raw (+ pos 2))
            hits (vl-remove-if-not '(lambda (r) (= src (sx:s (sx:c r sx:cQFown)))) rows))
      (if (and (wcmatch src "QF#*,QFD#*") (/= src (sx:s (sx:c q sx:cQFown)))
               (= (length hits) 1) (setq feed (car hits))
               (member (sx:s (sx:c feed sx:cPh)) '("L1" "L2" "L3")))
        feed))))
(defun sx:coil-check (rows / ids channels modules r id ref pair mod ch g)
  (foreach r rows
    (setq mod (sx:s (sx:c r 13)))
    (if (= (sx:s (sx:c r 12)) "M/R12.16.1") (setq modules (cons mod modules)))
    (if (and (/= mod "") (sx:has r 15))
      (setq channels (cons (strcat mod "/" (sx:s (sx:c r 15))) channels)))
    (if (sx:kma-p r) (setq ids (cons (sx:kma-name r) ids))))
  (foreach r rows
    (if (sx:coil-p r)
      (progn
        (setq id (sx:s (sx:c r 10)) ref (sx:coil-ref r) pair (sx:split (vl-string-translate "/" " " ref))
              mod (car pair) ch (atoi (if (cadr pair) (cadr pair) "")) g (sx:s (sx:c r sx:cQFown)))
        (if (not (sx:coil-feed r rows))
          (sx:node-problem (strcat "NCH8 " id ": invalid control feed " (sx:s (sx:c r 11)))))
        (if (not (and (wcmatch id "KM-#,KM-##,KM-###") (/= (substr id 4 1) "0")
                      (not (member id ids)) (not (member ref channels)) (member mod modules)
                      (<= 1 ch 12) (= ref (strcat mod "/" (itoa ch)))
                      (member (sx:s (sx:c r 22)) (list "L1" "L2" "L3"))
                      (sx:has r 16) (sx:has r 18) (/= g "")
                      (member (sx:s (sx:c r 12)) '("" "-"))
                      (not (or (sx:has r 13) (sx:has r 14) (sx:has r 15)))
                      (= 1 (length (vl-remove-if-not '(lambda (z) (= (sx:s (sx:c z sx:cGrp)) g)) rows)))))
          (sx:node-problem (strcat "NCH8 " id " " ref ": check group, relay output, phase and terminal")))
        (setq ids (cons id ids) channels (cons ref channels))))))
(defun sx:coil-label (x y h label layer width / p data bb len)
  (setq p (sx:pt x y)
        data (list '(0 . "TEXT") (cons 8 layer) (cons 10 p) (cons 11 p)
                   (cons 40 h) (cons 1 label) (cons 7 sx:style) (cons 50 sx:ang)
                   '(72 . 1) '(73 . 2))
        bb (textbox data) len (if bb (- (caadr bb) (caar bb)) 0.0))
  (if (> len width) (setq data (append data (list (cons 41 (/ width len))))))
  (entmake data))

;;; A coil belongs to a physical relay channel from column K. Allocate a free
;;; adjacent slot in the same section without creating an outgoing circuit.
(defun sx:coil-index (rows recs / q ref parts mod k m candidate free d seq)
  (setq sx:coils nil sx:mk-order nil seq 0)
  (foreach q (vl-sort rows '(lambda (a b) (< (sx:i a) (sx:i b))))
    (if (and (sx:has q sx:cQFown) (assoc "MK" (sx:dev-list q)))
      (setq sx:mk-order (cons (cons (sx:i q) (setq seq (1+ seq))) sx:mk-order)))
    (if (sx:coil-p q)
      (progn
        (setq ref (sx:coil-ref q) parts (sx:split (vl-string-translate "/" " " ref))
              mod (car parts) free nil)
        (foreach d (vl-sort rows '(lambda (a b) (< (sx:i a) (sx:i b))))
          (if (and (not free) (= (sx:s (sx:c d sx:cMod)) mod) (sx:c d sx:cCh)
                   (setq candidate (assoc (1+ (sx:i d)) recs))
                   (= (sx:ld-sheet d) (sx:ld-sheet candidate))
                   (not (sx:content-p candidate)) (not (sx:has candidate sx:cLine))
                   (not (sxpr:at (sx:i candidate))) (not (assoc (sx:i d) sx:coils)))
            (setq free d)))
        (if free (setq sx:coils (cons (list (sx:i free) (sx:u candidate) q (cadr parts) (sx:coil-feed q rows)) sx:coils))
          (sx:node-problem (strcat "No free adjacent relay position: " ref)))))))
(defun sx:coil-draw (q u top / id ref y)
  (setq id (sx:s (sx:c q 10)) ref (sx:coil-ref q) y (- top 9.94))
  (sx:line u top u y sx:L)
  (sx:insv "SX_KM" u y 1.0 0.0 (list "") sx:BL)
  (sx:coil-label (- u 6.7) (- y 2.6) 2.4 id sx:T 7.6)
  (sx:coil-label (- u 6.7) (- y 6.3) 2.1 (strcat "2P 20" (chr 1040)) sx:T 7.3)
  (sx:coil-label (+ u 5.3) (- y 3.5) 2.3 ref sx:KNX 8.2)
  (- y 10.0))
(defun sx:coil-out (item / x q id feed src bot)
  (setq x (cadr item) q (nth 2 item) id (sx:s (sx:c q 10)) feed (nth 4 item)
        src (sx:s (sx:c feed sx:cQFown)) bot (- sx:vChBase 15.0358))
  (sx:ins "SX_CH" x sx:vChBase (list (cons "CH" (nth 3 item))) sx:BL)
  (sx:insv sx:bCoil x bot 1.0 0.0 (list id) sx:BL)
  (sx:line x 166.0 x sx:vIN0 sx:L)
  (sx:line (- x 1.0) 165.2 x 163.6 sx:L)
  (sx:line (+ x 1.0) 165.2 x 163.6 sx:L)
  (sx:coil-label x 168.0 2.2 (strcat (sx:s (sx:c feed sx:cPh)) " " src) sx:T 13.0)
  (sx:line x bot x (- bot 1.0) sx:LN)
  (sx:line x (- bot 1.0) (+ x 2.7) (- bot 1.0) sx:LN)
  (sx:coil-label x (- bot 3.1) 2.1 (strcat "N " src) sx:T 13.0))

(defun sx:da-ref (q)
  (if (and (= "MK" (sx:s (sx:c q sx:cDevC1))) (wcmatch (sx:s (sx:c q 10)) "DA.#,DA.##")
           (not (sx:has q 11)) (not (sx:has q 13))) (sx:s (sx:c q 10))))
(defun sx:da-wire (u ref / x)
  (setq x (- u 5.0))
  (sx:line x 144.0 x 123.0 sx:KNX)
  (sx:line x 123.0 (+ x 2.0) 121.0 sx:KNX)
  (sx:line (+ x 2.0) 121.0 u 121.0 sx:KNX)
  (sx:dot x sx:vXTtop sx:KNX)
  (sx:dot x sx:vXTN sx:KNX)
  (sx:ticks x 136.5 2 sx:KNX)
  (sx:line (- x 1.0) 143.3 x 141.5 sx:KNX)
  (sx:line (+ x 1.0) 143.3 x 141.5 sx:KNX)
  (sx:coil-label x 146.3 2.1 ref sx:KNX 8.0)
  (sx:textr (- x 1.0) 131.7 1.8 "DA" sx:KNX 90.0))
(defun sx:dev-list (q / k res code)
  (cond ((sx:coil-p q) (list (list "KM" (sx:s (sx:c q 10)))))
        ((sx:da-ref q) (list (list "MK" (sx:s (sx:c q 9)))))
        (T
  (setq k 0 res '())
  (repeat 3
    (setq code (sx:s (sx:c q (+ sx:cDevC1 k))))
    ;; KMA — узел КМ (АПС): не аппарат под автоматом, его рисует sx:draw-kma
    (if (not (member code '("" "KMA"))) (setq res (append res (list (list code (sx:s (sx:c q (+ sx:cDev1 k))))))))
    (setq k (1+ k)))
  res)))

(defun sx:dev-spec (code) (cond ((assoc code sx:devs)) (t (assoc "X" sx:devs))))

;;; аппарат(ы) после автомата. side = T: БП/трансформатор сбоку справа (как QF46 в DWG),
;;; иначе — друг под другом под автоматом.
(defun sx:mk-number (row)
  (sx:gost (strcat (sx:ru '(8470)) (itoa (cdr (assoc (sx:i row) sx:mk-order))))))
;;; Вертикальные надписи по центру между выводами. Учитываем угол листа.
(defun sx:mk-label (x y txt / pt box len)
  (setq pt (sx:pt x y)
        box (textbox (list '(0 . "TEXT") (cons 1 txt) '(40 . 2.5) (cons 7 sx:style)))
        len (if box (- (caadr box) (caar box)) (* 2.0 (strlen txt))))
  (list (cons 1 txt) (cons 7 sx:style) '(40 . 2.5) (cons 41 (min 1.0 (/ 8.7 (max len 0.1))))
        (cons 50 (+ sx:ang (/ pi 2.0))) (cons 10 pt) (cons 11 pt) '(72 . 1)))
(defun sx:mk-labels (ins x top num / mid a ed pair)
  (setq mid (- top 4.5))
  (if (and (= 1 (cdr (assoc 66 (entget ins)))) (setq a (entnext ins))
           (= "ATTRIB" (cdr (assoc 0 (setq ed (entget a))))))
    (progn
      (foreach pair (cons '(74 . 2) (sx:mk-label (+ x 9.8) mid num))
        (if (assoc (car pair) ed)
          (setq ed (subst pair (assoc (car pair) ed) ed))
          (setq ed (append ed (list pair)))))
      (entmod ed) (entupd ins))
    (entmake (append (list '(0 . "TEXT") (cons 8 sx:T) '(73 . 2)) (sx:mk-label (+ x 9.8) mid num))))
  (entmake (append (list '(0 . "TEXT") (cons 8 sx:T) '(73 . 2))
                   (sx:mk-label (+ x 6.5) mid (strcat (sx:ru '(1052 1050)) "-5-1")))))
(defun sx:mk-finish (ob x top num)
  (sx:mk-labels (vlax-vla-object->ename ob) x top num))

(defun sx:dev-ins (dv spec x top / blk toks w v n ob pa)
  (setq blk (nth 1 spec) toks (sx:split (cadr dv)))
  (cond
    ((= (car dv) "T")
     (setq sx:tcount (1+ sx:tcount) w "" v "")
     (foreach tk toks
       (cond ((wcmatch (strcase tk) "*W") (setq w (sx:digits tk)))
             ((wcmatch (strcase tk) "*V") (setq v (sx:digits tk)))))
     (setq n (list (itoa sx:tcount) w v)))
    ((= (car dv) "PS")
     (setq sx:pcount (1+ sx:pcount) n (sx:ps-label (cadr dv) (strcat "PS" (itoa sx:pcount)))))
    ((= (car dv) "PK")
     (setq sx:pcount (1+ sx:pcount) n (list (strcat "PS" (itoa sx:pcount)) (cadr dv))))
    ((= (car dv) "MK")
     (setq n (list (sx:mk-number q))))
    ((= (car dv) "DIM")
     (setq sx:dcount (1+ sx:dcount) n (list (strcat "A" (itoa sx:dcount)) (cadr dv))))
    (t (setq n (list (cadr dv)))))
  (if (not (sx:blk-p blk))
    (setq blk (cdr (assoc blk (list (cons sx:bT "SX_T") (cons sx:bPS "SX_PS") (cons sx:bMK "SX_MK51")
                                    (cons "SX_KM" "SX_KM") (cons "SX_DEV" "SX_DEV"))))))
  (if (and (= blk "SX_PSB") (sx:ld-source-p q)) (setq blk "SX_PSB104"))
  (setq ob (sx:insv blk x (if (nth 3 spec) top (- top (nth 4 spec))) (nth 2 spec) 0.0 n sx:BL))
  (if (= (car dv) "MK") (sx:mk-finish ob x top (car n)))
  (if (and (member blk '("SX_PSB" "SX_PSB104")) (or (sx:ld-ps-p q) (sx:ld-inline-p q)) (= 0 (rem (sx:slot (sx:i q)) *sx-sheet*)))
    (foreach pa (vlax-invoke ob 'GetAttributes)
      (if (= blk "SX_PSB104") (sx:attfit pa 8.4))
      (vla-put-Alignment pa 0)
      (vla-put-InsertionPoint pa (vlax-3d-point (sx:pt (+ x 3.5) (- top (cond ((= "POS" (vla-get-TagString pa)) 5.48) ((= "W" (vla-get-TagString pa)) 9.14) (t 12.91))))))))
  (if (and (member (car dv) '("T" "PS" "PK")) (or (member blk '("SX_PSB" "SX_PSB104")) (not (wcmatch (strcase blk) "SX_*")))) (sx:red ob))
  ob)

;;; v3.28: подпись блока питания из ячейки аппарата (I-K) листа «Однолинейка». Возвращает (POS W V).
;;;   «БП 150W 24V»          -> PS1 / 150 W / 24 V   (номер PS по порядку в щите)
;;;   «БП G2 150Вт 24В»      -> G2 / 150 W / 24 V   (свой номер: буквы + цифры)
;;;   «БП PS1|150 W|24 V DC»  -> строки как есть, через «|» (первое слово «БП» отбрасывается)
(defun sx:ps-num (tk / k ch r)
  (setq r "" k 1)
  (while (and (<= k (strlen tk)) (wcmatch (setq ch (substr tk k 1)) "#,`.,`,"))
    (setq r (strcat r (if (= ch ",") "." ch)) k (1+ k)))
  r)
(defun sx:ps-label (s auto / bp toks pos w v parts k)
  (setq s (sx:s s) bp (substr s 1 2))
  (if (member bp (list (sx:ru '(1041 1055)) (sx:ru '(1073 1087)) (sx:ru '(1041 1087)))) ; БП бп Бп
    (setq s (vl-string-trim " " (substr s 3))))
  (if (vl-string-search "|" s)
    (progn
      (setq parts '())
      (while (setq k (vl-string-search "|" s))
        (setq parts (cons (vl-string-trim " " (substr s 1 k)) parts) s (substr s (+ k 2))))
      (setq parts (reverse (cons (vl-string-trim " " s) parts)))
      (list (if (/= (car parts) "") (car parts) auto) (cond ((cadr parts)) ("")) (cond ((caddr parts)) (""))))
    (progn
      (setq pos auto w "" v "" toks (sx:split s))
      (foreach tk toks
        (cond ((and (wcmatch tk "@*#") (not (wcmatch tk "#*"))) (setq pos tk))
              ;; мощность: 150W / 150w / 150Вт / 150ВТ / 150вт
              ((and (wcmatch tk "#*") (wcmatch tk (strcat "*W,*w,*" (sx:ru '(1042 1090)) ",*" (sx:ru '(1042 1058))
                                                         ",*" (sx:ru '(1074 1090)))))
               (setq w (strcat (sx:ps-num tk) " W")))
              ;; напряжение: 24V / 24v / 24В / 24в
              ((and (wcmatch tk "#*") (wcmatch tk (strcat "*V,*v,*" (sx:ru '(1042)) ",*" (sx:ru '(1074)))))
               (setq v (strcat (sx:ps-num tk) " V")))))
      (list pos w v))))

(defun sx:phase-in (q u vIns / n upper lower mid)
  (setq n (if (sx:kma-p q) 1 (sx:nph q))
        upper (- (sx:bus-n q) 0.6)
        lower (+ (- vIns sx:vQFcontact) 0.9)
        mid (- upper (if (= n 3) 3.4 2.15)))
  (if (>= (- upper lower) (if (= n 3) 6.4 3.9))
    (sx:ticks u mid n sx:L)
    (sx:log (strcat "SX phase: short QF lead, check " (sx:rowinfo q)))))
(defun sx:draw-qf (q u side nbyp / devs H top parts vIns busL ob name spec r xs xd vTop)
  (setq devs (sx:dev-list q) H 0.0)
  (foreach dv devs (setq H (+ H (nth 4 (sx:dev-spec (car dv))))))
  (setq busL (sx:bus-y q)
        parts (sx:qf-parts q)
        name (sx:s (sx:c q sx:cQFown)))
  (if (and side devs (> (- (sx:bus-n q) 3.0) (+ sx:vSideRet sx:sideLead H)))
    (setq vIns (+ sx:vSideB sx:qfBody))
    ;; аппараты под автоматом: автомат на своём уровне, аппараты — в свободное место до клеммы;
    ;; поднять автомат только на то, что не поместилось (у групп с модулем места нет — как раньше)
    (setq side nil vIns (cond
      ((sx:ld-source-p q) (+ sx:vXTtop 28.09 H sx:vQFlen))
      ((or (sx:ld-ps-p q) (sx:ld-inline-p q)) (+ sx:vQFins 14.5))
      (sx:gHasCh (+ sx:vQFins H)) (t (+ sx:vQFins (max 0.0 (- H sx:devRoom)))))))
  ;; автомат: точка подключения блока — ровно на шину
  (if (sx:blk-p sx:bQF)
    (progn
      (setq ob (sx:insv sx:bQF u vIns 1.0 0.0 (list (sx:digits name) (nth 0 parts) (nth 1 parts) (nth 2 parts)) sx:BL))
      ;; Обычные отходящие автоматы — ваш вид QF_L+N, включая 3P.
      ;; v3.28: автомат на канал модуля (N идёт отдельной линией в обход модуля) — вид QF; с УЗО — QFD.
      (sx:dynset ob sx:pVis (cond ((sx:is1 q sx:cRcd) "QFD") (nbyp "QF") (t "QF_L+N")))
      (setq r (sx:qf-align ob (cadr (sx:pt u busL))))
      (cond ((= r T) nil)
            ((sx:fit ob sx:pDist 1 (cadr (sx:pt u busL))) nil)
            ((numberp r) (sx:line u busL u (- r (cadr sx:P0)) sx:L))
            (t (sx:line u busL u (- vIns sx:vQFcontact) sx:L))))
    (progn
      (sx:insv "SX_QF" u vIns 1.0 0.0 (list (sx:digits name) (nth 0 parts) (nth 1 parts) (nth 2 parts)) sx:BL)
      (sx:line u busL u (- vIns sx:vQFcontact) sx:L)))
  (if (and (sx:node-of q) (< (sx:level-n-gap (sx:node-depth q)) 5.0) (or (not nbyp) (sx:is1 q sx:cRcd)))
    (sx:line (+ u 2.5) (sx:bus-n q) (+ u 2.5) (- busL 5.0) sx:LN))
  ;; Phase notation belongs on the supply side, below N and clear of QF text.
  (sx:phase-in q u vIns)
  (sx:draw-aux q u (- vIns 40.2))
  (if side
    ;; сбоку: низ автомата -> вправо -> вверх -> аппараты сверху вниз -> возврат к столбцу -> вниз на вход
    (progn
      (setq xs (+ u sx:sideX1) xd (+ u sx:sideX2) vTop (+ sx:vSideRet sx:sideLead H) top vTop)
      (sx:line u sx:vSideB xs sx:vSideB sx:L)
      (sx:line xs sx:vSideB xs vTop sx:L)
      (sx:line xs vTop xd vTop sx:L)
      (foreach dv devs
        (setq spec (sx:dev-spec (car dv)))
        (sx:dev-ins dv spec xd top)
        (setq top (- top (nth 4 spec))))
    
      (sx:line xd top xd sx:vSideRet sx:L)
      (sx:line xd sx:vSideRet u sx:vSideRet sx:L)
      (sx:line u sx:vSideRet u sx:vIN0 sx:L))
    ;; под автоматом
    (progn
      (setq top (- vIns sx:vQFlen))
      (if (sx:coil-p q)
        (setq top (sx:coil-draw q u top))
        (foreach dv devs
          (setq spec (sx:dev-spec (car dv)))
          (sx:dev-ins dv spec u top)
          (setq top (- top (nth 4 spec)))))
      ;; низ последнего аппарата — отсюда спуск к клемме / УГО
      (setq sx:qflow (cons (cons u (min sx:vComb top)) sx:qflow)))))

;;; ---------------------------------------------------------------- узел КМ (АПС), patch_km.py
;;; Строка-место: E «авто», I «КМ АПС» (BH = KMA). Место узла — автомат цепи управления, +1 — размыкающий
;;; контакт реле АПС (в строке УГО), +2 — катушка КМ. Силовой контакт — между +2 и +3: от основной шины
;;; к второй шине «L1,L2,L3 (KM-n)»; на ней линии с D = KM-n (CE узла).
(setq sx:kmLoop 68.0 sx:kmCoilB 173.0 sx:kmCoilT 177.0)
(defun sx:kma-p (d) (= (sx:s (sx:c d sx:cDevC1)) "KMA"))
(defun sx:kma-name (d) (sx:s (sx:c d sx:cKM)))
(defun sx:kma-x (d) (+ (sx:u d) (* 2.5 *sx-step*)))   ; силовой контакт
(defun sx:kma-find (name lst)
  (if (/= name "") (car (vl-remove-if-not '(lambda (d) (and (sx:kma-p d) (= (sx:kma-name d) name))) lst))))

(defun sx:draw-kma (q / u1 u2 u3 xk lo nm vm)
  (setq u1 (sx:u q) u2 (+ u1 *sx-step*) u3 (+ u1 (* 2 *sx-step*)) xk (sx:kma-x q)
        lo (sx:qf-low u1) nm (sx:kma-name q) vm (/ (+ sx:kmCoilB sx:kmCoilT) 2.0))
  ;; цепь управления: автомат -> клемма -> вниз в строку УГО -> контакт реле АПС -> клемма -> катушка
  (sx:line u1 lo u1 sx:kmLoop sx:L)
  ;; QF tick already drawn on its incoming line.
  (sx:hline u1 (- u2 3.0) sx:kmLoop sx:L)
  ;; размыкающий контакт (ГОСТ 2.755), горизонтально: неподвижный упор справа, нож под ним
  (sx:line (+ u2 3.0) sx:kmLoop (+ u2 3.0) (- sx:kmLoop 2.0) sx:L)
  (sx:line (- u2 3.0) sx:kmLoop (+ u2 3.6) (- sx:kmLoop 2.0) sx:L)
  (sx:hline (+ u2 3.0) u3 sx:kmLoop sx:L)
  (sx:line u3 sx:kmLoop u3 sx:kmCoilB sx:L)
  (foreach x (list u1 u3) (sx:insv "SX_XTC" x sx:vXTtop 1.0 0.0 (list "XT") sx:BL))
  ;; катушка: A1 снизу, A2 сверху -> N основной шины
  (sx:rect (- u3 4.0) sx:kmCoilB (+ u3 4.0) sx:kmCoilT sx:L)
  (sx:text-fit (- u3 3.4) (+ sx:kmCoilB 1.0) 2.0 nm sx:T 6.8)
  (sx:text (+ u3 0.6) (- sx:kmCoilB 2.4) 1.8 "A1" sx:T)
  (sx:text (+ u3 0.6) (+ sx:kmCoilT 0.6) 1.8 "A2" sx:T)
  (sx:line u3 sx:kmCoilT u3 sx:vBusN sx:LN)
  (sx:dot u3 sx:vBusN sx:LN)
  ;; силовой контакт: основная шина -> шина KM-n; N — рядом, без разрыва
  (sx:dot xk sx:vBusL sx:L)
  (sx:line xk sx:vBusL xk (+ sx:vBus2L 10.0) sx:L)
  (sx:insv "SX_KM" xk (+ sx:vBus2L 10.0) 1.0 0.0 (list "") sx:BL)
  (sx:text (+ xk 1.2) (+ sx:vBusN 1.0) 2.0 nm sx:T)
  (if sx:ref-profile
    (progn
      (sx:dot (- xk 5.4) sx:vBusN sx:LN)
      (sx:line (- xk 5.4) sx:vBusN (- xk 5.4) sx:vBus2N sx:LN)
      (sx:line (- xk 5.4) sx:vBus2N xk sx:vBus2N sx:LN)
      (sx:dot xk sx:vBus2N sx:LN))
    (progn
      (sx:line (+ xk 2.5) sx:vBusN (+ xk 2.5) sx:vBus2N sx:LN)
      (sx:dot (+ xk 2.5) sx:vBusN sx:LN)
      (sx:dot (+ xk 2.5) sx:vBus2N sx:LN)))
  ;; механическая связь катушки и контакта
  (sx:line (+ u3 4.0) vm (- xk 1.5) vm sx:LN)
  (sx:line (- xk 1.5) vm (- xk 1.5) (+ sx:vBus2L 5.0) sx:LN))

;;; ---------------------------------------------------------------- узлы каскада (программа «Объект»), v3.25
;;; Файл <книга>.nodes.txt — на этом ПК (sx:local, v3.28), пишет программа «Объект» (6_Программа, вкладка щита «Структура»).
;;; Строки — формы LISP, тексты — коды символов (sx:ru):
;;;   (NODE щит id вид обозн текст родитель уровень фаз)   вид: QF / RCD / RCBO / QS
;;;   (LINE щит линия корень)                              линия под узлом верхнего уровня
;;; Линии узла встают на его шину (как вторая шина: D = имя узла, BE = 1). Шина узла — от его аппарата
;;; (полшага левее первой линии) до последней линии. Аппарат — между основной шиной и шиной узла.
;;;   (BRANCH щит линия узел) — непосредственный узел для многоуровневой схемы.
(setq sx:nodes nil sx:nodeLines nil)
(defun sx:nodes-file ( / o)
  (if (setq o (sx:beside ".nodes.txt")) (sx:local-read o)))
(defun sx:nodes-read (panel / f fh ln x direct)
  (setq sx:nodes nil sx:nodeLines nil sx:nodeRev nil)
  (if (and (setq f (sx:nodes-file)) (findfile f) (setq fh (open f "r")))
    (progn
      (while (setq ln (read-line fh))
        (if (= (substr ln 1 1) "(")
          (progn
            (setq x (vl-catch-all-apply 'read (list ln)))
            (if (and (not (vl-catch-all-error-p x)) (listp x))
              (cond
                ((and (= (car x) 'NODE) (= (sx:ru (nth 1 x)) panel))
                 ;; (id вид обозн текст родитель уровень фаз)
                 (setq sx:nodes (cons (list (sx:ru (nth 2 x)) (nth 3 x) (sx:ru (nth 4 x)) (sx:ru (nth 5 x))
                                            (sx:ru (nth 6 x)) (nth 7 x) (nth 8 x)) sx:nodes)))
                ((and (= (car x) 'LINE) (= (sx:ru (nth 1 x)) panel))
                 (setq sx:nodeLines (cons (cons (strcase (sx:ru (nth 2 x))) (sx:ru (nth 3 x))) sx:nodeLines)))
                ((and (= (car x) 'BRANCH) (= (sx:ru (nth 1 x)) panel))
                 (setq direct (cons (cons (strcase (sx:ru (nth 2 x))) (sx:ru (nth 3 x))) direct)))
                ;; v3.26: (REV щит "отпечаток") — в отметку построения
                ((and (= (car x) 'REV) (= (sx:ru (nth 1 x)) panel) (= (type (nth 2 x)) 'STR))
                 (setq sx:nodeRev (nth 2 x))))))))
      (close fh)))
  (foreach p direct (setq sx:nodeLines (cons p (vl-remove-if '(lambda (a) (= (car a) (car p))) sx:nodeLines))))
  (sx:log (strcat "nodes=" (itoa (length sx:nodes)) " node lines=" (itoa (length sx:nodeLines)))))
(defun sx:node-find (name) (if (and name (/= name "")) (assoc name sx:nodes)))
;;; В книге строка на узел. Excel имеет приоритет только при наличии строк выбранного щита.
(defun sx:clean (value) (vl-string-trim " \t\r\n" (sx:s value)))
(defun sx:node-kind (name)
  (cdr (assoc (strcase (sx:clean name))
      (list (cons (sx:ru '(1059 1047 1054)) "RCD") (cons (sx:ru '(1040 1042 1044 1058)) "RCBO") (cons (sx:ru '(1044 1048 1060 1040 1042 1058 1054 1052 1040 1058)) "RCBO")
            (cons (sx:ru '(1040 1042 1058 1054 1052 1040 1058)) "QF") (cons (sx:ru '(1056 1059 1041 1048 1051 1068 1053 1048 1050)) "QS")
            '("QS" . "QS") '("RCBO" . "RCBO") '("QF" . "QF") '("RCD" . "RCD")))))
(defun sx:line-list (s / i id items)
  (setq s (vl-string-translate ",\n\r" ";;;" (strcat (sx:s s) ";")))
  (while (setq i (vl-string-search ";" s))
    (setq id (strcase (sx:clean (substr s 1 i))) s (substr s (+ i 2)))
    (if (/= id "") (setq items (cons id items))))
  (reverse items))
(defun sx:panel-rows (panel sheetname / sh rg rows)
  (if (setq sh (cdr (assoc sheetname sx:sheets)))
    (progn
      (setq rg (vlax-get-property sh 'Range "A2:H1000")
            rows (vlax-safearray->list (vlax-variant-value (vlax-get-property rg 'Value2))))
      (sx:rel rg)
      (vl-remove-if-not '(lambda (row) (= (sx:clean (car row)) panel))
                        (mapcar '(lambda (row) (mapcar 'sx:v row)) rows)))))
;;; Вспомогательные контакты. Строка листа «Доп_контакты» относится к месту автомата.
;;; Никаких изменений в исходных столбцах. Артикул и ширина нужны для спецификации и компоновки.
(defun sx:aux-kind (name / v)
  (setq v (strcase (sx:clean name)))
  (cond ((member v (list "NO" (sx:ru '(1053 1054)))) "NO")
        ((member v (list "NC" (sx:ru '(1053 1047)))) "NC")
        ((member v (list "CO" "SPDT" (sx:ru '(1055 1045 1056 1045 1050 1051 1070 1063 1040 1070 1065 1048 1049)) (sx:ru '(1055 1045 1056 1045 1050 1048 1044 1053 1054 1049)))) "CO")))
(defun sx:aux-bind (rows recs / row place kind name pins line d ref idx old ent)
  (setq sx:aux nil)
  (foreach row rows
    (setq place (sx:n (nth 1 row)) kind (sx:aux-kind (nth 2 row))
          name (sx:clean (nth 3 row)) pins (sx:clean (nth 4 row))
          line (strcase (sx:clean (nth 7 row))) idx (1- (fix place))
          d (assoc idx recs) old (assoc idx sx:aux)
          ref (strcat (sx:ru '(1044 1086 1087 95 1082 1086 1085 1090 1072 1082 1090 1099 44 32 1084 1077 1089 1090 1086 32)) (sx:clean (nth 1 row)) ". "))
    (cond
      ((or (< place 1) (/= place (fix place)) (not d) (not (sx:is1 d sx:cDraw)) (not (sx:has d sx:cQFown)))
       (sx:node-problem (strcat ref (sx:ru '(1053 1077 32 1085 1072 1081 1076 1077 1085 32 1072 1074 1090 1086 1084 1072 1090 46 32 1055 1088 1086 1074 1077 1088 1100 1090 1077 32 1089 1090 1086 1083 1073 1077 1094 32 66 46)))))
      ((or (wcmatch (strcase (sx:clean (sx:c d sx:cQFtxt))) "QS*")
           (wcmatch (strcase (sx:clean (sx:c d sx:cQFown))) "QS*"))
       (sx:node-problem (strcat ref (sx:ru '(1042 1099 1073 1077 1088 1080 1090 1077 32 1072 1074 1090 1086 1084 1072 1090 32 1080 1083 1080 32 1076 1080 1092 1072 1074 1090 1086 1084 1072 1090 46)))))
      ((not kind) (sx:node-problem (strcat ref (sx:ru '(1044 1086 1087 1091 1089 1090 1080 1084 1099 1077 32 1090 1080 1087 1099 32 8212 32 1053 1054 44 32 1053 1047 44 32 1055 1077 1088 1077 1082 1083 1102 1095 1072 1102 1097 1080 1081 46)))))
      ((and (/= line "") (/= line (strcase (sx:clean (sx:c d sx:cLine)))))
       (sx:node-problem (strcat ref (sx:ru '(1053 1086 1084 1077 1088 32 1083 1080 1085 1080 1080 32 1080 1079 32 72 32 1086 1090 1083 1080 1095 1072 1077 1090 1089 1103 32 1086 1090 32 82 46 32)) line)))
      (T
       (if (= name "") (setq name (strcat (sx:s (sx:c d sx:cQFown)) "." (itoa (1+ (length (cdr old)))))))
       (setq ent (list kind name pins))
       (if old
         (setq sx:aux (subst (append old (list ent)) old sx:aux))
         (setq sx:aux (cons (list idx ent) sx:aux)))))))
(defun sx:aux-for (q) (cdr (assoc (sx:i q) sx:aux)))
;;; Короткий штриховой привод отделяет допконтакты от силовой цепи.
(defun sx:dash-link (a b y / x)
  (setq x a)
  (while (< x b) (sx:line x y (min b (+ x 0.8)) y sx:L) (setq x (+ x 1.3))))
(defun sx:aux-symbol (item x y sc / kind dx dy left right top bot xmax)
  (setq kind (car item) dx (* 1.4 sc) dy (* 1.65 sc) left (- x dx) right (+ x dx)
        top (+ y dy) bot (- y dy) xmax (max 4.0 (- (* 0.5 *sx-step*) 3.2)))
  ;; Общий вывод, неподвижная сторона и нож. У переключающего контакта два положения.
  (sx:line x (- bot sc) x bot sx:L)
  (if (= kind "CO")
    (progn (sx:line left (+ top sc) left top sx:L) (sx:line right (+ top sc) right top sx:L)
           (sx:line x bot left top sx:L))
    (progn (sx:line x (+ top sc) x top sx:L)
           (if (= kind "NO")
             (sx:line x bot left top sx:L)
             (progn (sx:line x bot left top sx:L)
                    (sx:line x top (- left (* 0.35 sc)) top sx:L)))))
  (sx:text-fit (- x 3.1) (+ y (* 3.05 sc)) (* 1.65 sc) (nth 1 item) sx:T xmax)
  (sx:text-fit (- x 3.1) (- y (* 4.7 sc)) (* 1.55 sc) (nth 2 item) sx:T xmax))
(defun sx:draw-aux (q u mid / items cnt step sc x y stem hi lo item)
  (if (setq items (sx:aux-for q))
    (progn
      (setq cnt (length items) step (min 10.8 (/ 24.0 cnt)) sc (min 1.0 (/ step 10.0))
            x (+ u 6.25) stem (+ u 2.8) hi (+ mid (* 0.5 (1- cnt) step))
            lo (- mid (* 0.5 (1- cnt) step)) y hi)
      (sx:dash-link (- u 1.55) stem mid)
      (if (> hi lo) (sx:line stem hi stem lo sx:L))
      (foreach item items
        (sx:dash-link stem (- x (* 0.7 sc)) y)
        (sx:aux-symbol item x y sc)
        (setq y (- y step))))))


(defun sx:node-problem (msg)
  (if (not (member msg sx:node-errors)) (setq sx:node-errors (cons msg sx:node-errors))))
(defun sx:parse-nodes (rows / row id parent kind phases label line)
  (setq sx:nodes nil sx:nodeLines nil sx:nodeRev nil)
  (foreach row rows
    (setq id (strcase (sx:clean (nth 1 row))) parent (strcase (sx:clean (nth 5 row)))
          kind (sx:node-kind (nth 2 row)) phases (sx:n (nth 6 row))
          label (sx:clean (nth 3 row)))
    (if (= (sx:clean (nth 6 row)) "") (setq phases 1))
    (cond
      ((or (= id "") (assoc id sx:nodes)) (sx:node-problem (strcat (sx:ru '(1059 1079 1083 1099 95 1089 1093 1077 1084 1099 46 32 1055 1091 1089 1090 1086 1081 32 1080 1083 1080 32 1087 1086 1074 1090 1086 1088 1085 1099 1081 32 73 68 32)) id)))
      ((not kind) (sx:node-problem (strcat id (sx:ru '(32 8212 32 1087 1088 1086 1074 1077 1088 1100 1090 1077 32 1074 1080 1076 32 1072 1087 1087 1072 1088 1072 1090 1072 32 1074 32 1089 1090 1086 1083 1073 1094 1077 32 67 46)))))
      ((not (or (= phases 1) (= phases 3))) (sx:node-problem (strcat id (sx:ru '(32 8212 32 1091 1082 1072 1078 1080 1090 1077 32 49 32 1080 1083 1080 32 51 32 1092 1072 1079 1099 32 1074 32 1089 1090 1086 1083 1073 1094 1077 32 71 46)))))
      (T
       (setq sx:nodes (cons (list id kind (if (= label "") id label) (sx:clean (nth 4 row)) parent 0 (fix phases)) sx:nodes))
       (foreach line (sx:line-list (nth 7 row))
         (if (assoc line sx:nodeLines)
           (sx:node-problem (strcat (sx:ru '(1051 1080 1085 1080 1103 32 1091 1082 1072 1079 1072 1085 1072 32 1076 1074 1072 1078 1076 1099 32 1074 32 1091 1079 1083 1072 1093 32 1089 1093 1077 1084 1099 46 32)) line))
           (setq sx:nodeLines (cons (cons line id) sx:nodeLines))))))))
;;; От непосредственного узла до корня. Цикл и неизвестный ID блокируют обновление до очистки.
(defun sx:node-chain (id / ids node)
  (while (and id (/= id ""))
    (cond ((member id ids) (sx:node-problem (strcat (sx:ru '(1062 1080 1082 1083 32 1074 32 1091 1079 1083 1072 1093 32 1089 1093 1077 1084 1099 46 32)) id)) (setq id nil))
          ((not (setq node (sx:node-find id))) (sx:node-problem (strcat (sx:ru '(1053 1077 32 1085 1072 1081 1076 1077 1085 32 1091 1079 1077 1083 32 1089 1093 1077 1084 1099 46 32)) id)) (setq id nil))
          (T (setq ids (cons id ids) id (nth 4 node)))))
  (reverse ids))
(defun sx:node-levels ( / depth nd new)
  (setq sx:depth 0)
  (foreach nd sx:nodes
    (setq depth (length (sx:node-chain (car nd)))
          new (cons (append (sx:head nd 5) (list depth (nth 6 nd))) new)
          sx:depth (max sx:depth depth)))
  (setq sx:nodes (reverse new)))
(defun sx:node-of (d)
  (cond ((cdr (assoc (strcase (sx:clean (sx:c d sx:cLine))) sx:nodeLines)))
        ((sx:has d sx:cQFown) (cdr (assoc (sx:s (sx:c d sx:cQFown)) sx:node-groups)))))
(defun sx:node-bind (recs / pair d k id other lines)
  (setq sx:node-groups nil)
  (sx:node-levels)
  (foreach d recs
    (if (and (sx:is1 d sx:cDraw) (sx:has d sx:cLine))
      (progn
        (setq lines (cons (strcase (sx:clean (sx:c d sx:cLine))) lines)
              id (cdr (assoc (car lines) sx:nodeLines))
              k (sx:s (sx:c d sx:cGrp)))
        (if (and id (/= k ""))
          (cond ((not (setq other (assoc k sx:node-groups))) (setq sx:node-groups (cons (cons k id) sx:node-groups)))
                ((/= id (cdr other)) (sx:node-problem (strcat (sx:ru '(1054 1076 1080 1085 32 1072 1074 1090 1086 1084 1072 1090 32 1085 1072 1079 1085 1072 1095 1077 1085 32 1088 1072 1079 1085 1099 1084 32 1091 1079 1083 1072 1084 46 32)) k))))))))
  (foreach pair sx:nodeLines
    (sx:node-chain (cdr pair))
    (if (not (member (car pair) lines)) (sx:node-problem (strcat (sx:ru '(1053 1077 1090 32 1083 1080 1085 1080 1080 32 1091 1079 1083 1072 32 1074 32 1089 1093 1077 1084 1077 46 32)) (car pair)))))
  (foreach d recs
    (if (and (sx:is1 d sx:cDraw) (sx:has d sx:cQFown) (setq id (sx:node-of d))
             (or (sx:feed-p d) (sx:kma-p d) (and (sx:is1 d sx:cBus2) (/= (sx:s (sx:c d sx:cBusName)) id))))
      (sx:node-problem (strcat (sx:ru '(1055 1088 1086 1074 1077 1088 1100 1090 1077 32 1085 1072 1079 1085 1072 1095 1077 1085 1080 1077 32 1074 1090 1086 1088 1086 1081 32 1096 1080 1085 1099 46 32)) (sx:s (sx:c d sx:cQFown))))))
  (sx:nodes-apply recs))
(defun sx:node-depth (d / nd)
  (if (setq nd (sx:node-find (sx:node-of d))) (nth 5 nd) (if (sx:is1 d sx:cBus2) 1 0)))
(defun sx:level-pitch () (min (- sx:vBusL sx:vBus2L) (/ 16.0 (max 1 (if sx:depth sx:depth 1)))))
(defun sx:level-n-gap (level)
  (if (or (= level 0) (= level sx:depth)) 5.0 (min 5.0 (* 0.54 (sx:level-pitch)))))
(defun sx:level-y (level) (- sx:vBusL (* level (sx:level-pitch))))
(defun sx:bus-y (d)
  (if (sx:node-of d) (sx:level-y (sx:node-depth d)) (if (sx:is1 d sx:cBus2) sx:vBus2L sx:vBusL)))
(defun sx:bus-n (d) (- (sx:bus-y d) (if (sx:node-of d) (sx:level-n-gap (sx:node-depth d)) 5.0)))
(defun sx:node-span (id lst / us)
  (setq us (mapcar 'sx:u (vl-remove-if-not '(lambda (d) (member id (sx:node-chain (sx:node-of d)))) lst)))
  (if us (list (apply 'min us) (apply 'max us))))
(defun sx:node-check-order (draw / nd sp d)
  (foreach nd sx:nodes
    (if (setq sp (sx:node-span (car nd) draw))
      (foreach d draw
        (if (and (< (car sp) (sx:u d) (cadr sp)) (sx:has d sx:cQFown)
                 (not (member (car nd) (sx:node-chain (sx:node-of d)))))
          (sx:node-problem (strcat (car nd) (sx:ru '(32 8212 32 1084 1077 1078 1076 1091 32 1083 1080 1085 1080 1103 1084 1080 32 1091 1079 1083 1072 32 1089 1090 1086 1080 1090 32 1095 1091 1078 1086 1081 32 1072 1074 1090 1086 1084 1072 1090 46 32)) (sx:s (sx:c d sx:cQFown))))))
      (sx:node-problem (strcat (car nd) (sx:ru '(32 8212 32 1085 1077 1090 32 1083 1080 1085 1080 1081 46 32 1054 1073 1085 1086 1074 1080 1090 1077 32 1089 1090 1088 1091 1082 1090 1091 1088 1091 32 1091 1079 1083 1086 1074 46)))))))
;;; У каждого уровня свои шины L и N. На следующем листе продолжаем шину без повторного аппарата.
(defun sx:node-buses (onsheet draw us ue / nd sp full x endx level y n prev more tag)
  (foreach nd sx:nodes
    (if (setq sp (sx:node-span (car nd) onsheet))
      (progn
        (setq full (sx:node-span (car nd) draw) prev (< (car full) (car sp)) more (> (cadr full) (cadr sp))
              x (max (+ us 5.0) (- (car sp) (* 0.5 *sx-step*)))
              endx (min (- ue 2.0) (+ (cadr sp) (* 0.5 *sx-step*) -1.5))
              level (nth 5 nd) y (sx:level-y level) n (- y (sx:level-n-gap level))
              tag (strcat (if (= (nth 6 nd) 3) "L1,L2,L3" "L") " (" (car nd) ")"))
        (if more (setq endx (- ue 2.0)))
        (sx:line x y endx y sx:L)
        (sx:line (+ x 2.5) n endx n sx:LN)
        (if prev
          (progn (sx:arr (+ x 2.0) y 1 sx:L) (sx:arr (+ x 4.5) n 1 sx:LN))
          (sx:draw-node nd x (sx:level-y (1- level)) y (- endx x) (sx:level-n-gap (1- level)) (sx:level-n-gap level)))
        (if more (progn (sx:arr endx y 1 sx:L) (sx:arr endx n 1 sx:LN)))
        (sx:text-fit (+ (car sp) 1.35) (+ y 0.55) 1.55 tag sx:T (min (- *sx-step* 2.5) (- endx (car sp) 1.9)))))))

;;; запись с новым значением столбца col
(defun sx:setc (rec col val / k)
  (setq k 0)
  (append (list (car rec) (cadr rec) (mapcar '(lambda (v) (setq k (1+ k)) (if (= k col) val v)) (caddr rec)))
          (cdddr rec)))
;;; линии под узлом -> на шину узла
(defun sx:nodes-apply (lst / nd)
  (mapcar '(lambda (d) (if (setq nd (sx:node-of d)) (sx:setc (sx:setc d sx:cBusName nd) sx:cBus2 1) d)) lst))
;;; ---------------------------------------------------------------- отметка построения (программа «Объект»), v3.26
;;; Файл <книга>.drawn.txt — на этом ПК (sx:local, v3.28; старый рядом с книгой — только чтение). Строка на (щит, чертёж) — последнее полное построение (SXDRAW / SXUPDATE):
;;;   (DRAWN щит dwg "время книги" "отпечаток узлов" "время построения" сохранена)   тексты — коды символов
;;; Время книги — дата изменения файла книги. Программа сверяет отметку с книгой: «однолинейка устарела».
;;; SXUPDSEL / SXUPDSHEET и построение с ошибками отметку не меняют.
(setq sx:nodeRev nil sx:wbsaved T)
(defun sx:p2 (n) (if (< n 10) (strcat "0" (itoa n)) (itoa n)))
(defun sx:ftime (path / tm)
  (if (and path (setq tm (vl-file-systime path)))
    (strcat (itoa (nth 0 tm)) "-" (sx:p2 (nth 1 tm)) "-" (sx:p2 (nth 3 tm)) " "
            (sx:p2 (nth 4 tm)) ":" (sx:p2 (nth 5 tm)) ":" (sx:p2 (nth 6 tm)))
    ""))
;;; книга в Excel сохранена? Открыта самой SXDRAW — да (взята с диска)
(defun sx:wb-saved ( / v)
  (cond ((null sx:wb) T)
        ((member sx:wb sx:wb-opened) T)
        (T (setq v (vl-catch-all-apply 'vlax-get-property (list sx:wb 'Saved)))
           (or (vl-catch-all-error-p v) (/= v :vlax-false)))))
(defun sx:stamp-file ( / o)
  (if (setq o (sx:beside ".drawn.txt")) (sx:local o T)))
(defun sx:stamp (panel / f fh ln x keep me)
  (setq me (list 'DRAWN (vl-string->list panel)
                 (vl-string->list (strcat (getvar "DWGPREFIX") (getvar "DWGNAME")))
                 (sx:ftime sx:path) (if sx:nodeRev sx:nodeRev "-")
                 (menucmd "M=$(edtime,$(getvar,date),YYYY-MO-DD HH:MM:SS)")
                 (if sx:wbsaved T nil)))
  (if (and (setq f (sx:stamp-file)) (setq ln (sx:local-read (sx:beside ".drawn.txt")))
           (findfile ln) (setq fh (open ln "r")))
    (progn
      (while (setq ln (read-line fh))
        (if (= (substr ln 1 1) "(")
          (progn
            (setq x (vl-catch-all-apply 'read (list ln)))
            (if (and (not (vl-catch-all-error-p x)) (listp x) (= (car x) 'DRAWN)
                     (not (and (equal (nth 1 x) (nth 1 me)) (equal (nth 2 x) (nth 2 me)))))
              (setq keep (cons ln keep))))))
      (close fh)))
  (setq keep (reverse keep))
  (while (> (length keep) 300) (setq keep (cdr keep)))
  (if (and f (setq fh (open f "w")))
    (progn
      (write-line ";; odn drawn v1 - SXDRAW stamps for program Objekt (6_Programma). One line per panel and DWG." fh)
      (foreach s keep (write-line s fh))
      (write-line (vl-prin1-to-string me) fh)
      (close fh)
      (sx:log (strcat "stamp: " f " book=" (nth 3 me) " nodes=" (nth 4 me) " saved=" (sx:str (nth 6 me)))))
    (sx:log "stamp: file not written")))
;;; аппарат узла (ГОСТ 2.755 / 2.710): нож; автомат — крест у неподвижного контакта; УЗО — датчик тока на L и N
(defun sx:draw-node (nd x upper lower span up-n low-n / kind y1 y2 sx:vBusL sx:vBusN sx:vBus2L sx:vBus2N sx:ndSenB sx:ndSenT)
  (setq kind (nth 1 nd) y1 (- upper (min 1.45 (* 0.16 (- upper lower))))
        y2 (- upper (* 0.61 (- upper lower)))
        sx:vBusL upper sx:vBusN (- upper up-n) sx:vBus2L lower sx:vBus2N (- lower low-n)
        sx:ndSenB (+ lower (* 0.09 (- upper lower))) sx:ndSenT (+ lower (* 0.24 (- upper lower))))
  (sx:dot x sx:vBusL sx:L)
  (sx:line x sx:vBusL x y1 sx:L)
  (sx:line x y2 (- x 2.6) (- y1 0.4) sx:L)
  (sx:line x y2 x sx:vBus2L sx:L)
  (if (member kind '("QF" "RCBO"))
    (progn (sx:line (- x 0.8) (- y1 0.8) (+ x 0.8) (+ y1 0.8) sx:L)
           (sx:line (- x 0.8) (+ y1 0.8) (+ x 0.8) (- y1 0.8) sx:L)))
  (if (= kind "QS") (sx:line (- x 0.8) y1 (+ x 0.8) y1 sx:L))
  ;; N узла — рядом, без разрыва (как у узла КМ)
  (sx:line (+ x 2.5) sx:vBusN (+ x 2.5) sx:vBus2N sx:LN)
  (sx:dot (+ x 2.5) sx:vBusN sx:LN)
  (sx:dot (+ x 2.5) sx:vBus2N sx:LN)
  (if (member kind '("RCD" "RCBO"))
    (progn
      (sx:rect (- x 1.6) sx:ndSenB (+ x 4.1) sx:ndSenT sx:L)
      ;; связь датчика с ножом
      (sx:line (- x 1.6) (/ (+ sx:ndSenB sx:ndSenT) 2.0) (- x 3.4) (/ (+ sx:ndSenB sx:ndSenT) 2.0) sx:LN)
      (sx:line (- x 3.4) (/ (+ sx:ndSenB sx:ndSenT) 2.0) (- x 3.4) (- (/ (+ y1 y2) 2.0) 0.2) sx:LN)
      (sx:line (- x 3.4) (- (/ (+ y1 y2) 2.0) 0.2) (- x 1.3) (- (/ (+ y1 y2) 2.0) 0.2) sx:LN)))
  ;; подпись: обозначение и аппарат — над шиной N, правее стойки N
  (sx:text-fit (+ x 4.6) (+ sx:vBusN (* 0.22 up-n)) (min 1.8 (* up-n 0.48)) (strcat (nth 2 nd) " " (nth 3 nd)) sx:T (- span 5.1)))

(setq sx:devRoom 24.0)   ; мм под автоматом для аппаратов (до клеммы XT остаётся место для засечек)
(defun sx:qf-low (u) (cond ((cdr (assoc u sx:qflow))) (t sx:vComb)))
(defun sx:draw-groups (draw / gid u busN members feeds chF xtF chU xtU xts xN hi side devs lowv lo)
  (setq sx:tcount 0 sx:pcount 0 sx:dcount 0 sx:qflow nil)
  (foreach q draw
   (if (and (sx:has q sx:cQFown) (sx:wantG (sx:i q)) (not (member (strcat "G|" (itoa (sx:i q))) sx:keep-keys)))
   (sx:ttry (strcat "G|" (itoa (sx:i q))) (function (lambda ()
    (if (sx:feed-p q)
      (sx:draw-feed q draw)
    (if (sx:has q sx:cQFown)
      (progn
        (setq gid (sx:s (sx:c q sx:cQFown)) u (sx:u q)
              busN (sx:bus-n q)
              devs (sx:dev-list q))
        ;; БП/трансформатор сбоку, если соседний справа столбец (на том же листе) без автомата
        (setq lowv (or (sx:ld-source-p q) (and devs (not (vl-some '(lambda (dv) (not (member (car dv) '("T" "PS" "PK")))) devs)))))
        (setq side (and lowv (not (sx:ld-source-p q)) (not (sx:aux-for q))
                        (not (sxpr:at (1+ (sx:i q))))
                        (= (sx:sheet (1+ (sx:i q))) (sx:sheet (sx:i q)))
                        (not (vl-some '(lambda (d) (and (= (sx:i d) (1+ (sx:i q))) (sx:has d sx:cQFown))) draw))))
        (setq members (vl-remove-if-not '(lambda (d) (= (sx:s (sx:c d sx:cGrp)) gid)) draw))
        (setq feeds (vl-remove-if-not
                      '(lambda (d)
                         (and (sx:content-p d)
                              (/= (sx:s (sx:c d sx:cChT)) "=")
                              (or (sx:c d sx:cCh)
                                  (and (sx:is1 d sx:cXT) (not (sx:is1 d sx:cJoin))))))
                      members))
        (setq chF (vl-remove-if-not '(lambda (d) (sx:c d sx:cCh)) feeds)
              xtF (vl-remove-if '(lambda (d) (sx:c d sx:cCh)) feeds)
              chU (mapcar 'sx:u (vl-remove-if-not '(lambda (d) (if (sx:ld-p d) (member (sx:i d) sx:ld-heads) (sx:channel-feed d))) chF))
              xtU (mapcar 'sx:u xtF))
        ;; N отдельной линией (обход модуля) — только у групп 230 В через модуль
        (setq sx:gHasCh (if chU T nil))
        (sx:draw-qf q u side (and chU (not lowv)))
        (if (sx:kma-p q) (sx:draw-kma q))
        ;; входы каналов: перемычки IN-IN с фасками
        (if chU (cond
          ((sx:ld-source-p q) (sx:ld-104-feed q (sx:qf-low u) chF))
          ((sx:ld-inline-p q) (sx:ld-inline-feed u (sx:qf-low u) chU))
          ((sx:ld-ps-p q) (sx:ld-supply u (sx:qf-low u) chU))
          (t (sx:chain (cons u chU) sx:vIN0 sx:L))))
        ;; клеммы без канала: спуск от автомата и перемычки по верху клемм
        (if xtU
          (progn
            (if (not (member u chU))
              (progn (setq lo (sx:qf-low u))
                     (sx:line u lo u sx:vXTtop sx:L)
                     ))
            (sx:chain (cons u xtU) sx:vXTtop sx:L)))
        ;; нейтраль: только у групп через модуль (230 В) — спуск слева от автомата, между блоками,
        ;; и вправо по клеммам N. У групп без модуля N показывает сам блок автомата.
        ;; v3.28: у дифавтомата (QFD, 30 мА) N идёт через аппарат — обход от шины N не рисуем
        ;; (иначе N на схеме минует УЗО).
        (setq xts (vl-remove-if-not '(lambda (d) (and (sx:is1 d sx:cXT) (not (sx:heat d)))) members))
        (if (and chU xts (not lowv) (not (sx:is1 q sx:cRcd)))  ; = nbyp
          (progn
            (setq xN (if (and (sx:node-of q) (not sx:ref-profile)) (+ u 3.0) (+ (min u (apply 'min chU)) sx:nDx))
                  hi (apply 'max (mapcar 'sx:u xts)))
            (sx:line xN busN xN sx:vXTN sx:LN)
            (sx:dot xN busN sx:LN)
            (if (and (sx:node-of q) (< (apply 'min (mapcar 'sx:u xts)) xN))
              (sx:hline (apply 'min (mapcar 'sx:u xts)) xN sx:vXTN sx:LN))
            (if (> hi xN) (sx:hline xN hi sx:vXTN sx:LN)))))))))
    (strcat "group " (sx:rowinfo q))))))

;;; ёмкость модулей (модель -> число каналов) из именованного диапазона «Модули_спр»
(defun sx:read-models ( / nms n rr r vals res)
  (setq nms (vl-catch-all-apply 'vlax-get-property (list sx:wb 'Names)))
  (if (not (vl-catch-all-error-p nms))
    (progn
      (setq n (vl-catch-all-apply 'vlax-get-property
                (list nms 'Item (sx:ru '(1052 1086 1076 1091 1083 1080 95 1089 1087 1088)))))
      (if (not (vl-catch-all-error-p n))
        (progn
          (setq rr (vl-catch-all-apply 'vlax-get-property (list n 'RefersToRange)))
          (if (not (vl-catch-all-error-p rr))
            (progn
              (setq vals (vl-catch-all-apply
                           '(lambda () (vlax-safearray->list
                                         (vlax-variant-value (vlax-get-property rr 'Value2))))
                           nil))
              (sx:rel rr)
              (if (not (vl-catch-all-error-p vals))
                (foreach row vals
                  (setq r (mapcar 'sx:v row))
                  (if (and (car r) (numberp (nth 2 r))) (setq res (cons (cons (sx:s (car r)) (fix (nth 2 r))) res)))))))
          (sx:rel n)))
      (sx:rel nms)))
  res)

;;; повёрнутый текст (rot, град. к оси схемы)
(defun sx:textr (u v h s lay rot)
  (setq s (sx:s s))
  (if (/= s "")
    (entmake (list '(0 . "TEXT") (cons 8 lay) (cons 10 (sx:pt u v)) (cons 40 h) (cons 1 s)
                   (cons 50 (+ sx:ang (* pi (/ rot 180.0)))) (cons 7 sx:style)))))

;;; вертикальная линия разрыва (ЕСКД): выходит за контур на 1.5 мм, в середине — зигзаг
(defun sx:breakv (u v1 v2 lay / m)
  (setq m (/ (+ v1 v2) 2.0))
  (sx:line u (- v1 1.5) u (- m 1.6) lay)
  (sx:line u (- m 1.6) (+ u 1.2) (- m 0.6) lay)
  (sx:line (+ u 1.2) (- m 0.6) (- u 1.2) (+ m 0.6) lay)
  (sx:line (- u 1.2) (+ m 0.6) u (+ m 1.6) lay)
  (sx:line u (+ m 1.6) u (+ v2 1.5) lay))

;;; v3.28: части одного модуля на листе. Модуль можно продолжить в другом месте (L = «R.1»): между частями
;;; стоят места других линий. Каждая часть — свой контур (разрывы по каналам, как между листами).
;;; Разрыв — если между соседними местами модуля есть место с содержимым и другим модулем (или без модуля).
(defun sx:mod-runs (ds draw / mod runs cur prev)
  (setq ds (vl-sort ds '(lambda (a b) (< (sx:i a) (sx:i b))))
        mod (sx:s (sx:c (car ds) sx:cMod)))
  (foreach d ds
    (if (and prev
             (vl-some '(lambda (o) (and (> (sx:i o) (sx:i prev)) (< (sx:i o) (sx:i d))
                                        (sx:content-p o) (/= (sx:s (sx:c o sx:cMod)) mod)))
                      draw))
      (setq runs (cons (reverse cur) runs) cur nil))
    (setq cur (cons d cur) prev d))
  (reverse (cons (reverse cur) runs)))

;;; HeatingBOX. Один вход на модуль. Общая шина и контакты находятся внутри рамки.
;;; Узнаём модель по AI (групповая формула) или L на первой строке.
(defun sx:heat-model (model / name)
  (setq name (vl-list->string (vl-remove-if '(lambda (c) (member c '(9 32 45 95))) (vl-string->list (strcase (sx:s model))))))
  (wcmatch name "*ZCL8H230*,*ZCL6H230*,*ZCL8HT230*,*ZCL6HT230*,*HEATINGBOX*"))
(defun sx:heat-index (draw / d mod model known)
  (setq sx:heat-mods nil)
  (foreach d draw
    (setq mod (sx:s (sx:c d sx:cMod)) model (sx:s (sx:c d sx:cModel)))
    (if (and (/= mod "") (not (assoc mod known)))
      (progn
        (if (= model "") (setq model (sx:s (sx:c d 12))))
        (if (sx:heat-model model)
          (setq known (cons (cons mod model) known))))))
  (foreach d draw
    (if (and (sx:c d sx:cCh) (/= (sx:s (sx:c d sx:cChT)) "=")
             (setq mod (sx:s (sx:c d sx:cMod))) (assoc mod known))
      (setq sx:heat-mods (cons (list mod (cdr (assoc mod known)) (sx:i d) (sx:s (sx:c d sx:cGrp))) sx:heat-mods))))
  (setq sx:heat-mods (reverse sx:heat-mods))
  (sx:heat-cable-index draw)
  (foreach d sx:heat-mods
    (if (and (/= (nth 3 d) "") (/= (nth 3 d) (nth 3 (assoc (car d) sx:heat-mods))))
      (sx:node-problem (strcat "HeatingBOX " (car d) (sx:ru '(32 8212 32 1091 1082 1072 1079 1072 1085 1086 32 1085 1077 1089 1082 1086 1083 1100 1082 1086 32 1072 1074 1090 1086 1084 1072 1090 1086 1074 32 1076 1083 1103 32 1086 1076 1085 1086 1075 1086 32 1074 1093 1086 1076 1072 46)))))))
(defun sx:heat (d) (assoc (sx:s (sx:c d sx:cMod)) sx:heat-mods))

;;; «140 Завидово», лист 5.16. Четвёрки определяются номерами каналов, а не количеством нагрузок.
;;; Резерв занимает канал. На его месте нет отвода. Продолжение на другом листе не начинает новый кабель.
(setq sx:hb-fan 80.4 sx:heat-cables nil)
(defun sx:heat-mode (d / n)
  (setq n (vl-catch-all-apply 'sxpr:heat-mode (list d)))
  (if (and (numberp n) (>= n 1)) (fix n) 4))
(defun sx:heat-key (d / ch n)
  (if (and (> (setq ch (fix (sx:n (sx:c d sx:cCh)))) 0)
           (/= (sx:s (sx:c d sx:cChT)) "="))
    (progn
      (setq n (sx:heat-mode d))
      (list (sx:s (sx:c d sx:cMod)) n (/ (1- ch) n)))))
(defun sx:heat-live (d / typ)
  (setq typ (sx:s (sx:c d sx:cChT)))
  (and (sx:is1 d sx:cXT) (/= typ "R") (or (sx:is1 d sx:cHasLine) (member typ '("+" "K")))))
(defun sx:heat-store (ds key / h endx label d)
  (if ds
    (progn
      (setq ds (reverse ds) h (car ds) endx (sx:u (last ds)))
      (if (> (cadr key) 1) (setq label (vl-catch-all-apply 'sxpr:heat-label (list h))))
      (if (or (/= (type label) 'STR) (= label "")) (setq label (sx:s (sx:c h sx:cCab))))
      (foreach d ds
        ;; (место, место головы, правый край по оси последней линии, подпись, каналов в кабеле)
        (setq sx:heat-cables (cons (list (sx:i d) (sx:i h) endx label (cadr key)) sx:heat-cables))))))
(defun sx:heat-cable-index (draw / prev key lastkey ds d)
  (setq sx:heat-cables nil)
  (foreach d draw
    ;; Явная линия без клеммы проходит отдельно. Резерв без нагрузки оставляет номер за собой.
    (setq key (if (and (sx:heat d) (or (sx:is1 d sx:cXT) (not (sx:is1 d sx:cHasLine))))
                (sx:heat-key d)))
    (if (or (not (equal key lastkey)) (and prev (/= (sx:i d) (1+ prev))))
      (progn (sx:heat-store ds lastkey) (setq ds nil)))
    (if (and key (sx:heat-live d)) (setq ds (cons d ds)))
    (setq prev (sx:i d) lastkey key))
  (sx:heat-store ds lastkey))
(defun sx:heat-shared (d / cable)
  (and (setq cable (assoc (sx:i d) sx:heat-cables)) (> (nth 4 cable) 1)))
(defun sx:heat-trunk (d / cable)
  (and (setq cable (assoc (sx:i d) sx:heat-cables))
       (= (sx:i d) (cadr cable)) (> (nth 2 cable) (sx:u d))))
(defun sx:row-cable (d / cable)
  (cond ((setq cable (assoc (sx:i d) sx:heat-cables))
         (if (= (sx:i d) (cadr cable)) (nth 3 cable) ""))
        ((or (sx:box-k-p d) (and (sx:heat d) (= (sx:s (sx:c d sx:cChT)) "R"))) "")
        (T (sx:s (sx:c d sx:cCab)))))
;;; Сверху каналы сходятся после своих XT, снизу от магистрали расходятся к своим УГО.
;;; Головная линия вертикальна. У ведомых фаски по 2 мм. На границах листов sx:hline ставит стрелки.
(defun sx:heat-wire (d cable xtbot / u lastx sx:xtb)
  (setq u (sx:u d) lastx (nth 2 cable) sx:xtb xtbot)
  (if (= (sx:i d) (cadr cable))
    (if (> lastx u)
      (progn
        (sx:line u (- sx:vJoin 2.0) (+ u 2.0) sx:vJoin sx:L)
        (sx:hline (+ u 2.0) (- lastx 2.0) sx:vJoin sx:L)
        (sx:line u (+ sx:hb-fan 2.0) (+ u 2.0) sx:hb-fan sx:L)
        (sx:hline (+ u 2.0) (- lastx 2.0) sx:hb-fan sx:L)))
    (progn
      (sx:line u sx:xtb u (+ sx:vJoin 2.0) sx:L)
      (sx:line u (+ sx:vJoin 2.0) (- u 2.0) sx:vJoin sx:L)
      (setq sx:xtb (- sx:hb-fan 2.0))
      (sx:line (- u 2.0) sx:hb-fan u sx:xtb sx:L)))
  (sx:draw-ugo d u))

(defun sx:channel-feed (d / hit)
  (or (not (setq hit (sx:heat d))) (= (nth 2 hit) (sx:i d))))
(defun sx:heat-run (ds xl xr / firstrow lastrow start endx bus mid hasin more item)
  (setq firstrow (car ds) lastrow (last ds)
        start (sx:u firstrow) endx (sx:u lastrow) bus (- sx:vBoxTop 1.65)
        mid (sx:s (sx:c firstrow sx:cMod)) item (sx:heat firstrow)
        hasin (= (sx:i firstrow) (nth 2 item))
        more (vl-some '(lambda (part) (and (= (car part) mid) (> (nth 2 part) (sx:i lastrow)))) sx:heat-mods))
  (sx:line xl sx:vBoxBot xr sx:vBoxBot sx:L)
  (sx:line xl sx:vBoxTop xr sx:vBoxTop sx:L)
  (if hasin
    (progn
      (sx:line xl sx:vBoxBot xl sx:vBoxTop sx:L)
      (sx:line start sx:vIN0 start (+ sx:vIN 1.0) sx:L)
      (sx:insv "SX_HBIN" start sx:vIN 1.0 0.0 nil sx:BL)
      (sx:line start (- sx:vIN 1.0) start bus sx:L))
    (progn
      (sx:breakv xl sx:vBoxBot sx:vBoxTop sx:L)
      (sx:line (+ xl 0.5) bus start bus sx:L)
      (sx:arr (+ xl 3.2) bus 1 sx:L)))
  (if (> endx start) (sx:line start bus endx bus sx:L))
  (if more
    (progn
      (sx:breakv xr sx:vBoxBot sx:vBoxTop sx:L)
      (sx:line endx bus (- xr 0.5) bus sx:L)
      (sx:arr (- xr 0.5) bus 1 sx:L))
    (sx:line xr sx:vBoxBot xr sx:vBoxTop sx:L))
  (sx:line (- start 4.3) sx:vBoxTop (- start 4.3) sx:vKNX sx:KNX)
  (sx:textr (- start 4.7) (+ sx:vBoxTop 0.6) 2.2 "KNX" sx:KNX 90.0)
  (sx:text-fit (- start 6.3) (+ sx:vBoxBot 0.7) 2.0 mid sx:KNX 5.3)
  (if (= start endx)
    (sx:text-fit (+ start 0.7) (+ sx:vBoxTop 3.0) 1.6 (cadr item) sx:KNX 6.6)
    (sx:text-fit (+ start 4.2) (+ sx:vBoxBot 0.7) 2.0 (cadr item) sx:KNX (- *sx-step* 5.2))))
;;; Резервный выход получает номер и контакт. Спуск до XT строим по признаку клеммы.
(defun sx:heat-channel (d u / bus bot)
  (setq bus (- sx:vBoxTop 1.65) bot (- sx:vBoxBot 1.65))
  (sx:line u bus (+ u 3.4) (+ sx:vBoxBot 1.65) sx:L)
  (sx:line u (+ sx:vBoxBot 2.0) u (+ bot 1.0) sx:L)
  (sx:text-fit (- u 5.5) (- bus 3.2) 2.1 (sx:s (sx:c d sx:cCh)) sx:L 4.7)
  (sx:insv "SX_HBOUT" u bot 1.0 0.0 nil sx:BL)
  (if (or (sx:is1 d sx:cXT) (sx:is1 d sx:cHasLine))
    (sx:line u (- bot 1.0) u sx:vChBase sx:L)))


(defun sx:draw-modules (draw / relay slot segs key item ds umin umax chs cap xl xr knx)
  (setq segs '() knx '())
  (foreach d draw
    (if (and (sx:has d sx:cMod) (sx:c d sx:cCh) (/= (sx:s (sx:c d sx:cChT)) "="))
      (progn
        (setq key (strcat (sx:s (sx:c d sx:cMod)) "|" (itoa (sx:sheet (sx:i d)))))
        (if (setq item (assoc key segs))
          (setq segs (subst (cons key (append (cdr item) (list d))) item segs))
          (setq segs (cons (list key d) segs))))))
  ;; шина KNX считается по всем модулям щита (и при выборочном обновлении)
  (foreach item segs
    (setq knx (cons (list (- (apply 'min (mapcar 'sx:u (cdr item))) 4.3)
                          (+ (apply 'max (mapcar 'sx:u (cdr item))) 6.9)) knx)))
  (foreach item segs
   (if (sx:wantM (car item))
   (sx:ttry (strcat "M|" (car item)) (function (lambda ()
    (foreach ds (sx:mod-runs (cdr item) draw)
    (setq umin (apply 'min (mapcar 'sx:u ds))
          umax (apply 'max (mapcar 'sx:u ds))
          chs (mapcar '(lambda (d) (fix (sx:n (sx:c d sx:cCh)))) ds)
          cap (cdr (assoc (sx:s (sx:c (car ds) sx:cModel)) sx:models))
          xl (- umin 7.1) xr (+ umax 6.9))
    (foreach slot ds
      (if (setq relay (assoc (sx:i slot) sx:coils))
        (progn (sx:coil-out relay)
          (setq umax (max umax (cadr relay)) xr (+ umax 6.9)))))
    (if (sx:ld-p (car ds)) (if (sx:ld-104-p (car ds)) (sx:ld-104-module ds) (sx:ld-module ds xl xr))
    (if (sx:heat (car ds))
      (sx:heat-run ds xl xr)
      (progn
    ;; контур модуля; если каналы идут дальше / начинаются не с 1-го — линия разрыва
    (sx:line xl sx:vBoxBot xr sx:vBoxBot sx:L)
    (sx:line xl sx:vBoxTop xr sx:vBoxTop sx:L)
    (if (if sx:ref-profile
          (vl-some '(lambda (r) (and (sx:c r sx:cCh) (equal (sx:c r sx:cMod) (sx:c (car ds) sx:cMod)) (< (sx:u r) umin))) draw)
          (> (apply 'min chs) 1)) (sx:breakv xl sx:vBoxBot sx:vBoxTop sx:L) (sx:line xl sx:vBoxBot xl sx:vBoxTop sx:L))
    (if (if sx:ref-profile
          (vl-some '(lambda (r) (and (sx:c r sx:cCh) (equal (sx:c r sx:cMod) (sx:c (car ds) sx:cMod)) (> (sx:u r) umax))) draw)
          (or (null cap) (< (apply 'max chs) cap)))
      (sx:breakv xr sx:vBoxBot sx:vBoxTop sx:L)
      (sx:line xr sx:vBoxBot xr sx:vBoxTop sx:L))
    ;; шина KNX и подписи
    (sx:line (- umin 4.3) sx:vBoxTop (- umin 4.3) sx:vKNX sx:KNX)
    (sx:textr (- umin 4.7) (+ sx:vBoxTop 0.6) 2.2 "KNX" sx:KNX 90.0)
    (sx:text-fit (- umin 6.2) (+ sx:vBoxBot 0.9) 2.5 (sx:s (sx:c (car ds) sx:cMod)) sx:KNX 5.5)
    (if (and (= umax umin) (member (sx:ld-sheet (car ds)) sx:ld-pages))
      (sx:text-fit (+ umin 5.0) (+ sx:vIN0 5.0) 2.5 (strcat (if (wcmatch (sx:s (sx:c (car ds) sx:cModel)) "M/*") "HDL " "") (sx:s (sx:c (car ds) sx:cModel))) sx:KNX 21.8)
    (sx:text-fit (if (and sx:ref-profile (= umax umin)) (+ xl 1.5) (+ umin 4.65))
                 (- sx:vBoxTop 3.4) (if (and sx:ref-profile (= umax umin)) 1.61276 2.2) (strcat (if (and sx:ref-profile (wcmatch (sx:s (sx:c (car ds) sx:cModel)) "M/*")) "HDL " "") (sx:s (sx:c (car ds) sx:cModel))) sx:KNX (if sx:ref-profile (if (= umax umin) (- xr xl 2.5) (- *sx-step* 8.6)) (min (- xr umin 5.0) (- *sx-step* 8.6)))))))))))
    (strcat "module " (car item)))))
  ;; шина KNX — одна линия через все модули щита, между листами — разрыв со стрелками
  (if (and knx (or (not sx:part) sx:onlyM))
    (sx:ttry "K" (function (lambda ()
      (if sx:ld-pages (sx:ld-buses segs draw) (sx:hline (apply 'min (mapcar 'car knx)) (apply 'max (mapcar 'cadr knx)) sx:vKNX sx:KNX))))
      "knx bus")))

;;; у строки нет кода УГО: BK = "BOX", а название УГО (BY) пустое (или 0)
(defun sx:ugo-noby (d sym)
  (and (= sym "BOX") (member (sx:s (sx:c d sx:cUgoRu)) '("" "0")) T))

;;; кабельный вывод: линия от клеммы к верху символа + блок «Вывод» (или простой значок SX_U_OUT)
;;; ---------------------------------------------------------------- узел с коробкой (v3.28)
;;; Первое место узла — обычная строка с каналом и клеммой (её кабель — общий). Следующие места — N = «к»
;;; (BG = "K"): свой канал и клемма щита, в общий кабель (как «+»), но со своим УГО. Под общим кабелем —
;;; рамка коробки, разводка к клеммам XT1..XTn коробки, под каждой — УГО места (ниже обычного на sx:bxUgoDv).
(defun sx:box-txt ()
  (cond (sx:bxTxt) ((sx:ru '(1050 1086 1088 1086 1073 1082 1072 32 1088 1072 1089 1087 1088 1077 1076 1077 1083 1080 1090 1077 1083 1100 1085 1072 1103)))))
(defun sx:box-k-p (d) (= (sx:s (sx:c d sx:cChT)) "K"))
;;; места «к» сразу за первым местом h (места без содержимого пропускаются); nil — h не начало узла
(defun sx:box-members (h draw / res stop)
  (if (not (sx:box-k-p h))
    (foreach d (vl-sort (vl-remove-if-not '(lambda (o) (> (sx:i o) (sx:i h))) draw)
                        '(lambda (a b) (< (sx:i a) (sx:i b))))
      (if (and (not stop) (sx:content-p d))
        (if (and (sx:box-k-p d) (sx:is1 d sx:cXT) (not (sx:heat d)))
          (setq res (cons d res))
          (setq stop T)))))
  (reverse res))
(defun sx:draw-box (h mem / uh us ul k)
  (setq uh (sx:u h) us (mapcar 'sx:u mem) ul (apply 'max us))
  ;; общий кабель первого места — вниз до его клеммы коробки
  (sx:line uh sx:xtb uh sx:bxXT sx:L)
  ;; разводка: от общего кабеля вправо, к каждой клемме коробки — с фаской
  (sx:line uh (+ sx:bxFan 2.0) (+ uh 2.0) sx:bxFan sx:L)
  (sx:hline (+ uh 2.0) (- ul 2.0) sx:bxFan sx:L)
  (foreach u us
    (sx:line (- u 2.0) sx:bxFan u (- sx:bxFan 2.0) sx:L)
    (sx:line u (- sx:bxFan 2.0) u sx:bxXT sx:L))
  ;; рамка и подпись
  (sx:rect (- uh sx:bxDx) sx:bxBot (+ ul sx:bxDx) sx:bxTop sx:L)
  (sx:text-fit (+ uh sx:bxTxtDx) sx:bxTxtV sx:bxTxtH (sx:box-txt) sx:L (- (+ ul sx:bxDx) uh sx:bxTxtDx 0.8))
  ;; клеммы коробки XT1..XTn и УГО под ними
  (setq k 0 sx:ugoDv sx:bxUgoDv)
  (foreach d (cons h mem)
    (setq k (1+ k))
    (sx:insv "SX_XTC" (sx:u d) sx:bxXT 1.0 0.0 (list (strcat "XT" (itoa k))) sx:BL)
    (setq sx:xtb (- sx:bxXT 2.0))
    (if (sx:is1 d sx:cHasLine) (sx:draw-ugo d (sx:u d))))
  (setq sx:ugoDv 0.0 sx:xtb sx:vXTbot))

(defun sx:draw-outlet (d u / blk ob)
  (setq blk (sx:blk sx:bOut "SX_U_OUT"))
  (sx:line u sx:xtb u (+ sx:vOutTop sx:ugoDv) sx:L)
  (setq ob (sx:insv blk u (+ sx:vOutTop sx:ugoDv) 1.0 0.0 nil sx:BL))
  (sx:red ob)
  ob)

;;; Ввод от питающего щита слева: вниз, под рамкой щита, вверх к XT.
;;; Кабель/фаза/ток остаются в том же столбце таблицы. УГО отходящей линии нет.
(defun sx:draw-input (d u / xs)
  ;; ввод со своим аппаратом рисует sx:draw-feed (вместе с группами)
  (if (not (sx:feed-p d))
    (progn
      (setq xs (- u sx:inDx))
      (sx:line xs sx:inFeed xs sx:inLow sx:L)
      (sx:hline xs u sx:inLow sx:L)
      (sx:line u sx:inLow u sx:xtb sx:L))))

;;; ---------------------------------------------------------------- ввод с питающим щитом (v3.21)
(defun sx:feed-p (d) (and (sx:input-p d) (sx:has d sx:cQFown)))

;;; «Сеть_щита»: по каждому вводу щита (n QF-фидера автомат кабель L щит-источник).
;;; Ввод 1 — строка щита 6..8, столбцы H:L (раздел А) или ручной раздел 2; вводы 2, 3 — AL:AP.
(defun sx:read-feeds (panel / sh rg vals cell idx k r c res src mark sec cores len in ch row)
  (setq res nil)
  (if (setq sh (cdr (assoc (sx:ru '(1057 1077 1090 1100 95 1097 1080 1090 1072)) sx:sheets)))
    (progn
      (setq rg (vlax-get-property sh 'Range "A1:AP30"))
      (setq vals (vl-catch-all-apply
                   '(lambda () (vlax-safearray->list (vlax-variant-value (vlax-get-property rg 'Value2)))) nil))
      (sx:rel rg)
      (if (not (vl-catch-all-error-p vals))
        (progn
          (setq vals (mapcar '(lambda (rw) (mapcar 'sx:v rw)) vals))
          (defun cell (r c) (nth (1- c) (nth (1- r) vals)))
          (setq k 1)
          (repeat 3
            (if (and (null idx) (= (sx:s (cell (+ 5 k) 2)) panel)) (setq idx k))
            (setq k (1+ k)))
          (if idx
            (progn
              (setq row (+ 5 idx))
              (setq res (list (list 1 (sx:s (cell row 8)) (sx:s (cell row 9)) (sx:s (cell row 10))
                                    (sx:s (cell row 11)) (sx:s (cell row 12)))))
              ;; раздел 1 пуст — питающая линия вручную (раздел 2, столбец щита C/D/E)
              (if (= (strcat (nth 2 (car res)) (nth 3 (car res)) (nth 5 (car res))) "")
                (progn
                  (setq c (+ 2 idx)
                        src (sx:s (cell 12 c)) mark (sx:s (cell 18 c)) sec (sx:s (cell 19 c))
                        cores (sx:s (cell 20 c)) len (sx:s (cell 22 c)) in (sx:s (cell 24 c)) ch (sx:s (cell 25 c)))
                  (if (= cores "") (setq cores "5"))
                  (if (= ch "") (setq ch (sx:ru '(1057))))
                  (setq res (list (list 1 ""
                                        (if (/= in "") (strcat "3P " ch in (sx:ru '(1040))) "")
                                        (if (/= mark "") (strcat mark (if (/= sec "") (strcat " (" cores (sx:ru '(1093)) sec ")") "")) "")
                                        len src)))))
              (setq k 2)
              (repeat 2
                (setq row (+ 6 (* (1- idx) 2) (- k 2)))
                (setq res (append res (list (list k (sx:s (cell row 38)) (sx:s (cell row 39)) (sx:s (cell row 40))
                                                    (sx:s (cell row 41)) (sx:s (cell row 42))))))
                (setq k (1+ k)))))))))
  res)

;;; номер ввода строки: «Ввод.2» -> 2 (иначе 1)
(defun sx:feed-n (d / line k)
  (setq line (sx:s (sx:c d sx:cLine)) k (vl-string-search "." line))
  (if (and k (> (atoi (substr line (+ k 2))) 0)) (atoi (substr line (+ k 2))) 1))

;;; данные фидера ввода: (QF автомат кабель L источник); кабель — из строки ввода, если в «Сеть_щита» пусто
(defun sx:feed-data (d / f cab k)
  (setq f (cdr (assoc (sx:feed-n d) sx:feeds)))
  ;; вводы 2, 3: пусто = как Ввод 1 («Сеть_щита»)
  (if (or (null f) (= (apply 'strcat f) "")) (setq f (cdr (assoc 1 sx:feeds))))
  (if (null f) (setq f (list "" "" "" "" "")))
  (if (= (nth 2 f) "")
    (progn
      (setq cab (sx:s (sx:c d sx:cCab)) k (vl-string-search " L=" cab))
      (setq f (list (nth 0 f) (nth 1 f) (if k (substr cab 1 k) cab) (nth 3 f) (nth 4 f)))))
  f)

;;; геометрия ввода: (уровень xl xr xb верх-рамки шинаL шинаN низ-фидера верх-QS qsUp)
;;; уровень 1 — первый ввод листа (рамка от верха листа), 2 — следующие (рамка под основной шиной).
;;; xb — куда петля поднимается к шине (с неё начинается шина щита).
;;; qsUp (v3.27) — следующее место свободно: кабель фидера петлёй к xb, вводной QS в столбце xb
;;; на уровне отходящих автоматов (образец пользователя ЩС-ПК, 21.10). Иначе QS под фидером, как раньше.
(defun sx:feed-geo (q draw / s us u ins lev xl xr xb top busL busN fb up)
  (setq s (sx:sheet (sx:i q)) us (* s *sx-sheet* *sx-step*) u (sx:u q)
        ins (vl-remove-if-not '(lambda (d) (and (sx:feed-p d) (= (sx:sheet (sx:i d)) s))) draw)
        lev (if (vl-some '(lambda (d) (< (sx:u d) u)) ins) 2 1))
  ;; следующее место свободно — петля через его середину, иначе по границе мест
  (setq xb (if (vl-some '(lambda (d) (and (= (sx:i d) (1+ (sx:i q))) (or (sx:content-p d) (sx:has d sx:cQFown)))) draw)
             (+ u (/ *sx-step* 2.0))
             (+ u *sx-step*)))
  (if (= (sx:sheet (1+ (sx:i q))) s) nil (setq xb (+ u (/ *sx-step* 2.0))))
  (setq up (> (- xb u) (* 0.75 *sx-step*)))
  ;; QS в столбце xb: рамка уже, чтобы граница щита и подпись QS не легли друг на друга
  (setq xl (max (+ us 1.0) (- u sx:fdL))
        xr (min (+ u sx:fdR) (- xb (if up 13.0 3.0))))
  (if (= lev 1)
    (setq top sx:vTop busL sx:vBusL busN sx:vBusN fb (- sx:vBusL sx:fdD1))
    (setq top (- sx:vBusN 6.0) busL sx:vBus2N busN (- sx:vBus2N 5.0) fb (- sx:vBus2N sx:fdD2)))
  (list lev xl xr xb top busL busN fb (- fb 9.0) up))

;;; первый ввод листа (рамка от верха): (запись геометрия) или nil
(defun sx:sheet-feed (draw s / q)
  (setq q (car (vl-sort (vl-remove-if-not '(lambda (d) (and (sx:feed-p d) (= (sx:sheet (sx:i d)) s))) draw)
                        '(lambda (a b) (< (sx:u a) (sx:u b))))))
  (if q (list q (sx:feed-geo q draw))))

;;; автомат QF1 между низом bot и точкой подключения top (вид «QF», длина подгоняется)
(defun sx:feed-qf (u bot top vals vis / ob r p sts)
  ;; QS: вид «QS» вашего QF1, если он есть; иначе свой блок SX_QS
  (if (and (= vis "QS") (sx:blk-p sx:bQF) (null sx:qfvis))
    (progn (setq ob (sx:insv sx:bQF u (+ bot sx:qfBody) 1.0 0.0 nil sx:BL))
           (setq p (sx:dynprop ob sx:pVis)
                 sts (if p (vl-catch-all-apply '(lambda () (mapcar 'sx:v (vlax-safearray->list (vlax-variant-value (vla-get-allowedvalues p))))) nil)))
           (setq sx:qfvis (if (or (null sts) (vl-catch-all-error-p sts)) '("?") sts))
           (vla-delete ob)))
  (if (and (= vis "QS") (not (member "QS" sx:qfvis)))
    (progn
      (setq ob (sx:insv "SX_QS" u (+ bot sx:qfBody) 1.0 0.0 vals sx:BL))
      (sx:line u top u (+ bot (- sx:qfBody 36.27)) sx:L)
      (sx:dot u top sx:L)
      ob)
  (if (sx:blk-p sx:bQF)
    (progn
      (setq ob (sx:insv sx:bQF u (+ bot sx:qfBody) 1.0 0.0 vals sx:BL))
      (if (and (null sx:qfvis) (setq p (sx:dynprop ob sx:pVis)))
        (progn
          (setq sts (vl-catch-all-apply '(lambda () (mapcar 'sx:v (vlax-safearray->list (vlax-variant-value (vla-get-allowedvalues p))))) nil))
          (setq sx:qfvis (if (vl-catch-all-error-p sts) '("?") sts))
          (sx:log (strcat "QF1 visibility states: " (sx:str sx:qfvis)))))
      (sx:dynset ob sx:pVis (if (member vis sx:qfvis) vis "QF"))
      (setq r (sx:qf-align ob (cadr (sx:pt u top))))
      (if (numberp r) (sx:line u top u (- r (cadr sx:P0)) sx:L))
      ob)
    (progn
      (sx:insv "SX_QF" u (+ bot sx:qfBody) 1.0 0.0 vals sx:BL)
      (sx:line u top u (- (+ bot sx:qfBody) sx:vQFcontact) sx:L)))))

(defun sx:qf-vals (name txt / toks p a ma)
  (setq toks (sx:split txt) p "" a "" ma "")
  (foreach tk toks
    (cond ((wcmatch (strcase tk) "#P") (setq p tk))
          ((wcmatch (strcase tk) "Q@,Q@@") nil)   ; «QS 3P 80А»: буквы аппарата — не номинал
          ((= a "") (setq a tk))
          (t (setq ma (if (= ma "") tk (strcat ma " " tk))))))
  (list (sx:digits name) p a ma))

(defun sx:draw-feed (q draw / g f u lev xl xr xb top busL busN fb qsTop tgt)
  (setq g (sx:feed-geo q draw) f (sx:feed-data q) u (sx:u q)
        lev (nth 0 g) xl (nth 1 g) xr (nth 2 g) xb (nth 3 g) top (nth 4 g)
        busL (nth 5 g) busN (nth 6 g) fb (nth 7 g) qsTop (nth 8 g))
  (sx:log (strcat "feed " (sx:rowinfo q) " lev=" (itoa lev) " data=" (sx:str f)))
  ;; питающий щит: рамка, имя, шина, автомат фидера
  (sx:rect xl top xr (- fb 3.0) sx:B)
  (sx:text xl (+ top 1.5) 2.5 (nth 4 f) sx:T)
  (sx:bus (- xl 3.0) (- xr 2.0) busL busN "L1,L2,L3")
  (sx:feed-qf u fb busL (sx:qf-vals (nth 0 f) (nth 1 f)) "QF")
  ;; кабель фидера и подписи (марка, длина)
  (sx:line u fb u qsTop sx:L)
  (if sx:fdCabTxt
    (progn
      (sx:textr (+ u sx:fdTxt1) (+ sx:fdQsBot 1.0) 2.5 (nth 2 f) sx:T 90.0)
      (if (/= (nth 3 f) "")
        (sx:textr (+ u sx:fdTxt2) (+ sx:fdQsBot 1.0) 2.5 (strcat "L=" (nth 3 f) (sx:ru '(1084))) sx:T 90.0))))
  (setq tgt (if (sx:is1 q sx:cBus2) sx:vBus2L sx:vBusL))
  (if (nth 9 g)
    ;; v3.27: кабель фидера вниз под щит, петля к xb, вверх в вводной QS; QS — как отходящие автоматы
    (progn
      (sx:line u qsTop u sx:fdLoop sx:L)
      (sx:hline u xb sx:fdLoop sx:L)
      (sx:line xb sx:fdLoop xb (- sx:vQFins sx:qfBody) sx:L)
      (sx:feed-qf xb (- sx:vQFins sx:qfBody) tgt (sx:feed-qsvals q) (sx:feed-qsvis q))
      (sx:draw-aux q xb (- sx:vQFins 40.2)))
    ;; вводной аппарат щита под фидером и петля к началу шины
    (progn
      (sx:feed-qf u sx:fdQsBot qsTop (sx:feed-qsvals q) (sx:feed-qsvis q))
      (sx:draw-aux q u (+ sx:fdQsBot sx:qfBody -40.2))
      (sx:line u sx:fdQsBot u sx:fdLoop sx:L)
      (sx:hline u xb sx:fdLoop sx:L)
      (sx:line xb sx:fdLoop xb tgt sx:L))))

;;; вводной аппарат строки ввода: значения атрибутов и вид («QS» — если он есть в вашем блоке QF1)
(defun sx:feed-qsvals (q) (sx:qf-vals (sx:s (sx:c q sx:cQFown)) (sx:s (sx:c q sx:cQFtxt))))
(defun sx:feed-qsvis (q)
  (if (or (wcmatch (strcase (sx:s (sx:c q sx:cQFtxt))) "QS*") (wcmatch (strcase (sx:s (sx:c q 7))) "QS*")) "QS" "QF"))

;; Метки плана в «Дом.1» не выводим на однолинейке. Убираем только
;; значения по умолчанию (видны даже при ATTDISP ON), сохраняем прочие данные.
(defun sx:dom-attr (ed / tag flags)
  (setq tag (cdr (assoc 2 ed)) flags (assoc 70 ed))
  (if (and tag flags (member (strcase tag) '("ED." "P." "KV." "K." "V." "H." "TE." "TE.K.")))
    (progn
      (if (= (cdr (assoc 1 ed)) tag) (setq ed (subst '(1 . "") (assoc 1 ed) ed)))
      (subst (cons 70 (logior 1 (cdr flags))) flags ed))))
(defun sx:dom-hide (ins / a ed changed)
  (if (= 1 (cdr (assoc 66 (entget ins))))
    (progn
      (setq a ins)
      (while (and (setq a (entnext a)) (= "ATTRIB" (cdr (assoc 0 (setq ed (entget a))))))
        (if (setq changed (sx:dom-attr ed)) (entmod changed)))
      (entupd ins))))
(defun sx:draw-ugo (d u / sym spec blk ob)
  (if (sx:input-p d)
    (sx:draw-input d u)
    (progn
  (setq sym (sx:s (sx:c d sx:cSym)))
  (if (= sym "") (setq sym "BOX"))
  (if (or (sx:ugo-noby d sym)
          (and (not (assoc sym sx:ugo)) (not (sx:blk-p sym))))
    ;; нет кода УГО или код неизвестен -> красный кабельный вывод
    (sx:draw-outlet d u)
    (progn
      (setq spec (cond ((assoc sym sx:ugo))
                       (t (list sym sym 1.0 0.0 68.10 72.40)))   ; свой блок из таблицы значков
            blk (nth 1 spec))
      ;; v3.24: нет вашего блока («Дом.1») — запасной значок программы (9-й элемент), без состояния
      (if (and (not (sx:blk-p blk)) (nth 8 spec) (sx:blk-p (nth 8 spec)))
        (setq blk (nth 8 spec)
              spec (list sym blk 1.0 0.0 68.10 71.10)))
      (if (not (sx:blk-p blk))
        (setq blk (cond ((= sym "SOCKET") "SX_U_SOCKET") ((= sym "LAMP") "SX_U_LAMP")
                        ((member sym '("MOTOR" "SERVO" "VALVE")) "SX_U_M") (t "SX_U_BOX"))
              spec (list sym blk 1.0 0.0 (nth 4 spec) (nth 5 spec))))
      (if (wcmatch (strcase blk) "SX_U_*")
        ;; своего блока УГО нет (рисовалась бы белая заглушка) -> красный кабельный вывод
        (sx:draw-outlet d u)
        (progn
      (sx:line u sx:xtb u (+ (nth 5 spec) sx:ugoDv) sx:L)
      (setq ob (sx:insv blk u (+ (nth 4 spec) sx:ugoDv) (nth 2 spec) (nth 3 spec)
                        (if (= sym "BOX") (list (sx:s (sx:c d sx:cLine))) (list "")) sx:BL))
      ;; состояние видимости (7-й элемент) и свой цвет (8-й); иначе тёмно-красный, как раньше
      (if (nth 6 spec) (sx:dynset ob sx:pVis (nth 6 spec)))
      (cond ((nth 7 spec) (sx:aci ob (nth 7 spec)))
            ((/= sym "SOCKET") (sx:red ob)))
      (if (and (= blk sx:bDom) (nth 6 spec)) (sx:dom-hide (vlax-vla-object->ename ob)))
      ob)))))))

;;; подпись клеммы: справа от кружков, на уровне верхнего, ниже перемычки
(setq sx:xtLblDx 2.2 sx:xtLblDv -1.0)
(defun sx:xt-label (ob u / bb tx ty)
  (if (and ob (= (vla-get-hasattributes ob) :vlax-true))
    (foreach a (vlax-invoke ob 'GetAttributes)
      (sx:attfit a (max 3.0 (- (if (equal (rem u (* *sx-sheet* *sx-step*)) (* (- *sx-sheet* 0.5) *sx-step*) 0.01) (- (* 0.5 *sx-step*) 1.95) (- *sx-step* 4.0)) sx:xtLblDx)))
      (setq sx:bbctx (strcat "xt|" (vla-get-name ob) "|" (vla-get-tagstring a)))
      (if (and (/= (vla-get-textstring a) "") (setq bb (sx:attbox a)))
        (progn
          (setq tx (car (sx:pt (+ u sx:xtLblDx) 0.0)) ty (cadr (sx:pt 0.0 (+ sx:vXTtop sx:xtLblDv))))
          (vla-move a (vlax-3d-point (list (car (car bb)) (/ (+ (cadr (car bb)) (cadr (cadr bb))) 2.0) 0.0))
                      (vlax-3d-point (list tx ty 0.0)))))))
  (setq sx:bbctx "")
  ob)

;;; есть ли в определении блока окружность цвета 3 (кружок PE); кэш по имени
(setq sx:pecache nil)
(defun sx:blk-pe-p (name / hit e ed found)
  (setq hit (assoc name sx:pecache))
  (if (null hit)
    (progn
      (setq found nil e (tblobjname "BLOCK" name))
      (while (and e (not found) (setq e (entnext e)))
        (setq ed (entget e))
        (if (and (= (cdr (assoc 0 ed)) "CIRCLE") (= (cdr (assoc 62 ed)) 3)) (setq found T)))
      (setq hit (cons name found) sx:pecache (cons hit sx:pecache))))
  (cdr hit))

;;; если блок клеммы динамический (со свойством видимости) - выставить состояние явно:
;;; обычная клемма - состояние с PE / тремя уровнями, двухуровневая - с "2". Список состояний пишется в журнал.
(defun sx:xt-vis (ob two / p vals pick)
  (if (and ob (setq p (sx:dynprop ob sx:pVis)))
    (progn
      (setq vals (vl-catch-all-apply
                   '(lambda () (vlax-safearray->list (vlax-variant-value (vla-get-allowedvalues p)))) nil))
      (if (vl-catch-all-error-p vals) (setq vals nil))
      (sx:log (strcat "XT visibility states: " (sx:str vals)))
      (setq pick (vl-some '(lambda (v) (if (wcmatch (strcase v) (if two "*2*" "*PE*,*3*")) v)) vals))
      (if pick (sx:dynset ob sx:pVis pick)))))

;;; ---------------------------------------------------------------- ДСУП (v3.23)
(defun sx:dsup-p (d) (sx:is1 d sx:cDsup))
;;; КУП (или ШДУП) — коробка уравнивания потенциалов: блок «_КУП», к ней идут отводы точек РЕ
(defun sx:kup-p (d)
  (and (member (strcase (sx:s (sx:c d sx:cCode)))
               (list (sx:ru '(1050 1059 1055)) (sx:ru '(1064 1044 1059 1055))))
       T))

;;; окрасить вставку цветом ACI (для блоков с цветом ПоБлоку): 3 — зелёный (PE), 4 — голубой (Дом.1)
(defun sx:aci (ob c / e ed)
  (if (and ob (setq e (vlax-vla-object->ename ob)) (setq ed (entget e)))
    (entmod (append (vl-remove-if '(lambda (x) (member (car x) '(62 420))) ed) (list (cons 62 c))))))
(defun sx:green (ob) (sx:aci ob 3))

;;; линия ДСУП: от шины PE (точка) или отводом от линии своей КУП (CK), внизу КУП или вывод.
;;; sx:dsLast: (имя КУП . столбец последнего отвода) — следующий отвод той же КУП примыкает к нему.
(setq sx:dsLast nil)
(defun sx:draw-dsup (d u draw / from par pu dir lastu kup bot ob)
  (setq from (strcase (sx:s (sx:c d sx:cDsupFrom)))
        kup (sx:kup-p d)
        bot (if (and kup (sx:blk-p sx:bKUP)) sx:vKupTop sx:vDsOut))
  (if (/= from "")
    (setq par (car (vl-remove-if-not
                     '(lambda (q) (and (sx:dsup-p q) (= (strcase (sx:s (sx:c q sx:cLine))) from))) draw))))
  (if (and par (/= (sx:u par) u))
    (progn
      (setq pu (sx:u par) dir (if (> u pu) 1.0 -1.0)
            lastu (cdr (assoc from sx:dsLast)))
      ;; вниз-вверх: от вывода до фаски, фаска 2x2 к горизонтали
      (sx:line u bot u (- sx:vDsStep 2.0) sx:PE)
      (sx:line u (- sx:vDsStep 2.0) (- u (* 2.0 dir)) sx:vDsStep sx:PE)
      (if (and lastu (< (* dir (- pu lastu)) 0) (< (* dir (- lastu u)) 0))
        ;; между КУП и этим столбцом уже есть отвод той же КУП — горизонталь до его фаски
        (sx:hline (- u (* 2.0 dir)) (- lastu (* 2.0 dir)) sx:vDsStep sx:PE)
        (progn
          (sx:hline (- u (* 2.0 dir)) (+ pu (* 2.0 dir)) sx:vDsStep sx:PE)
          (sx:line (+ pu (* 2.0 dir)) sx:vDsStep pu (- sx:vDsStep 2.0) sx:PE)))
      (setq sx:dsLast (cons (cons from u) (vl-remove-if '(lambda (x) (= (car x) from)) sx:dsLast))))
    (progn
      (if (/= from "") (sx:log (strcat "DSUP: KUP not found for place " (itoa (1+ (sx:i d))) " -> PE bus")))
      (sx:line u bot u sx:vPE sx:PE)
      (sx:dot u sx:vPE sx:PE)))
  (if (and kup (sx:blk-p sx:bKUP))
    (setq ob (sx:insv sx:bKUP (+ u sx:kupDx) sx:vKupIns sx:kupSc 90.0 nil sx:BL))
    (setq ob (sx:insv (sx:blk sx:bOut "SX_U_OUT") u sx:vDsOut 1.0 0.0 nil sx:BL)))
  (sx:green ob)
  ob)

(defun sx:draw-rows (draw / prev u bf xt two blkn ob xseen mem hbc)
  (setq prev nil xseen nil sx:dsLast nil sx:ugoDv 0.0)
  (foreach d draw
   (if (or (not (sx:wantP (sx:i d))) (and sx:ref-profile (= (sx:i d) 9)))
    ;; место не перестраивается: только состояние для следующих строк (перемычки «=», повтор XT)
    (progn
      (if (sx:is1 d sx:cXT)
        (progn (setq xt (sx:s (sx:c d sx:cXTtxt)))
               (if (/= xt "") (setq xseen (cons (strcase xt) xseen)))
               (setq prev d)))
      ;; отвод ДСУП не перестраивается, но следующий отвод той же КУП примыкает к нему
      (if (and (sx:dsup-p d) (sx:has d sx:cDsupFrom))
        (setq sx:dsLast (cons (cons (strcase (sx:s (sx:c d sx:cDsupFrom))) (sx:u d))
                              (vl-remove-if '(lambda (x) (= (car x) (strcase (sx:s (sx:c d sx:cDsupFrom))))) sx:dsLast)))))
   (sx:ttry (strcat "R|" (itoa (sx:i d))) (function (lambda ()
    (setq u (sx:u d) bf (sx:s (sx:c d sx:cChT)) sx:xtb sx:vXTbot)
    ;; ДСУП: без автомата и клемм, от шины PE или от своей КУП
    (if (sx:dsup-p d) (sx:draw-dsup d u draw))
    (if (and (sx:input-p d) (sx:is1 d sx:cHasLine) (not (sx:is1 d sx:cXT)) (not (sx:c d sx:cCh)))
      (progn (setq sx:xtb sx:vIN0) (sx:draw-input d u)))
    ;; линия без клеммы и канала (б/к: DALI, PE...) со своим автоматом: спуск от автомата прямо к УГО
    (if (sx:ld-ps-p d) (sx:ld-ps-ugo d u))
    (if (and (not (sx:ld-ps-p d)) (not (sx:input-p d)) (sx:is1 d sx:cHasLine) (not (sx:is1 d sx:cXT)) (not (sx:c d sx:cCh))
             (sx:has d sx:cQFown))
      (progn (setq sx:xtb (sx:qf-low u))
             ;; Phase tick handled by sx:phase-in.
             (sx:draw-ugo d u)
             (setq sx:xtb sx:vXTbot)))
    (if (and (sx:c d sx:cCh) (/= bf "="))
      (progn
        (if (sx:heat d)
          (sx:heat-channel d u)
          (if (not (sx:ld-p d)) (sx:ins "SX_CH" u sx:vChBase (list (cons "CH" (sx:s (sx:c d sx:cCh)))) sx:BL)))
        (cond
          ((sx:ld-104-p d) nil) ; спуски входят в модуль
          ((sx:is1 d sx:cXT) (sx:line u (if (sx:ld-p d) 134.6 sx:vChBase) u sx:vXTtop sx:L))
          ;; канал без клеммы (напр. датчики протечки): сразу линия к УГО
          ((sx:is1 d sx:cHasLine)
           (sx:line u sx:vChBase u sx:vXTbot sx:L)
           (sx:draw-ugo d u)))))
    (if (and (sx:is1 d sx:cXT) (not (sx:feed-p d)))   ; у ввода с питающим щитом клеммы нет
      (progn
        ;; двухуровневая клемма (XT без земли) - только когда на клемму приходят два проводника:
        ;; параллельная линия «=» или повтор номера XT; обычная клемма - XT с кружком PE
        (setq xt (sx:s (sx:c d sx:cXTtxt))
              hbc (assoc (sx:i d) sx:heat-cables)
              mem (if (not (sx:heat d)) (sx:box-members d draw))
              two (or (and sx:ref-profile (sx:is1 d sx:cJoin) (= bf "+")) (sx:heat-shared d) (and (= bf "=") prev) (and (/= xt "") (member (strcase xt) xseen))
                      (sx:is1 d sx:cLow)    ; слаботочная линия — клемма без PE
                      (sx:box-k-p d) mem)   ; v3.28: узел с коробкой — клеммы без PE, как в образце
              blkn (if two (sx:blk sx:bXT2 "SX_XT2") (sx:blk sx:bXT "SX_XT")))
        (if (/= xt "") (setq xseen (cons (strcase xt) xseen)))
        (if two (setq sx:xtb (+ sx:vXTbot 2.0)))
        (if (and (= bf "=") prev)
          (sx:bridge (sx:u prev) u sx:vXTtop sx:L))
        (setq ob (sx:insv blkn u sx:vXTtop 1.0 0.0 (list xt) sx:BL))
        (sx:xt-vis ob two)
        (sx:xt-label ob u)
        (if (sx:da-ref d) (sx:da-wire u (sx:da-ref d)))
        ;; у обычной клеммы должен быть кружок PE; если в блоке XT его нет - добавить отдельный
        (if (and (not two) (not (sx:blk-pe-p blkn)))
          (sx:insv "SX_XTPE" u sx:vXTPE 1.0 0.0 nil sx:BL))
        ;; трёхфазная линия: ещё две клеммы фаз над XT
        (if (= (sx:nph d) 3) (sx:insv "SX_XT3" u sx:vXTtop 1.0 0.0 nil sx:BL))
        ;; отвод PE (у двухуровневой клеммы земли нет)
        (if (not two)
          (progn
            (sx:line (+ u 0.7) (- sx:vXTPE 0.7) (+ u 2.5) (- sx:vXTPE 2.5) sx:PE)
            (sx:line (+ u 2.5) (- sx:vXTPE 2.5) (+ u 2.5) sx:vPE sx:PE)
            (sx:dot (+ u 2.5) sx:vPE sx:PE)))
        (if (and (not (sx:has d sx:cGrp)) (not (sx:ld-p d)) (sx:c d sx:cCh) (sx:is1 d sx:cHasLine) (not (sx:is1 d sx:cJoin)) (not (sx:heat-shared d)))
          (sx:ticks u sx:vTickLine (sx:nph d) sx:L))
        (cond
          (hbc (sx:heat-wire d hbc sx:xtb))
          ((and (sx:heat d) (= bf "R")) nil)
          ((and (sx:is1 d sx:cJoin) prev)
           (sx:hline (sx:u prev) u sx:vJoin sx:L)
           (sx:line u sx:xtb u sx:vJoin sx:L))
          ;; v3.28: первое место узла с коробкой — коробка и УГО всех мест узла
          ((and (sx:is1 d sx:cHasLine) mem)
           (sx:draw-box d mem))
          ((sx:is1 d sx:cHasLine)
           (sx:draw-ugo d u)))
        (setq prev d)))))
    (strcat "row " (sx:rowinfo d))))))

;;; ---------------------------------------------------------------- диалог
(defun sx:dcl-file ( / f)
  (cond ((setq f (findfile "SX_Schema.dcl")) f)
        ((and (getenv "SX_DclFile") (findfile (getenv "SX_DclFile"))) (getenv "SX_DclFile"))
        ((setq f (getfiled (sx:ru '(1059 1082 1072 1078 1080 1090 1077 32 1092 1072 1081 1083 32 1076 1080 1072 1083 1086 1075 1072 32 83 88 95 83 99 104 101 109 97 46 100 99 108)) "SX_Schema.dcl" "dcl" 0))
         (setenv "SX_DclFile" f) f)))

(defun sx:fill-list (key lst idx)
  (start_list key)
  (mapcar 'add_list lst)
  (end_list)
  (if lst (set_tile key (itoa idx))))

(defun sx:pt-info ()
  (if sx:inspt
    (strcat (sx:ru '(1058 1086 1095 1082 1072 32 1074 1089 1090 1072 1074 1082 1080 58 32)) (rtos (car sx:inspt) 2 1) "; " (rtos (cadr sx:inspt) 2 1))
    (sx:ru '(1058 1086 1095 1082 1072 32 1074 1089 1090 1072 1074 1082 1080 32 1085 1077 32 1091 1082 1072 1079 1072 1085 1072))))

(defun sx:on-sheet (val)
  (setq sx:si (atoi val))
  (sx:load-panels)
  (sx:fill-list "panel" sx:panels sx:pi)
  (set_tile "status" (if sx:panels "" (sx:ru '(1053 1072 32 1083 1080 1089 1090 1077 32 1085 1077 1090 32 1097 1080 1090 1086 1074 32 1074 32 1089 1090 1086 1083 1073 1094 1077 32 65 32 8212 32 1074 1099 1073 1077 1088 1080 1090 1077 32 1083 1080 1089 1090 32 171 1054 1076 1085 1086 1083 1080 1085 1077 1081 1082 1072 187 46)))))

(defun sx:dlg-save ( / n s)
  (setq n (atoi (get_tile "nsheet")))
  (if (> n 0) (setq *sx-sheet* n))
  (setq s (distof (get_tile "step") 2))
  (if (and s (> s 0)) (setq *sx-step* s))
  (setq sx:do-clear (= (get_tile "clear") "1"))
  (setq sx:lib (get_tile "lib"))
  (if (/= (get_tile "path") sx:path) (setq sx:path-typed (get_tile "path"))))

(defun sx:dialog ( / dcl id res path p)
  (if (null (setq dcl (sx:dcl-file))) (exit))
  (setq id (load_dialog dcl) res 5)
  (if (< id 0) (exit))
  (setq sx:status "")
  (while (> res 1)
    (if (not (new_dialog "sx_main" id)) (exit))
    (set_tile "path" sx:path)
    (sx:fill-list "sheet" (mapcar 'car sx:sheets) sx:si)
    (sx:fill-list "panel" sx:panels sx:pi)
    (set_tile "ptinfo" (sx:pt-info))
    (set_tile "nsheet" (itoa *sx-sheet*))
    (set_tile "step" (rtos *sx-step* 2 1))
    (set_tile "clear" (if sx:do-clear "1" "0"))
    (set_tile "lib" (if sx:lib sx:lib ""))
    (action_tile "lib" "(setq sx:lib $value)")
    (action_tile "libbrowse" "(sx:dlg-save) (done_dialog 4)")
    (set_tile "status" sx:status)
    (action_tile "path" "(setq sx:path-typed $value)")
    (action_tile "browse" "(sx:dlg-save) (done_dialog 3)")
    (action_tile "pick" "(sx:dlg-save) (done_dialog 2)")
    (action_tile "sheet" "(sx:on-sheet $value)")
    (action_tile "panel" "(setq sx:pi (atoi $value))")
    (action_tile "accept" "(sx:dlg-save) (done_dialog 1)")
    (action_tile "cancel" "(done_dialog 0)")
    (setq sx:path-typed nil sx:status "")
    (setq res (start_dialog))
    (if (and sx:path-typed (/= sx:path-typed sx:path) (/= sx:path-typed ""))
      (progn
        (if (not (sx:open-wb sx:path-typed)) (setq sx:status (sx:open-msg)))
        (if (= res 1) (setq res 5))))
    (cond
      ((= res 3)
       (setq path (getfiled (sx:ru '(1060 1072 1081 1083 32 69 120 99 101 108 32 1089 32 1086 1076 1085 1086 1083 1080 1085 1077 1081 1082 1086 1081)) (if (/= sx:path "") sx:path "") "xlsx;xlsm;xls" 0))
       (if path
         (if (sx:open-wb path)
           (setenv "SX_LastXls" path)
           (setq sx:status (sx:open-msg)))))
      ((= res 4)
       (if (setq path (getfiled (sx:ru '(1063 1077 1088 1090 1105 1078 32 1089 32 1074 1072 1096 1080 1084 1080 32 1073 1083 1086 1082 1072 1084 1080 32 40 1073 1080 1073 1083 1080 1086 1090 1077 1082 1072 41)) (if sx:lib sx:lib "") "dwg" 0))
         (setq sx:lib path)))
      ((= res 2)
       (if (setq p (getpoint (strcat "\n" (sx:ru '(1059 1082 1072 1078 1080 1090 1077 32 1083 1077 1074 1099 1081 32 1085 1080 1078 1085 1080 1081 32 1091 1075 1086 1083 32 1090 1072 1073 1083 1080 1094 1099 32 1089 1093 1077 1084 1099 58 32)))))
         (setq sx:inspt (trans p 1 0))))
      ((= res 1)
       (cond
         ((null sx:wb) (setq sx:status (sx:ru '(1042 1099 1073 1077 1088 1080 1090 1077 32 1092 1072 1081 1083 32 69 120 99 101 108 46)) res 5))
         ((null sx:inspt) (setq sx:status (sx:ru '(1059 1082 1072 1078 1080 1090 1077 32 1090 1086 1095 1082 1091 32 1074 1089 1090 1072 1074 1082 1080 32 40 1082 1085 1086 1087 1082 1072 32 171 1059 1082 1072 1079 1072 1090 1100 32 1090 1086 1095 1082 1091 187 41 46)) res 5))
         ((null sx:panels) (setq sx:status (sx:ru '(1053 1072 32 1083 1080 1089 1090 1077 32 1085 1077 1090 32 1097 1080 1090 1086 1074 32 1074 32 1089 1090 1086 1083 1073 1094 1077 32 65 32 8212 32 1074 1099 1073 1077 1088 1080 1090 1077 32 1083 1080 1089 1090 32 171 1054 1076 1085 1086 1083 1080 1085 1077 1081 1082 1072 187 46)) res 5))))))
  (unload_dialog id)
  (= res 1))

;;; ---------------------------------------------------------------- проверка перед рисованием
;;; блоки, которые понадобятся для строк к рисованию (без служебных SX_*)
(defun sx:need-blocks (draw / res spec sym)
  (setq res (list sx:bQF sx:bBUS sx:bHEAD sx:bXT))
  (foreach d draw
    (foreach dv (sx:dev-list d)
      (setq spec (sx:dev-spec (car dv)))
      (if (not (member (nth 1 spec) res)) (setq res (append res (list (nth 1 spec))))))
    (if (and (sx:is1 d sx:cHasLine) (not (sx:input-p d)) (not (sxwd:member d)))
      (progn
        (setq sym (sx:s (sx:c d sx:cSym)))
        (if (= sym "") (setq sym "BOX"))
        (if (sx:ugo-noby d sym)
          (setq sym sx:bOut)   ; нет кода УГО -> кабельный вывод
          (progn
            (setq spec (assoc sym sx:ugo))
            (if spec (setq sym (nth 1 spec)))))
        (if (not (member sym res)) (setq res (append res (list sym)))))))
  (vl-remove-if '(lambda (n) (wcmatch (strcase n) "SX_*")) res))

(defun sx:join-sep (lst sep / res)
  (setq res "")
  (foreach x lst (setq res (if (= res "") x (strcat res sep x))))
  res)

;;; строки без номера места (заполняет sx:main): (номер строки Excel ...)
(setq sx:nopos nil)

;;; предупреждения о возможных наложениях линий (список строк); ничего не рисует
(defun sx:validate-layout (recs draw / res qfids id pl lo hi key seenk prevx kn)
  (setq res '() qfids '() seenk '())
  (foreach x sx:nopos
    (setq res (cons (strcat (sx:ru '(1089 1090 1088 1086 1082 1072 32 69 120 99 101 108 32)) (itoa x) (sx:ru '(58 32 1077 1089 1090 1100 32 1076 1072 1085 1085 1099 1077 44 32 1085 1086 32 1085 1077 32 1079 1072 1076 1072 1085 32 1085 1086 1084 1077 1088 32 1084 1077 1089 1090 1072 32 45 32 1089 1090 1088 1086 1082 1072 32 1085 1077 32 1073 1091 1076 1077 1090 32 1085 1072 1088 1080 1089 1086 1074 1072 1085 1072))) res)))
  (foreach d draw
    (if (and (sx:has d sx:cQFown) (not (member (sx:s (sx:c d sx:cQFown)) qfids)))
      (setq qfids (append qfids (list (sx:s (sx:c d sx:cQFown)))))))
  ;; (1) клемма или канал без нарисованного автомата выше
  (foreach d draw
    (if (and (not (sx:has d sx:cQFown)) (or (sx:c d sx:cCh) (sx:is1 d sx:cXT))
             (not (and (sx:is1 d sx:cLow) (not (sx:has d sx:cGrp)))))   ; v3.24: слаботочная без группы — клеммы к контроллеру
      (if (not (member (sx:s (sx:c d sx:cGrp)) qfids))
        (setq res (cons (strcat (sx:ru '(1089 1090 1088 1086 1082 1072 32 69 120 99 101 108 32)) (itoa (sx:xr d)) (sx:ru '(44 32 1084 1077 1089 1090 1086 32)) (itoa (1+ (sx:i d)))
                                (sx:ru '(58 32 1082 1083 1077 1084 1084 1072 32 1080 1083 1080 32 1082 1072 1085 1072 1083 32 1073 1077 1079 32 1072 1074 1090 1086 1084 1072 1090 1072 32 1074 1099 1096 1077 32 45 32 1083 1080 1085 1080 1103 32 1087 1086 1074 1080 1089 1085 1077 1090 32 1073 1077 1079 32 1087 1080 1090 1072 1085 1080 1103 59 32 1074 1087 1080 1096 1080 1090 1077 32 1072 1074 1090 1086 1084 1072 1090 32 1074 32 69 32 1087 1077 1088 1074 1086 1081 32 1089 1090 1088 1086 1082 1080 32 1075 1088 1091 1087 1087 1099 32 1080 1083 1080 32 1087 1086 1089 1090 1072 1074 1100 1090 1077 32 1074 32 89 32 171 1074 1088 1091 1095 1085 1091 1102 187))) res)))))
  ;; (2) группы перемешаны: между местами группы стоит место из другой группы (перемычки лягут на чужие линии)
  (foreach id qfids
    (setq pl (mapcar 'sx:i (vl-remove-if-not '(lambda (d) (and (sx:content-p d) (= (sx:s (sx:c d sx:cGrp)) id))) draw)))
    (if (> (length pl) 1)
      (progn
        (setq lo (apply 'min pl) hi (apply 'max pl))
        (foreach d draw
          (if (and (sx:content-p d) (> (sx:i d) lo) (< (sx:i d) hi) (/= (sx:s (sx:c d sx:cGrp)) id))
            (progn
              (setq key (strcat id "|" (itoa (sx:i d))))
              (if (not (member key seenk))
                (setq seenk (cons key seenk)
                      res (cons (strcat (sx:ru '(1075 1088 1091 1087 1087 1072 32)) id (sx:ru '(32 40 1084 1077 1089 1090 1072 32)) (itoa (1+ lo)) "-" (itoa (1+ hi)) (sx:ru '(41 58 32 1084 1077 1078 1076 1091 32 1085 1080 1084 1080 32 1084 1077 1089 1090 1086 32)) (itoa (1+ (sx:i d)))
                                        (sx:ru '(32 40 1089 1090 1088 1086 1082 1072 32 69 120 99 101 108 32)) (itoa (sx:xr d)) (sx:ru '(41 32 1080 1079 32 1076 1088 1091 1075 1086 1081 32 1075 1088 1091 1087 1087 1099 32 1080 1083 1080 32 1073 1077 1079 32 1072 1074 1090 1086 1084 1072 1090 1072 32 45 32 1087 1077 1088 1077 1084 1099 1095 1082 1080 32 1083 1103 1075 1091 1090 32 1085 1072 32 1077 1075 1086 32 1083 1080 1085 1080 1080 59 32 1084 1077 1089 1090 1072 32 1086 1076 1085 1086 1081 32 1075 1088 1091 1087 1087 1099 32 1076 1086 1083 1078 1085 1099 32 1080 1076 1090 1080 32 1087 1086 1076 1088 1103 1076))) res)))))))))
  ;; (2а) узел КМ: проверка из книги (CI); линия шины KM-n не правее узла
  (foreach d draw
    (if (and (sx:kma-p d) (not (wcmatch (sx:s (sx:c d sx:cKMchk)) "ok*")))
      (setq res (cons (strcat (sx:ru '(1091 1079 1077 1083 32)) (sx:kma-name d) " (" (itoa (1+ (sx:i d))) "): "
                              (if (= (sx:s (sx:c d sx:cKMchk)) "") "CI = ? (patch_km.py)" (sx:s (sx:c d sx:cKMchk))))
                      res)))
    (if (and (sx:is1 d sx:cBus2) (setq kn (sx:kma-find (sx:s (sx:c d sx:cBusName)) draw))
             (< (sx:i d) (+ (sx:i kn) 3)))
      (setq res (cons (strcat (sx:ru '(1091 1079 1077 1083 32)) (sx:kma-name kn) ": " (itoa (1+ (sx:i d))) " < " (itoa (+ (sx:i kn) 4)))
                      res))))
  ;; (3) «=» стоит не рядом с предыдущей клеммой
  (setq prevx nil)
  (foreach d draw
    (if (sx:is1 d sx:cXT)
      (progn
        (if (and prevx (= (sx:s (sx:c d sx:cChT)) "=") (/= (- (sx:i d) (sx:i prevx)) 1))
          (setq res (cons (strcat (sx:ru '(1089 1090 1088 1086 1082 1072 32 69 120 99 101 108 32)) (itoa (sx:xr d)) (sx:ru '(44 32 1084 1077 1089 1090 1086 32)) (itoa (1+ (sx:i d)))
                                  (sx:ru '(58 32 171 61 187 32 1089 1090 1086 1080 1090 32 1085 1077 32 1088 1103 1076 1086 1084 32 1089 32 1087 1088 1077 1076 1099 1076 1091 1097 1077 1081 32 1082 1083 1077 1084 1084 1086 1081 32 40 1084 1077 1089 1090 1086 32)) (itoa (1+ (sx:i prevx)))
                                  (sx:ru '(41 32 45 32 1087 1077 1088 1077 1084 1099 1095 1082 1072 32 1087 1077 1088 1077 1089 1077 1095 1105 1090 32 1095 1091 1078 1080 1077 32 1083 1080 1085 1080 1080 59 32 171 61 187 32 1076 1086 1083 1078 1085 1072 32 1080 1076 1090 1080 32 1089 1088 1072 1079 1091 32 1079 1072 32 1089 1074 1086 1077 1081 32 1083 1080 1085 1080 1077 1081))) res)))
        (setq prevx d))))
  (reverse res))

;;; список проблем (строки) или nil; ничего не рисует и не меняет в чертеже
(defun sx:validate (panel recs draw / probs miss0 found reasons st seenpos seenxt item key)
  (setq probs '())
  (cond ((or (null panel) (null recs))
         (setq probs (cons (strcat (sx:ru '(1097 1080 1090 32 1085 1077 32 1085 1072 1081 1076 1077 1085 32 1074 32 1076 1072 1085 1085 1099 1093 58 32)) (sx:s panel)) probs)))
        ((and (null draw) (not sxpr:details))
         (setq probs (cons (sx:ru '(1085 1077 1090 32 1089 1090 1088 1086 1082 32 1082 32 1088 1080 1089 1086 1074 1072 1085 1080 1102 32 40 100 114 97 119 61 49 41)) probs))))
  (if draw
    (progn
      ;; (а) блоки: нет ни в чертеже, ни в библиотеке -> заглушки SX_*
      (setq miss0 (vl-remove-if '(lambda (n) (tblsearch "BLOCK" n)) (sx:need-blocks draw)))
      (sx:lib-fix)
      (if miss0
        (progn
          (setq found (if (and sx:lib (/= sx:lib "")) (sx:lib-found sx:lib miss0)))
          (foreach n miss0
            (if (not (member n found))
              (setq probs (cons (strcat (sx:ru '(1073 1083 1086 1082 32 1085 1077 32 1085 1072 1081 1076 1077 1085 32 1074 32 1095 1077 1088 1090 1077 1078 1077 32 1080 32 1073 1080 1073 1083 1080 1086 1090 1077 1082 1077 44 32 1073 1091 1076 1077 1090 32 1079 1072 1075 1083 1091 1096 1082 1072 58 32)) n) probs))))))
      ;; (б) строки: статус AE, фаза и мощность у строки с линией
      (foreach d draw
        (setq reasons '() st (sx:s (sx:c d sx:cStat)))
        (if (/= st "") (setq reasons (list (strcat (sx:ru '(1089 1090 1072 1090 1091 1089 58 32)) st))))
        (if (sx:has d sx:cLine)
          (progn
            (if (not (sx:has d sx:cPh)) (setq reasons (append reasons (list (sx:ru '(1085 1077 1090 32 1092 1072 1079 1099))))))
            (if (and (not (sx:has d sx:cPow)) (not (sx:dsup-p d)) (not (sx:is1 d sx:cLow))) (setq reasons (append reasons (list (sx:ru '(1085 1077 1090 32 1084 1086 1097 1085 1086 1089 1090 1080))))))))
        (if reasons
          (setq probs (cons (strcat (sx:ru '(1089 1090 1088 1086 1082 1072 32 69 120 99 101 108 32)) (itoa (sx:xr d)) (sx:ru '(44 32 1084 1077 1089 1090 1086 32)) (itoa (1+ (sx:i d))) ": "
                                    (sx:join-sep reasons ", "))
                            probs))))
      ;; дубли номеров мест (по всем строкам: колонка таблицы строится у каждой) и клемм (по строкам к рисованию)
      (setq seenpos '() seenxt '())
      (foreach d recs
        (setq key (sx:i d) item (assoc key seenpos))
        (if item
          (setq seenpos (subst (append item (list (sx:xr d))) item seenpos))
          (setq seenpos (cons (list key (sx:xr d)) seenpos))))
      (foreach d draw
        (if (and (sx:is1 d sx:cXT) (sx:has d sx:cXTtxt))
          (progn
            (setq key (strcase (sx:s (sx:c d sx:cXTtxt))) item (assoc key seenxt))
            (if item
              (setq seenxt (subst (append item (list (sx:xr d))) item seenxt))
              (setq seenxt (cons (list key (sx:xr d)) seenxt))))))
      (foreach item (reverse seenpos)
        (if (> (length item) 2)
          (setq probs (cons (strcat (sx:ru '(1076 1074 1072 32 1084 1077 1089 1090 1072 32 1089 32 1086 1076 1085 1080 1084 32 1085 1086 1084 1077 1088 1086 1084 32)) (itoa (1+ (car item))) (sx:ru '(32 40 1089 1090 1088 1086 1082 1080 32 69 120 99 101 108 32))
                                    (sx:join-sep (mapcar 'itoa (cdr item)) ", ")
                                    (sx:ru '(41 58 32 1083 1080 1085 1080 1080 32 1080 32 1090 1072 1073 1083 1080 1094 1072 32 1083 1103 1075 1091 1090 32 1076 1088 1091 1075 32 1085 1072 32 1076 1088 1091 1075 1072 59 32 1088 1072 1079 1085 1077 1089 1080 1090 1077 32 1087 1086 32 1088 1072 1079 1085 1099 1084 32 1084 1077 1089 1090 1072 1084 32 1080 1083 1080 32 1087 1086 1089 1090 1072 1074 1100 1090 1077 32 1074 32 89 32 171 1074 1088 1091 1095 1085 1091 1102 187 32 1083 1080 1096 1085 1077 1081 32 1089 1090 1088 1086 1082 1077)))
                            probs))))
      (foreach item (reverse seenxt)
        (if (> (length item) 2)
          (setq probs (cons (strcat (sx:ru '(1076 1091 1073 1083 1100 32 1082 1083 1077 1084 1084 1099 32)) (car item) (sx:ru '(32 40 1089 1090 1088 1086 1082 1080 32))
                                    (sx:join-sep (mapcar 'itoa (cdr item)) ", ") ")")
                            probs))))
      ;; наложения линий: клемма без автомата, перемешанные группы, «=» не рядом, строки без номера места
      (foreach p (sx:validate-layout recs draw) (setq probs (cons p probs)))))
  (reverse probs))

;;; вывод в командную строку (первые 30) и в журнал (все)
(defun sx:report (probs / k)
  (princ (strcat "\n" (sx:ru '(1055 1088 1086 1074 1077 1088 1082 1072 32 1087 1077 1088 1077 1076 32 1088 1080 1089 1086 1074 1072 1085 1080 1077 1084 44 32 1085 1072 1081 1076 1077 1085 1086 32 1087 1088 1086 1073 1083 1077 1084 58 32)) (itoa (length probs))))
  (sx:log (strcat "CHECK problems: " (itoa (length probs))))
  (setq k 0)
  (foreach p probs
    (if (< k 30) (princ (strcat "\n  " p)))
    (sx:log (strcat "CHECK " p))
    (setq k (1+ k)))
  (if (> k 30) (princ (strcat "\n  ... +" (itoa (- k 30)) " (see SX_log.txt)"))))

;;; T = рисовать (Enter = Yes)
(defun sx:ask-go ( / r)
  (initget "Yes No")
  (setq r (getkword (strcat "\n" (sx:ru '(1056 1080 1089 1086 1074 1072 1090 1100 32 1074 1089 1105 32 1088 1072 1074 1085 1086 63 32 91 1044 1072 47 1053 1077 1090 93 32 60 1044 1072 62 32 40 89 101 115 47 78 111 41 58 32)))))
  (/= r "No"))

;;; Снимок хранится в DWG, без пути к временным файлам. Цветные рамки grdraw не печатаются.
(defun sx:signature (value / code hash)
  (setq hash 0)
  (foreach code (vl-string->list (sx:str value)) (setq hash (rem (+ (* hash 131) code) 16000057)))
  hash)
(defun sx:row-state (d / line)
  (setq line (sx:s (sx:c d sx:cLine)))
  (list (sx:i d) (sx:u d) (1+ (sx:sheet (sx:i d))) (substr line 1 80)
    (sx:signature (mapcar '(lambda (col) (sx:c d col)) '(17 18 19 20 21 22 38 63 64 77 78 88 89)))
    (sx:signature (cons (sx:aux-for d) (mapcar '(lambda (col) (sx:c d col)) '(4 7 8 9 10 11 33 36 44 56 57 58 60 61 62 83 85 86))))
    (sx:signature (mapcar '(lambda (col) (sx:c d col)) '(15 16 34 35 40 51 59)))
    (sx:signature (list (sxpr:at (sx:i d)) (assoc (sx:clean (sx:c d sx:cMod)) sxpr:modules)
                        (mapcar 'sx:node-find (sx:node-chain (sx:node-of d)))))))
;;; CL:CR читаются из тех же строк «Однолинейки». Сначала проверяем физический
;;; порядок Excel, до сортировки по B. На выходе — параметры для sxpr:bind.
(defun sxpr:problem (key msg)
  (sx:node-problem (strcat (sx:ru '(1054 1076 1085 1086 1083 1080 1085 1077 1081 1082 1072)) " " key " - " msg)))
(defun sxpr:code (name / v)
  (setq v (strcase (sx:clean name)))
  (cond ((member v (list "SPD" (sx:ru '(1059 1047 1048 1055)))) "SPD")
        ((member v (list "KV" (strcase (sx:ru '(1042 1074 1086 1076 32 75 86))))) "KV")
        ((member v (list "UPS" (sx:ru '(1048 1041 1055)))) "UPS")
        ((member v '("HEATINGBOX" "HB")) "HB")))
(defun sxpr:field (rows off col / row)
  (if (and rows (setq row (nth off rows))) (sx:clean (nth (1- col) row)) ""))
(defun sxpr:params (rows code / a b)
  (setq a (sxpr:field rows 0 sx:cTag) b (sxpr:field rows 1 sx:cTag))
  (cond
    ((= code "SPD")
     (list a (sxpr:field rows 0 sx:cRating) b (sxpr:field rows 1 sx:cRating)))
    ((= code "KV")
     (list b (sxpr:field rows 1 sx:cRating) (sxpr:field rows 1 sx:cLabel)
           a (sxpr:field rows 0 sx:cRating)))
    ((= code "UPS")
     (list a (sxpr:field rows 0 sx:cRating) (sxpr:field rows 5 sx:cTag) (sxpr:field rows 5 sx:cRating)
           (sxpr:field rows 2 sx:cTag) (sxpr:field rows 3 sx:cTag) b (sxpr:field rows 4 sx:cTag)
           (sxpr:value (nth 1 rows) (1- sx:cLabel) (sx:ru '(1053 1072 32 1048 1041 1055)))
           (sxpr:value (nth 4 rows) (1- sx:cLabel) (sx:ru '(1054 1090 32 1048 1041 1055)))))))
;;; У HeatingBOX занятые аппаратом строки сохраняются. Вторую подпись нельзя забирать
;;; у соседнего модуля, даже если его номер места идёт следом.
(defun sxpr:hb-params (rows r / mode label2 mid second)
  (setq mode (sxpr:field rows 0 sx:cQty) mid (sxpr:field rows 0 sx:cMod)
        second (cadr rows))
  (if (and second (/= mid "") (= (caar rows) (car second))
           (= mid (sxpr:field rows 1 sx:cMod)))
    (if (and (numberp (cadr second)) (= (cadr second) (1+ (cadar rows))))
      (setq label2 (sxpr:field rows 1 sx:cLabel))
      (sxpr:problem (strcat "B" (itoa (1+ r))) (sx:ru '(1053 1072 1088 1091 1096 1077 1085 1072 32 1085 1091 1084 1077 1088 1072 1094 1080 1103 32 1084 1077 1089 1090 32 72 101 97 116 105 110 103 66 79 88 46)))))
  (list (if (= mode "") 4 mode) (sxpr:field rows 0 sx:cLabel) (sx:s label2)))
(defun sxpr:direct (rows r panel code / pos off row key bad required qty)
  (setq pos (cadar rows) off 0)
  (cond
    ((not code)
     (sxpr:problem (strcat "CL" (itoa r)) (sx:ru '(1053 1077 1080 1079 1074 1077 1089 1090 1085 1099 1081 32 1090 1080 1087 32 1091 1079 1083 1072 46))) nil)
    ((or (not (numberp pos)) (< pos 1) (> pos 1000000) (/= pos (fix pos)))
     (sxpr:problem (strcat "B" (itoa r)) (sx:ru '(1059 1082 1072 1078 1080 1090 1077 32 1094 1077 1083 1086 1077 32 1087 1086 1083 1086 1078 1080 1090 1077 1083 1100 1085 1086 1077 32 1084 1077 1089 1090 1086 46))) nil)
    ((= code "HB") (append (list panel code pos) (sxpr:hb-params rows r)))
    (T
     (repeat (sxpr:width code)
       (setq row (nth off rows) key (itoa (+ r off))
             required (not (or (and (= code "SPD") (= off 2)) (and (= code "UPS") (= off 3)))))
       (cond
         ((or (not row) (/= panel (sx:s (car row))) (not (numberp (cadr row))) (/= (cadr row) (+ pos off)))
          (sxpr:problem (strcat "A" key ":B" key) (sx:ru '(1053 1091 1078 1085 1099 32 1089 1086 1089 1077 1076 1085 1080 1077 32 1089 1090 1088 1086 1082 1080 32 1086 1076 1085 1086 1075 1086 32 1097 1080 1090 1072 32 1089 32 1087 1086 1089 1083 1077 1076 1086 1074 1072 1090 1077 1083 1100 1085 1099 1084 1080 32 1084 1077 1089 1090 1072 1084 1080 46)))
          (setq bad T))
         ((and (> off 0) (/= (sxpr:field rows off sx:cNode) ""))
          (sxpr:problem (strcat "CL" key) (sx:ru '(1059 1082 1072 1078 1080 1090 1077 32 1091 1079 1077 1083 32 1090 1086 1083 1100 1082 1086 32 1074 32 1087 1077 1088 1074 1086 1081 32 1089 1090 1088 1086 1082 1077 46)))
          (setq bad T))
         ((and required (= (sxpr:field rows off sx:cTag) ""))
          (sxpr:problem (strcat "CN" key) (sx:ru '(1047 1072 1087 1086 1083 1085 1080 1090 1077 32 1086 1073 1086 1079 1085 1072 1095 1077 1085 1080 1077 32 1072 1087 1087 1072 1088 1072 1090 1072 46)))
          (setq bad T))
         ((and (= code "SPD") (< off 2) (/= (setq qty (sxpr:field rows off sx:cQty)) "")
               (or (<= (sx:n qty) 0) (/= (sx:n qty) (fix (sx:n qty)))))
          (sxpr:problem (strcat "CQ" key) (sx:ru '(1059 1082 1072 1078 1080 1090 1077 32 1094 1077 1083 1086 1077 32 1087 1086 1083 1086 1078 1080 1090 1077 1083 1100 1085 1086 1077 32 1082 1086 1083 1080 1095 1077 1089 1090 1074 1086 32 1080 1083 1080 32 1086 1089 1090 1072 1074 1100 1090 1077 32 1087 1091 1089 1090 1099 1084 32 1076 1083 1103 32 1090 1088 1105 1093 32 1072 1087 1087 1072 1088 1072 1090 1086 1074 46)))
          (setq bad T)))
       (setq off (1+ off)))
     (if (not bad) (append (list panel code pos) (sxpr:params rows code))))))
(defun sxpr:read (panel data / rows r name item result)
  (setq rows data r sx:rowBase)
  (while rows
    (if (and (= panel (sx:s (caar rows))) (/= (setq name (sxpr:field rows 0 sx:cNode)) "")
             (setq item (sxpr:direct rows r panel (sxpr:code name))))
      (setq result (cons item result)))
    (setq rows (cdr rows) r (1+ r)))
  (reverse result))
(defun sxpr:width (code) (cond ((= code "KV") 2) ((= code "UPS") 6) ((= code "SPD") 3) (T 0)))
(defun sxpr:size (item) (if (= "KNX" (cadr item)) (nth 3 item) (sxpr:width (cadr item))))
(defun sxpr:at (i)
  (vl-some '(lambda (a) (if (<= 0 (- (1+ i) (car a)) (1- (sxpr:size a))) a)) sxpr:details))
(defun sxpr:on-sheet (s)
  (vl-remove-if-not '(lambda (a) (= s (sx:sheet (1- (car a))))) sxpr:details))
(defun sxpr:busy (d)
  (and d (or (vl-some '(lambda (col) (sx:has d col)) '(4 6 9 10 11 14 15 16 18 36))
             (not (member (sx:clean (sx:c d 5)) '("" "-")))
             (not (member (sx:clean (sx:c d 12)) '("" "-")))
             (sx:is1 d sx:cXT) (sx:is1 d sx:cHasLine) (sx:kma-p d))))
;;; Валидируем только реальные строки. Не достраиваем отсутствующие места по соседним номерам.
(defun sxpr:check-slots (recs / item first i used d key prev)
  ;; Явно отмеченный HeatingBOX не должен собираться из разрозненных строк Excel.
  (foreach item sxpr:modules
    (setq prev nil)
    (foreach d recs
      (if (= (car item) (sx:clean (sx:c d sx:cMod)))
        (progn
          (if (and prev (or (/= (sx:i d) (1+ (sx:i prev))) (/= (sx:xr d) (1+ (sx:xr prev)))))
            (sxpr:problem (strcat "B" (itoa (sx:xr d))) (sx:ru '(1053 1091 1078 1085 1099 32 1089 1086 1089 1077 1076 1085 1080 1077 32 1089 1090 1088 1086 1082 1080 32 1086 1076 1085 1086 1075 1086 32 1084 1086 1076 1091 1083 1103 32 72 101 97 116 105 110 103 66 79 88 46))))
          (setq prev d)))))
  (foreach item sxpr:details
    (setq i (1- (car item)) first (assoc i recs))
    (repeat (sxpr:size item)
      (setq d (assoc i recs) key (strcat (cadr item) "/" (itoa (1+ i))))
      (cond
        ((or (not d) (not first) (not (numberp (sx:xr d))) (not (numberp (sx:xr first)))
             (< (sx:xr first) sx:rowBase) (/= (sx:xr d) (+ (sx:xr first) (- i (sx:i first))))
             (/= (sx:c d sx:cPanel) (sx:c first sx:cPanel)) (/= (sx:c d sx:cPos) (1+ i)))
         (sxpr:problem key (sx:ru '(1053 1077 1090 32 1087 1086 1089 1083 1077 1076 1086 1074 1072 1090 1077 1083 1100 1085 1086 1081 32 1089 1090 1088 1086 1082 1080 32 1097 1080 1090 1072 32 1076 1083 1103 32 1101 1090 1086 1075 1086 32 1084 1077 1089 1090 1072 46))))
        ((or (member i used) (sxpr:busy d)
             (vl-some '(lambda (p) (and (= i (sx:i p)) (/= (sx:xr d) (sx:xr p))
                                        (= (sx:c d sx:cPanel) (sx:c p sx:cPanel)))) recs))
         (sxpr:problem (strcat "B" (itoa (sx:xr d))) (strcat (sx:ru '(1047 1072 1085 1103 1090 1086 32 1084 1077 1089 1090 1086 32)) (itoa (1+ i))))))
      (setq used (cons i used) i (1+ i)))))
(defun sxpr:check (draw / item code vals key i j s ds ups kv d idx ref name spans pair)
  (if sxpr:details
    (progn
      (foreach d draw
        (if (or (sx:content-p d) (sx:has d sx:cLine))
          (progn
            (foreach pair '(33 34)
              (if (sx:has d pair)
                (setq spans (sx:span-add (strcat (itoa pair) "/" (sx:clean (sx:c d pair))) (sx:i d) spans))))
            (foreach ref (sx:node-chain (sx:node-of d))
              (setq spans (sx:span-add (strcat "N/" ref) (sx:i d) spans))))))
      (foreach item sxpr:details
        (setq code (cadr item) vals (nth 2 item) i (1- (car item)) j (+ i -1 (sxpr:size item))
              s (sx:sheet i) key (strcat code "/" (itoa (car item)))
              ds (vl-remove-if-not '(lambda (a) (= s (sx:sheet (sx:i a)))) draw))
        (if (and (= code "KNX")
                 (vl-some '(lambda (a) (= (strcase (sx:clean (sx:c a sx:cQFown))) (strcase (cadar vals)))) draw))
          (sxpr:problem key "QF duplicate"))
        (if (/= s (sx:sheet j)) (sxpr:problem key (sx:ru '(1059 1079 1077 1083 32 1087 1077 1088 1077 1089 1077 1082 1072 1077 1090 32 1075 1088 1072 1085 1080 1094 1091 32 1083 1080 1089 1090 1072 46 32 1042 1099 1073 1077 1088 1080 1090 1077 32 1076 1088 1091 1075 1080 1077 32 1089 1074 1086 1073 1086 1076 1085 1099 1077 32 1084 1077 1089 1090 1072 46))))
        (if (vl-some '(lambda (span) (and (< (cadr span) i) (> (caddr span) j))) spans)
          (sxpr:problem key (sx:ru '(1052 1077 1089 1090 1072 32 1074 1085 1091 1090 1088 1080 32 1079 1072 1085 1103 1090 1086 1081 32 1075 1088 1091 1087 1087 1099 44 32 1084 1086 1076 1091 1083 1103 32 1080 1083 1080 32 1082 1072 1089 1082 1072 1076 1072 46))))
        (if (vl-some '(lambda (p) (or (and (sx:kma-p p) (<= 1 (- i (sx:i p)) 2))
                                      (and (sx:input-p p) (< i (+ 2 (sx:i p)))))) ds)
          (sxpr:problem key (sx:ru '(1047 1076 1077 1089 1100 32 1088 1072 1089 1087 1086 1083 1086 1078 1077 1085 32 1074 1074 1086 1076 32 1080 1083 1080 32 1082 1086 1085 1090 1072 1082 1090 1086 1088 46 32 1055 1088 1086 1074 1077 1088 1100 1090 1077 32 1089 1074 1086 1073 1086 1076 1085 1099 1077 32 1084 1077 1089 1090 1072 46))))
        (cond
          ((= code "KV")
           (if (= (nth 3 vals) "") (sxpr:problem key (sx:ru '(1059 1082 1072 1078 1080 1090 1077 32 1086 1073 1086 1079 1085 1072 1095 1077 1085 1080 1077 32 1074 1074 1086 1076 1085 1086 1075 1086 32 1072 1074 1090 1086 1084 1072 1090 1072 32 1074 32 67 78 46))))
           (if (or (member s kv) (member s ups)
                   (vl-some '(lambda (p) (and (< (sx:i p) i) (sx:content-p p) (not (sx:input-p p)))) ds))
             (sxpr:problem key (sx:ru '(1056 1072 1079 1084 1077 1089 1090 1080 1090 1077 32 1074 1074 1086 1076 1085 1086 1077 32 1088 1077 1083 1077 32 1087 1077 1088 1077 1076 32 1086 1090 1093 1086 1076 1103 1097 1080 1084 1080 32 1072 1087 1087 1072 1088 1072 1090 1072 1084 1080 32 1080 32 1048 1041 1055 46))))
           (setq kv (cons s kv)))
          ((= code "UPS")
           (setq name (strcase (nth 5 vals)))
           (if (= name "") (setq name (sx:ru '(1048 1041 1055))))
           (if (or (member s ups)
                   (vl-some '(lambda (p) (or (sx:kma-p p) (sx:node-of p)
                    (and (sx:is1 p sx:cBus2) (sx:has p sx:cQFown)
                         (or (< (sx:i p) j) (/= (strcase (sx:clean (sx:c p 4))) name))))) ds))
             (sxpr:problem key (sx:ru '(1050 1086 1085 1092 1083 1080 1082 1090 32 1074 1090 1086 1088 1086 1081 32 1096 1080 1085 1099 46 32 1055 1088 1086 1074 1077 1088 1100 1090 1077 32 1080 1084 1103 32 1080 32 1088 1072 1089 1087 1086 1083 1086 1078 1077 1085 1080 1077 32 1083 1080 1085 1080 1081 32 1048 1041 1055 46))))
           (setq ups (cons s ups))))))))
;;; Подписи попадают в те же ячейки SX_TCOL, что и у обычных линий.
(defun sxpr:caption (i / item vals off code)
  (if (setq item (sxpr:at i))
    (progn
      (setq vals (nth 2 item) off (- (1+ i) (car item)) code (cadr item))
      (cond
        ((and (= code "KNX") (= off (fix (/ (sxpr:size item) 2)))) (list (cadar vals) "KNX"))
        ((= code "KV") (if (zerop off) (list (nth 3 vals) (sx:ru '(1042 1074 1086 1076 1085 1086 1081 32 1072 1074 1090 1086 1084 1072 1090))) (list (car vals) (sx:ru '(1056 1077 1083 1077 32 1085 1072 1087 1088 1103 1078 1077 1085 1080 1103)))))
        ((= code "UPS") (cond ((zerop off) (list (nth 8 vals) (sx:ru '(1055 1080 1090 1072 1085 1080 1077 32 1048 1041 1055))))
                              ((= off 4) (list (nth 9 vals) (sx:ru '(1042 1086 1079 1074 1088 1072 1090 32 1086 1090 32 1048 1041 1055))))
                              ((= off 2) (list (nth 4 vals) (sx:ru '(1041 1072 1081 1087 1072 1089))))))
        ((and (= code "SPD") (= off 1)) (list (nth 2 vals) (sx:ru '(1059 1047 1048 1055))))))))
(defun sxpr:bind (rows recs / row key code pos d mid model used mode)
  (setq sxpr:details nil sxpr:modules nil)
  (foreach row rows
    (setq code (strcase (sx:clean (nth 1 row))) pos (sx:n (nth 2 row))
          key (strcat code "/" (sx:s pos)))
    (cond
      ((or (< pos 1) (> pos 1000000) (/= pos (fix pos)) (member key used))
        (sxpr:problem key (sx:ru '(1055 1088 1086 1074 1077 1088 1100 1090 1077 32 1084 1077 1089 1090 1086 32 1080 1083 1080 32 1087 1086 1074 1090 1086 1088 32 1079 1072 1087 1080 1089 1080 46))))
      ((member code '("KV" "UPS" "SPD"))
       (setq sxpr:details (cons (list (fix pos) code (mapcar 'sx:clean (sx:head (cdddr row) 10))) sxpr:details)))
      ((= code "HB")
       (setq d (assoc (1- (fix pos)) recs) mid (if d (sx:clean (sx:c d sx:cMod)))
             model (if d (sx:clean (sx:c d sx:cModel))) mode (sx:n (nth 3 row)))
       (cond
         ((or (not d) (= mid "") (not (sx:is1 d sx:cDraw))
              (not (or (sx:heat-model model) (sx:heat-model (sx:c d 12))))
              (vl-some '(lambda (p) (and (< (sx:i p) (sx:i d)) (= mid (sx:clean (sx:c p sx:cMod))))) recs))
          (sxpr:problem key (sx:ru '(1058 1088 1077 1073 1091 1077 1090 1089 1103 32 1087 1077 1088 1074 1086 1077 32 1084 1077 1089 1090 1086 32 1084 1086 1076 1091 1083 1103 32 72 101 97 116 105 110 103 66 79 88 46))))
         ((not (or (= mode 1) (= mode 4) (null (nth 3 row)))) (sxpr:problem key (sx:ru '(1044 1086 1087 1091 1089 1090 1080 1084 1086 32 52 32 1080 1083 1080 32 49 32 1082 1072 1085 1072 1083 32 1085 1072 32 1082 1072 1073 1077 1083 1100 46))))
         (t (setq sxpr:modules (cons (list mid (if (= mode 1) 1 4) (sx:clean (nth 4 row)) (sx:clean (nth 5 row))) sxpr:modules)))))
      (t (sxpr:problem key (sx:ru '(1053 1077 1080 1079 1074 1077 1089 1090 1085 1099 1081 32 1090 1080 1087 32 1091 1079 1083 1072 46)))))
    (setq used (cons key used)))
  (if sxpr:details
    (setq sxpr:details
      (vl-sort sxpr:details
        '(lambda (a b) (if (= (car a) (car b)) (< (cadr a) (cadr b)) (< (car a) (car b))))))))
(defun sxpr:heat-mode (d / row)
  (if (setq row (assoc (sx:clean (sx:c d sx:cMod)) sxpr:modules)) (cadr row) 4))
(defun sxpr:heat-label (d / row txt)
  (if (and (setq row (assoc (sx:clean (sx:c d sx:cMod)) sxpr:modules)) (= 4 (cadr row))
           (/= (setq txt (nth (if (> (sx:n (sx:c d sx:cCh)) 4) 3 2) row)) "")) txt))
(defun sxpr:warn-cables (draw / seen d key)
  (foreach d draw
    (if (and (sx:heat d) (= (sxpr:heat-mode d) 4) (not (sxpr:heat-label d))
             (not (member (setq key (sx:s (sx:c d sx:cMod))) seen)))
      (progn
        (sx:announce (strcat "HeatingBOX " key (sx:ru '(46 32 1054 1073 1097 1080 1081 32 1082 1072 1073 1077 1083 1100 32 1087 1086 32 52 32 1082 1072 1085 1072 1083 1072 46 32 1055 1088 1086 1074 1077 1088 1100 1090 1077 32 81 32 1080 1083 1080 32 1079 1072 1076 1072 1081 1090 1077 32 1087 1086 1076 1087 1080 1089 1080 32 1074 32 67 82 32 1085 1072 32 1087 1077 1088 1074 1099 1093 32 1076 1074 1091 1093 32 1089 1090 1088 1086 1082 1072 1093 32 1084 1086 1076 1091 1083 1103 46))))
        (setq seen (cons key seen))))))
;;; Встроенные узлы занимают заранее проверенные места. Координата x — ось первого столбца.
;;; Каждый узел и его шины относятся к S|лист. Ручная вставка SXDETAIL независима.
(defun sxpr:axis (item) (* (+ 0.5 (sx:slot (1- (car item)))) *sx-step*))
(defun sxpr:ups-on (s) (vl-some '(lambda (p) (= (cadr p) "UPS")) (sxpr:on-sheet s)))
(defun sxpr:value (vals n fallback / v)
  (if (= (setq v (sx:clean (nth n vals))) "") fallback v))

;;; Подпись по центру (1) или правому краю (2). Длинная маркировка остаётся в своих местах.
(defun sxpr:label (x y h str width align / pt data box len)
  (if (/= (setq str (sx:clean str)) "")
    (progn
      (setq pt (sx:pt x y)
            data (list '(0 . "TEXT") (cons 8 sx:T) (cons 10 pt) (cons 40 h)
                       (cons 1 (sx:gost str)) (cons 7 sx:style) (cons 50 sx:ang))
            box (textbox data) len (if box (- (caadr box) (caar box)) (* h 0.8 (strlen str))))
      (if (> len width) (setq data (append data (list (cons 41 (/ width len))))))
      (entmake (append data (list (cons 72 align) (cons 11 pt) '(73 . 2)))))))

;;; Участок шин между вводом и реле или от выхода реле. На коротком участке нет стрелки
;;; за границей разрыва. Подпись укладывается между засечками даже на первом месте.
(defun sxpr:rail (a b vl vn name more / y lay)
  (if (> b a)
    (progn
      (foreach y (list vl vn)
        (setq lay (if (= y vl) sx:L sx:LN))
        (sx:line a y b y lay)
        (sx:line a (- y 1.5) a (+ y 1.5) sx:L)
        (if more (sx:arr b y 1 sx:L) (sx:line b (- y 1.5) b (+ y 1.5) sx:L))
        (if (and (= y vl) (< (- b a) 12.0))
          (sx:text-fit (- b 13.0) (+ y 1.9) 2.5 name sx:T 12.0)
          (sx:text-fit (+ a 1.0) (+ y 1.1) 2.5 (if (= y vl) name "N") sx:T (- b a 2.5)))))))

(defun sxpr:mainbus (s us ue / relays p x start)
  (setq relays (vl-remove-if-not '(lambda (item) (= "KV" (cadr item))) (sxpr:on-sheet s)))
  (if (not relays)
    (sx:bus us ue sx:vBusL sx:vBusN "L1,L2,L3")
    (progn
      (setq start (+ us 3.0))
      (foreach p (vl-sort relays '(lambda (a b) (< (car a) (car b))))
        (setq x (sxpr:axis p))
        (sxpr:rail start (+ x 8.0) sx:vBusL sx:vBusN "L1,L2,L3" nil)
        ;; QF и KV соединены только нижней петлёй. Сквозная линия здесь шунтировала бы KV.
        ;; На выходе KV начало нейтрали сдвинуто вправо от вертикали фазы.
        (setq start (+ x *sx-step* 4.0))
        (sx:line (+ x *sx-step*) sx:vBusL start sx:vBusL sx:L))
      (sxpr:rail start (- ue 1.0) sx:vBusL sx:vBusN "L1,L2,L3" T))))

;;; Условное обозначение автомата на уровне остальных автоматов в щите.
;;; Питающая точка ИБП может лежать на короткой перемычке ниже второй шины.
(defun sxpr:breaker (x top bot name rating / y low parts n)
  (setq y (- sx:vQFins sx:vQFcontact) low (- y 6.7)
        parts (sx:qf-vals name rating)
        n (if (member (nth 1 parts) '("3P" "4P")) 3 1))
  (sx:line x top x y sx:L)
  (sx:dot x top sx:L)
  (sx:line (- x 0.45) (- y 0.45) (+ x 0.45) (+ y 0.45) sx:L)
  (sx:line (- x 0.45) (+ y 0.45) (+ x 0.45) (- y 0.45) sx:L)
  (sx:line (- x 3.4) (- y 0.6) x low sx:L)
  (sx:line (- x 2.4) (- y 2.4) (- x 3.3) (- y 2.9) sx:L)
  (sx:line (- x 3.3) (- y 2.9) (- x 2.3) (- y 4.7) sx:L)
  (sx:line (- x 2.3) (- y 4.7) (- x 1.4) (- y 4.2) sx:L)
  (sx:line x low x bot sx:L)
  (sx:ticks x (- low 5.3) n sx:L)
  (sxpr:label (- x 1.6) (+ y 10.1) 2.5 name 7.6 2)
  (sxpr:label (- x 1.6) (+ y 7.0) 2.5 (nth 1 parts) 7.6 2)
  (sxpr:label (- x 1.6) (+ y 3.9) 2.5 (nth 2 parts) 7.6 2)
  (sxpr:label (+ x 6.5) (+ y 3.9) 2.2 (nth 3 parts) 5.4 1))

(defun sxpr:relay (x vals / xr y yn)
  (setq xr (+ x *sx-step*) y (- sx:vBusL 35.5) yn (- y 12.0))
  (sxpr:breaker x sx:vBusL sx:inLow (nth 3 vals) (nth 4 vals))
  (sx:dot (+ x 3.0) sx:vBusN sx:LN)
  (sx:line (+ x 3.0) sx:vBusN (+ x 3.0) yn sx:LN)
  (sx:line (+ x 3.0) yn x (- yn 3.0) sx:LN)
  (sx:line x sx:inLow xr sx:inLow sx:L)
  (sx:line xr sx:inLow xr (- y 3.0) sx:L)
  (sx:dot xr (- y 8.0) sx:L)
  (sx:ticks xr (- sx:vBusL 94.5) 3 sx:L)
  (sx:rect (- xr 6.0) (- y 3.0) (+ xr 6.0) (+ y 3.0) sx:L)
  (sxpr:label (- xr 7.0) y 2.5 (sxpr:value vals 0 "KV") 9.0 2)
  (sxpr:label xr y 2.3 (sxpr:value vals 1 "< U <") 10.5 1)
  (sxpr:label (- xr 1.8) (- y 10.5) 2.2 (nth 2 vals) 13.5 2)
  (sx:line xr (+ y 3.0) xr sx:vBusL sx:L)
  (sx:dot xr (+ y 7.0) sx:L)
  (sx:ticks xr (+ y 14.5) 3 sx:L))

;;; Ответвление от основной шины через предохранитель и разрядник на землю.
;;; Точка отбора всегда на том же участке шины, что и все три места УЗИП.
(defun sxpr:surge (x vals / a b y k)
  (setq a (+ x *sx-step*) b (+ a *sx-step*) y (- sx:vBusL 26.0))
  (sx:dot b sx:vBusL sx:L)
  (sx:line b sx:vBusL b y sx:L)
  (sx:line b y a y sx:L)
  (sx:line a y a (- y 6.0) sx:L)
  (sx:rect (- a 1.2) (- y 6.0) (+ a 1.2) (- y 14.0) sx:L)
  (sxpr:label (- a 3.6) (- y 8.5) 2.5 (sxpr:value vals 0 "FU") 24.0 2)
  (sxpr:label (- a 3.6) (- y 12.0) 2.4 (nth 1 vals) 24.0 2)
  (sx:line a (- y 14.0) a (- y 22.0) sx:L)
  (sx:rect (- a 2.0) (- y 22.0) (+ a 2.0) (- y 32.0) sx:L)
  (sx:line a (- y 23.3) a (- y 30.0) sx:L)
  (foreach k '(-1.1 1.1) (sx:line (+ a k) (- y 27.8) a (- y 30.0) sx:L))
  (sxpr:label (- a 3.6) (- y 25.0) 2.5 (sxpr:value vals 2 "FV") 24.0 2)
  (sxpr:label (- a 3.6) (- y 28.5) 2.4 (nth 3 vals) 24.0 2)
  (sx:line a (- y 32.0) a (- y 38.0) sx:L)
  (foreach k '(3.0 2.0 1.0)
    (sx:line (- a k) (+ y -41.0 k) (+ a k) (+ y -41.0 k) sx:L)))

;;; Выводы ИБП используют те же клеммы, проводник PE и УГО, что и отходящие линии.
(defun sxpr:terminal (x name / blk ob sx:xtb sx:ugoDv)
  (setq blk (sx:blk sx:bXT "SX_XT") sx:xtb sx:vXTbot sx:ugoDv 0.0
        ob (sx:insv blk x sx:vXTtop 1.0 0.0 (list name) sx:BL))
  (sx:xt-vis ob nil)
  (sx:xt-label ob x)
  (if (not (sx:blk-pe-p blk)) (sx:insv "SX_XTPE" x sx:vXTPE 1.0 0.0 nil sx:BL))
  (sx:line (+ x 0.7) (- sx:vXTPE 0.7) (+ x 2.5) (- sx:vXTPE 2.5) sx:PE)
  (sx:line (+ x 2.5) (- sx:vXTPE 2.5) (+ x 2.5) sx:vPE sx:PE)
  (sx:dot (+ x 2.5) sx:vPE sx:PE)
  (sx:draw-outlet nil x))

;;; Байпас с двумя механически связанными контактами. Общий выход идёт на вторую шину.
(defun sxpr:switch (a b name / y mid u)
  (setq y (- sx:vBusL 49.0) mid (/ (+ a b) 2.0))
  (sx:rect (- a 5.0) (- y 4.5) (+ b 3.0) (- y 26.5) sx:B)
  (sxpr:label (- mid 1.0) (+ y 5.5) 2.5 name 18.0 1)
  (sx:line a (- y 2.0) (+ a 2.0) y sx:L)
  (sx:line (+ a 2.0) y (- b 2.0) y sx:L)
  (sx:line (- b 2.0) y b (- y 2.0) sx:L)
  (foreach u (list a b)
    (sx:line u (- y 2.0) u (- y 12.5) sx:L)
    (sx:dot u (- y 8.5) sx:L)
    (sx:line (- u 3.5) (- y 12.5) u (- y 19.0) sx:L)
    (sx:line u (- y 19.0) u sx:vXTtop sx:L)
    (sx:dot u (- y 23.0) sx:L))
  (sx:line (- a 3.5) (- y 12.5) a (- y 12.5) sx:L)
  (sx:line (- a 2.0) (- y 15.3) (- b 2.0) (- y 15.3) sx:L)
  (sx:line (- mid 3.0) (- y 15.3) (- mid 2.0) (- y 16.8) sx:L)
  (sx:line (- mid 2.0) (- y 16.8) (- mid 1.0) (- y 15.3) sx:L)
  (sx:line b (- y 2.0) b sx:vBus2L sx:L))

(defun sxpr:ups (x vals ue / tap by a b q ret top)
  (setq tap (max (- x 4.5) (+ (- ue (* *sx-sheet* *sx-step*)) 8.5))
        by (+ x 17.0) a (+ x 25.0) b (+ x 40.0)
        q (+ x (* 3.0 *sx-step*)) ret (+ x (* 4.0 *sx-step*)) top (- sx:vBusL 23.5))
  (sx:dot tap sx:vBusL sx:L)
  (sx:line tap sx:vBusL tap sx:vBus2L sx:L)
  (sx:line tap sx:vBus2L by sx:vBus2L sx:L)
  (sxpr:breaker x sx:vBus2L sx:vXTtop (sxpr:value vals 0 "QF1") (nth 1 vals))
  (sx:line by sx:vBus2L by sx:vXTtop sx:L)
  (sx:line by sx:vXTtop a sx:vXTtop sx:L)
  (sx:line b sx:vXTtop q sx:vXTtop sx:L)
  (sxpr:breaker q top sx:vXTtop (sxpr:value vals 2 "QF2") (nth 3 vals))
  (sx:line q top ret top sx:L)
  (sx:line ret top ret sx:vXTtop sx:L)
  (sxpr:switch a b (sxpr:value vals 4 "QS"))
  (sx:line b sx:vBus2L (+ b 6.0) sx:vBus2L sx:L)
  (sxpr:rail (+ b 6.0) (- ue 1.0) sx:vBus2L sx:vBus2N
             (sxpr:value vals 5 (sx:ru '(1048 1041 1055))) T)
  (sxpr:terminal x (sxpr:value vals 6 "XT1"))
  (sxpr:terminal ret (sxpr:value vals 7 "XT2")))

(defun sxpr:one (item x panel / code vals)
  (setq code (cadr item) vals (caddr item))
  (cond ((= code "KNX") (sxk:draw x vals))
        ((= code "KV") (sxpr:relay x vals))
        ((= code "SPD") (sxpr:surge x vals))
        ((= code "UPS") (sxpr:ups x vals (* (1+ (sx:sheet (1- (car item)))) *sx-sheet* *sx-step*)))))

(defun sxpr:draw (recs panel / item s)
  (foreach item sxpr:details
    (if (sx:wantS (setq s (sx:sheet (1- (car item)))))
      (sx:ttry (strcat "S|" (itoa s))
        (function (lambda () (sxpr:one item (sxpr:axis item) panel)))
        (strcat "project " (cadr item) " " (itoa (car item)))))))
(defun sx:snapshot (panel recs)
  (list panel (sx:signature (list sx:summary sx:sources sx:feeds sx:cats sx:models))
        (list (sx:page-params) sx:breaks (sx:signature (list sx:nodes sx:nodeLines sxpr:details sxpr:modules)))
        (mapcar 'sx:row-state recs)))
(defun sx:row-delta (old new / reasons k tag)
  (setq k 4)
  (foreach tag (list (sx:ru '(1083 1080 1085 1080 1103)) (sx:ru '(1072 1087 1087 1072 1088 1072 1090)) (sx:ru '(1082 1072 1085 1072 1083 32 1080 1083 1080 32 1082 1083 1077 1084 1084 1072)) (sx:ru '(1091 1079 1077 1083)))
    (if (/= (nth k old) (nth k new)) (setq reasons (cons tag reasons)))
    (setq k (1+ k)))
  (if (or (/= (cadr old) (cadr new)) (/= (nth 2 old) (nth 2 new)))
    (setq reasons (cons (strcat (sx:ru '(1083 1080 1089 1090 32)) (itoa (nth 2 old)) " -> " (itoa (nth 2 new))) reasons)))
  (if (/= (nth 3 old) (nth 3 new))
    (setq reasons (cons (strcat (nth 3 old) " -> " (nth 3 new)) reasons)))
  (sx:join-sep (reverse reasons) ", "))
(defun sx:diff (old new / before after row hit out)
  (if (and old (= (car old) (car new)))
    (progn
      (setq before (nth 3 old) after (nth 3 new))
      (foreach row after
        (setq hit (assoc (car row) before))
        (cond ((null hit) (setq out (cons (list "+" row (sx:ru '(1076 1086 1073 1072 1074 1083 1077 1085 1086))) out)))
              ((not (equal row hit)) (setq out (cons (list "~" row (sx:row-delta hit row)) out)))))
      (foreach row before
        (if (not (assoc (car row) after)) (setq out (cons (list "-" row (sx:ru '(1091 1076 1072 1083 1077 1085 1086))) out))))
      (reverse out))))
(defun sx:change-text (item / row)
  (setq row (cadr item))
  (strcat (car item) (sx:ru '(32 1051 1080 1089 1090 32)) (itoa (nth 2 row)) (sx:ru '(44 32 1084 1077 1089 1090 1086 32)) (itoa (1+ (car row))) "  " (nth 3 row) "  " (caddr item)))
(defun sx:announce (s) (princ (strcat "\n" s)) (sx:log s))
(defun sx:show-diff (old new diff / i row lastpage pages)
  (foreach row (nth 3 new)
    (if (/= lastpage (nth 2 row))
      (setq lastpage (nth 2 row) pages (cons (strcat (itoa lastpage) " -> " (itoa (1+ (car row)))) pages))))
  (sx:announce (strcat (car new) (sx:ru '(46 32 1051 1080 1089 1090 32 45 62 32 1087 1077 1088 1074 1086 1077 32 1084 1077 1089 1090 1086 46 32)) (sx:join-sep (reverse pages) ", ")))
  (if (or (not old) (/= (car old) (car new)))
    (sx:announce (sx:ru '(1057 1085 1080 1084 1082 1072 32 1077 1097 1105 32 1085 1077 1090 46 32 1055 1077 1088 1074 1086 1077 32 1087 1086 1083 1085 1086 1077 32 1087 1086 1089 1090 1088 1086 1077 1085 1080 1077 32 1089 1086 1093 1088 1072 1085 1080 1090 32 1086 1089 1085 1086 1074 1091 32 1076 1083 1103 32 1089 1088 1072 1074 1085 1077 1085 1080 1103 46)))
    (progn
      (if (/= (cadr old) (cadr new)) (sx:announce (sx:ru '(1048 1079 1084 1077 1085 1077 1085 1099 32 1080 1090 1086 1075 1080 44 32 1074 1074 1086 1076 1099 32 1080 1083 1080 32 1089 1087 1088 1072 1074 1086 1095 1085 1080 1082 32 1084 1086 1076 1091 1083 1077 1081 46))))
      (if (not (equal (caddr old) (caddr new))) (sx:announce (sx:ru '(1048 1079 1084 1077 1085 1077 1085 1072 32 1088 1072 1079 1073 1080 1074 1082 1072 32 1080 1083 1080 32 1089 1090 1088 1091 1082 1090 1091 1088 1072 32 1091 1079 1083 1086 1074 46))))
      (sx:announce (strcat (sx:ru '(1048 1079 1084 1077 1085 1077 1085 1086 32 1084 1077 1089 1090 32 8212 32)) (itoa (length diff)) (sx:ru '(46 32 1047 1077 1083 1105 1085 1099 1081 32 43 44 32 1078 1105 1083 1090 1099 1081 32 126 44 32 1082 1088 1072 1089 1085 1099 1081 32 45 46))))
      (setq i 0)
      (foreach item diff
        (if (< i 30) (sx:announce (sx:change-text item)) (sx:log (sx:change-text item)))
        (setq i (1+ i)))
      (if (> i 30) (sx:announce (sx:ru '(1055 1086 1083 1085 1099 1081 32 1089 1087 1080 1089 1086 1082 32 1074 32 83 88 95 108 111 103 46 116 120 116 46)))))))
(defun sx:highlight (pt step changes / item color x y pt1 pt2 pt3 pt4)
  (redraw)
  (foreach item changes
    (setq color (cond ((= (car item) "+") 3) ((= (car item) "-") 1) (T 2))
          x (+ (car pt) (cadr (cadr item))) y (cadr pt)
          pt1 (trans (list (- x (* 0.46 step)) (- y 1.0) (caddr pt)) 0 1)
          pt2 (trans (list (+ x (* 0.46 step)) (- y 1.0) (caddr pt)) 0 1)
          pt3 (trans (list (+ x (* 0.46 step)) (+ y 221.0) (caddr pt)) 0 1)
          pt4 (trans (list (- x (* 0.46 step)) (+ y 221.0) (caddr pt)) 0 1))
    (grdraw pt1 pt2 color) (grdraw pt2 pt3 color) (grdraw pt3 pt4 color) (grdraw pt4 pt1 color)))
(defun c:SXCHANGES ( / changes)
  (if (and (setq changes (vlax-ldata-get "SX_Schema" "changes")) (caddr changes))
    (progn
      (foreach item (caddr changes) (princ (strcat "\n" (sx:change-text item))))
      (apply 'sx:highlight changes))
    (princ (strcat "\n" (sx:ru '(1053 1077 1090 32 1086 1090 1084 1077 1095 1077 1085 1085 1099 1093 32 1080 1079 1084 1077 1085 1077 1085 1080 1081 46 32 1044 1083 1103 32 1089 1088 1072 1074 1085 1077 1085 1080 1103 32 1089 32 69 120 99 101 108 32 1074 1099 1087 1086 1083 1085 1080 1090 1077 32 83 88 80 82 69 86 73 69 87 46)))))
  (princ))
(defun c:SXPREVIEW () (sx:main 'preview) (princ))
(defun sx:accept-update ( / answer)
  (initget "Yes No")
  (setq answer (getkword (strcat "\n" (sx:ru '(1055 1088 1080 1084 1077 1085 1080 1090 1100 32 1080 1079 1084 1077 1085 1077 1085 1080 1103 63 32)) "[Yes/No] <Yes>: ")))
  (/= answer "No"))
;;; Пакет читает сохранённую книгу в собственном Excel. При замечаниях не меняет DWG.
(defun sx:batch-update ( / result sx:batch oldcmd oldscale prior-tab)
  (setq prior-tab (getvar "CTAB"))
  (setq oldcmd (getvar "CMDECHO") oldscale (getvar "CANNOSCALE") sx:batch T sx:batch-message nil result (vl-catch-all-apply 'sx:main (list T)))
  (if (vl-catch-all-error-p result)
    (progn
      (vl-catch-all-apply 'sx:xl-release nil)
      (vl-catch-all-apply 'sx:lib-close nil)
      (if oldcmd (setvar "CMDECHO" oldcmd))
      (if (and oldscale (/= oldscale (getvar "CANNOSCALE"))) (sx:anno-back oldscale))
      (if (not sx:batch-message) (setq sx:batch-message (strcat sx:stage ": " (vl-catch-all-error-message result))))
      (setq result nil)))
  (sx:restore-layout prior-tab)
  (if (null sx:batch-message)
    (setq sx:batch-message (cond (sx:errs (car sx:errs)) (result "OK") (T (strcat "Stopped: " sx:stage)))))
  (if (and result (not sx:errs)) T nil))


;;; ---------------------------------------------------------------- команда
(if (null sx:do-clear) (setq sx:do-clear T))

(defun c:SXDRAW () (sx:main nil))
(defun c:SXUPDATE () (sx:main T) (princ))
(defun c:SXUPDSEL () (sx:main 'sel))
(defun c:SXUPDSHEET () (sx:main 'sheet))

;;; параметры построения, запомненные в самом чертеже (для SXUPDATE)
(defun sx:save-params (panel)
  (vlax-ldata-put "SX_Schema" "xls" sx:path)
  (vlax-ldata-put "SX_Schema" "panel" panel)
  (vlax-ldata-put "SX_Schema" "sheet" sx:saved-sheet)
  (vlax-ldata-put "SX_Schema" "pt" sx:inspt)
  (vlax-ldata-put "SX_Schema" "pages" (sx:page-params))
  (vlax-ldata-put "SX_Schema" "breaks" sx:breaks)
  (if sx:lib (vlax-ldata-put "SX_Schema" "lib" sx:lib)))

;;; SXUPDATE: взять всё из чертежа без окна; T = готово к построению
(defun sx:load-params ( / xls pan sht p)
  (setq xls (vlax-ldata-get "SX_Schema" "xls")
        pan (vlax-ldata-get "SX_Schema" "panel")
        sht (vlax-ldata-get "SX_Schema" "sheet"))
  (if (vlax-ldata-get "SX_Schema" "lib") (setq sx:lib (vlax-ldata-get "SX_Schema" "lib")))
  (cond
    ((or (null xls) (null pan) (null sx:inspt))
     (princ "\nSXUPDATE: no saved settings in this drawing - run SXDRAW once.") nil)
    ((not (findfile xls))
     (princ (strcat "\nSXUPDATE: file not found: " xls)) nil)
    ((not (sx:open-wb xls))
     (princ (strcat "\nSXUPDATE: cannot open " xls)) nil)
    ((and sht (not (assoc sht sx:sheets)))
     (princ (strcat "\nSXUPDATE: sheet not found: " sht)) nil)
    (T
     (if (and sht (setq p (assoc sht sx:sheets)))
       (progn (setq sx:si (vl-position p sx:sheets)) (sx:load-panels)))
     (if (member pan sx:panels)
       (progn (setq sx:pi (vl-position pan sx:panels))
              (princ (strcat "\nSXUPDATE: " xls " / " pan)) T)
       (progn (princ (strcat "\nSXUPDATE: panel not found in table: " pan)) nil)))))

;;; v3.28: ваши блоки (QF1, XT, «Привод»…) аннотативные — при масштабе аннотаций не 1:1 (напр. 1:1,5) AutoCAD
;;; вставляет их крупнее: текст больше, автомат длиннее (УЗО уходит в модуль). На время построения — 1:1.
(defun sx:anno-1to1 ( / old)
  (setq old (getvar "CANNOSCALE"))
  (if (and old (/= old "1:1") (not (vl-catch-all-error-p (vl-catch-all-apply 'setvar (list "CANNOSCALE" "1:1")))))
    (progn (sx:log (strcat "CANNOSCALE " old " -> 1:1")) old)))
(defun sx:anno-back (old)
  (if old (vl-catch-all-apply 'setvar (list "CANNOSCALE" old))))

;;; entmake and ModelSpace.InsertBlock must share the same owner.
(defun sx:restore-layout (tab)
  (if (and tab (/= tab (getvar "CTAB"))) (setvar "CTAB" tab)))
(defun sx:main (upd / sxwd:groups sx:ld-104 sx:ld-sources sx:coils sx:mk-order sx:kept-cols sx:ld-ps sx:ld-heads sx:ld-pages sx:ld-da sx:ref-profile sx:keep-keys sx:return-tab *error* sx:clear-panel sx:node-errors sx:node-groups sx:depth xnodes xaux sx:aux oldstate state changes
                  xproject xknx sxk:item sxpr:details sxpr:modules
                  sx:saved-sheet undo-open preview sx:breaks sx:auto data recs panel pos i row draw oldcmd maxi sym probs xrow ridx pick dkeys ndel oldanno sx:retained)
  (defun *error* (msg)
    (if (and sx:doc undo-open) (vl-catch-all-apply 'vla-endundomark (list sx:doc)))
    (if oldcmd (setvar "CMDECHO" oldcmd))
    (sx:anno-back oldanno)
    (sx:restore-layout sx:return-tab)
    (vl-catch-all-apply 'sx:xl-release nil)
    (vl-catch-all-apply 'sx:lib-close nil)
    (if (not (member msg '("Function cancelled" "quit / exit abort")))
      (progn
        (sx:log (strcat "FATAL at [" sx:stage "]: " msg))
        (princ (strcat "\nSXDRAW error at [" sx:stage "]: " msg))
        (vl-catch-all-apply 'sx:logdump nil)))
    (princ))
  (setq sx:logl nil sx:errs nil sx:heat-mods nil
        sx:bbcache nil sx:cccache nil sx:blkcache nil sx:qfvis nil sx:bbctx "" sx:pecache nil sx:nopos nil
        sx:part (member upd '(sel sheet)) sx:onlyP nil sx:onlyG nil sx:onlyM nil sx:onlyS nil)
  (sx:stg "init")
  (sx:log (strcat "SX_Schema " sx:ver))
  (sx:log (strcat "LISPSYS=" (sx:str (getvar "LISPSYS")) " ACADVER=" (getvar "ACADVER")
                  " DWG=" (getvar "DWGPREFIX") (getvar "DWGNAME")))
  (setq sx:doc (vla-get-activedocument (vlax-get-acad-object))
        sx:ms (vla-get-modelspace sx:doc)
        oldcmd (getvar "CMDECHO"))
  (setvar "CMDECHO" 0)
  (setq sx:inspt (vlax-ldata-get "SX_Schema" "pt") preview (= upd 'preview))
  (sx:page-load upd)
  (if upd (setq sx:do-clear T))
  (if (null sx:lib) (setq sx:lib (getenv "SX_LibDwg")))
  (sx:lib-fix)   ; нет файла -> SX_База_блоков.dwg (видно в окне)
  ;; SXUPDSEL: сначала выбор, Excel открывается только если есть что обновлять
  (if sx:part
    (progn
      (sx:stg "pick")
      (setq pick (sx:pick-keys))
      (cond
        ((null pick) (setvar "CMDECHO" oldcmd) (exit))
        ((null (cadr pick))
         (princ (strcat "\n" (sx:ru '(1057 1088 1077 1076 1080 32 1074 1099 1073 1088 1072 1085 1085 1099 1093 32 1085 1077 1090 32 1087 1086 1084 1077 1095 1077 1085 1085 1099 1093 32 1086 1073 1098 1077 1082 1090 1086 1074 46 32 1054 1076 1080 1085 32 1088 1072 1079 32 1074 1099 1087 1086 1083 1085 1080 1090 1077 32 83 88 85 80 68 65 84 69 32 40 118 51 46 49 53 32 1080 32 1085 1086 1074 1077 1077 41 32 8212 32 1087 1086 1089 1083 1077 32 1101 1090 1086 1075 1086 32 1084 1086 1078 1085 1086 32 1086 1073 1085 1086 1074 1083 1103 1090 1100 32 1095 1072 1089 1090 1103 1084 1080 46))))
         (setvar "CMDECHO" oldcmd) (exit))
        ((> (length (car pick)) 1)
         (princ (strcat "\n" (sx:ru '(1042 1099 1073 1088 1072 1085 1099 32 1086 1073 1098 1077 1082 1090 1099 32 1088 1072 1079 1085 1099 1093 32 1097 1080 1090 1086 1074 32 8212 32 1074 1099 1073 1077 1088 1080 1090 1077 32 1086 1076 1080 1085 32 1097 1080 1090 46))))
         (setvar "CMDECHO" oldcmd) (exit)))
      (if (= upd 'sheet) (setq pick (list (car pick) (sx:keys->sheets (cadr pick)) (caddr pick))))
      (sx:log (strcat "pick: panel=" (car (car pick)) " keys=" (sx:str (cadr pick)) " untagged=" (itoa (caddr pick))))))
  (if upd
    (progn
      (sx:stg "update params")
      (if (not (sx:load-params))
        (progn
          (if sx:batch (setq sx:batch-message (if sx:open-err sx:open-err (sx:ru '(1055 1088 1086 1074 1077 1088 1100 1090 1077 32 1087 1088 1080 1074 1103 1079 1082 1091 32 68 87 71 44 32 1082 1085 1080 1075 1091 44 32 1083 1080 1089 1090 32 1080 32 1097 1080 1090 46 32 1042 1099 1087 1086 1083 1085 1080 1090 1077 32 83 88 68 82 65 87 46)))))
          (sx:xl-release) (setvar "CMDECHO" oldcmd) (exit))))
    (progn
      (sx:stg "open last xlsx")
      (if (and (getenv "SX_LastXls") (findfile (getenv "SX_LastXls")))
        (sx:open-wb (getenv "SX_LastXls")))
      (sx:stg "dialog")
      (if (not (sx:dialog)) (progn (sx:xl-release) (setvar "CMDECHO" oldcmd) (exit)))))
  (sx:log (strcat "path=" (sx:str sx:path) " sheet#=" (sx:str sx:si) " panels=" (sx:str sx:panels)
                  " pi=" (sx:str sx:pi) " pt=" (sx:str sx:inspt) " lib=" (sx:str sx:lib)
                  " nsheet=" (sx:str *sx-sheet*) " step=" (sx:str *sx-step*)))
  (sx:stg "after dialog")
  ;; SXUPDSEL: щит — из меток выбранных объектов
  (if sx:part
    (if (member (car (car pick)) sx:panels)
      (setq sx:pi (vl-position (car (car pick)) sx:panels))
      (progn (princ (strcat "\n" (sx:ru '(1065 1080 1090 32 1080 1079 32 1084 1077 1090 1086 1082 32 1085 1077 32 1085 1072 1081 1076 1077 1085 32 1074 32 1090 1072 1073 1083 1080 1094 1077 58 32)) (car (car pick))))
             (sx:xl-release) (setvar "CMDECHO" oldcmd) (exit))))
  (setq panel (nth sx:pi sx:panels) sx:tagpanel (if panel panel "") sx:clear-panel (if upd panel))
  (setq sx:saved-sheet (car (nth sx:si sx:sheets)))
  ;; система координат: вдоль X, вверх Y
  (setq sx:P0 sx:inspt sx:R '(1.0 0.0) sx:D '(0.0 1.0) sx:ang 0.0)
  (sx:stg "read excel")
  (setq data (sx:read-data))
  (setq xproject (sxpr:read panel data) xknx (sxk:parse (sx:panel-rows panel "SX_KNX")))
  (setq sx:wbsaved (sx:wb-saved) xnodes (sx:panel-rows panel (sx:ru '(1059 1079 1083 1099 95 1089 1093 1077 1084 1099)))
        xaux (sx:panel-rows panel (sx:ru '(1044 1086 1087 95 1082 1086 1085 1090 1072 1082 1090 1099))))
  (setq sx:summary (sx:read-summary panel))
  (setq sx:sources (vl-catch-all-apply 'sx:read-sources (list panel)))
  (if (vl-catch-all-error-p sx:sources) (setq sx:sources nil sx:cats nil))
  (sx:log (strcat "sources=" (sx:str sx:sources) " cats=" (sx:str sx:cats)))
  (setq sx:feeds (vl-catch-all-apply 'sx:read-feeds (list panel)))
  (if (vl-catch-all-error-p sx:feeds) (setq sx:feeds nil))
  (sx:log (strcat "feeds=" (sx:str sx:feeds)))
  (sx:log (strcat "summary=" (sx:str sx:summary)))
  (setq sx:models (vl-catch-all-apply 'sx:read-models nil))
  (if (vl-catch-all-error-p sx:models) (setq sx:models nil))
  (sx:log (strcat "models=" (sx:str sx:models)))
  (sx:xl-release)
  (sx:log (strcat "rows read=" (itoa (length data))))
  ;; записи: (i u row), i = № места - 1
  (sx:stg "filter rows")
  (setq recs '() ridx 0)
  (foreach row data
    (setq xrow (+ sx:rowBase ridx) ridx (1+ ridx))
    (setq pos (nth (1- sx:cPos) row))
    (if (and (= (sx:s (nth (1- sx:cPanel) row)) panel) (numberp pos))
      (progn
        (setq i (1- (fix pos)))
        (setq recs (cons (list i (+ (* i *sx-step*) (/ *sx-step* 2.0)) row xrow) recs)))
      ;; строка щита с данными, но без номера места: не попадёт на чертёж
      (if (and (= (sx:s (nth (1- sx:cPanel) row)) panel) (not (numberp pos))
               (or (/= (sx:s (nth (1- sx:cLine) row)) "") (/= (sx:s (nth 4 row)) "")))
        (setq sx:nopos (append sx:nopos (list xrow))))))
  (setq recs (vl-sort recs '(lambda (a b) (< (car a) (car b)))))
  ;; v3.25: узлы каскада из программы «Объект» (<книга>.nodes.txt): линии узла — на его шину
  (if xnodes (sx:parse-nodes xnodes) (sx:nodes-read panel))
  (sx:aux-bind xaux recs)
  (sxpr:bind xproject recs)
  (setq sxpr:details (append sxpr:details xknx))
  (foreach sxk:item xknx (sx:announce (strcat "SX_KNX " (cadar (caddr sxk:item)) " / B " (itoa (car sxk:item)) "-" (itoa (+ (car sxk:item) (sxpr:size sxk:item) -1)))))
  (sxpr:check-slots recs)
  (setq recs (sx:node-bind recs)
        sx:breaks (if sx:auto (sx:page-plan recs))
        recs (mapcar 'sx:layout-row recs)
        oldstate (vlax-ldata-get "SX_Schema" "snapshot331")
        state (sx:snapshot panel recs)
        changes (sx:diff oldstate state))
  (if (and sx:part (or (and oldstate (not (equal (caddr oldstate) (caddr state))))
                       (and (null oldstate) (or sx:breaks sx:nodes sxpr:details sxpr:modules))))
    (sx:node-problem (sx:ru '(1056 1072 1079 1073 1080 1074 1082 1072 32 1080 1083 1080 32 1091 1079 1083 1099 32 1080 1079 1084 1077 1085 1080 1083 1080 1089 1100 46 32 1058 1088 1077 1073 1091 1077 1090 1089 1103 32 1087 1086 1083 1085 1086 1077 32 1086 1073 1085 1086 1074 1083 1077 1085 1080 1077 32 83 88 85 80 68 65 84 69 46))))
  (if (> sx:depth 2)
    (sx:announce (sx:ru '(1055 1083 1086 1090 1085 1099 1081 32 1082 1072 1089 1082 1072 1076 46 32 1055 1088 1086 1074 1077 1088 1100 1090 1077 32 1087 1086 1076 1087 1080 1089 1080 32 1074 1083 1086 1078 1077 1085 1085 1099 1093 32 1091 1079 1083 1086 1074 32 1087 1077 1088 1077 1076 32 1087 1077 1095 1072 1090 1100 1102 46))))
  (setq draw (vl-remove-if-not '(lambda (d) (sx:is1 d sx:cDraw)) recs))
  (setq sxwd:groups (sxwd:index draw))
  (sxpr:check draw)
  (sx:node-check-order draw)
  (sx:coil-check draw)
  (sx:coil-index draw recs)
  (sx:page-map recs)
  (sx:ref-check recs)
  (sx:heat-index draw)
  (sxpr:warn-cables draw)
  (sx:log (strcat "recs=" (itoa (length recs)) " draw=" (itoa (length draw))))
  (if sx:part
    (progn
      (setq dkeys (sx:sel-units (cadr pick) draw))
      (sx:log (strcat "part: sheets=" (sx:str sx:onlyS) " places=" (sx:str sx:onlyP) " qf=" (sx:str sx:onlyG) " modules=" (sx:str sx:onlyM)))))
  (if recs (sx:log (strcat "first " (sx:rowinfo (car recs)))))
  ;; проверка перед рисованием: все проблемы разом, до очистки и построения
  (sx:stg "validate")
  (sx:roles)
  (setq probs (if sx:part
                  (if (vl-some '(lambda (d) (sx:wantP (sx:i d))) draw)
                    (sx:validate panel (vl-remove-if-not '(lambda (d) (sx:wantP (sx:i d))) recs)
                                       (vl-remove-if-not '(lambda (d) (sx:wantP (sx:i d))) draw)))
                  (sx:validate panel recs draw)))
  (if (or preview (= upd T))
    (progn
      (sx:show-diff oldstate state changes)
      (if (and changes (not sx:batch)) (sx:highlight sx:P0 *sx-step* changes))))
  (if (and upd (not sx:part) (not draw) (not sxpr:details)) (sx:node-problem (sx:ru '(1053 1077 1090 32 1089 1090 1088 1086 1082 32 1076 1083 1103 32 1086 1073 1085 1086 1074 1083 1077 1085 1080 1103 46 32 1055 1088 1086 1074 1077 1088 1100 1090 1077 32 1089 1090 1086 1083 1073 1094 1099 32 65 44 32 66 32 1080 32 66 68 46))))
  (setq probs (append sx:node-errors probs))
  (if probs (sx:report probs) (sx:log "check: OK"))
  (if (or preview sx:node-errors (and sx:batch probs)
          (and (not sx:batch) (cond (probs (not (sx:ask-go))) ((= upd T) (not (sx:accept-update))))))
    (progn
      (if sx:batch (setq sx:batch-message (car probs)))
      (if (not preview)
        (progn
          (redraw)
          (sx:announce (sx:ru '(1054 1073 1085 1086 1074 1083 1077 1085 1080 1077 32 1086 1090 1084 1077 1085 1077 1085 1086 46 32 1063 1077 1088 1090 1105 1078 32 1085 1077 32 1080 1079 1084 1077 1085 1105 1085 46)))))
      (sx:lib-close)
      (setvar "CMDECHO" oldcmd)
      (sx:logdump)
      nil)
    (progn
  ;; рисуем
  (if (/= (vla-get-name sx:doc) (getvar "DWGNAME"))
    (progn (sx:log "Drawing switched before generation; no objects changed.") (setvar "CMDECHO" oldcmd) (exit)))
  (if (not sx:batch) (redraw))
  (if (= 0 (getvar "TILEMODE"))
    (progn (setq sx:return-tab (getvar "CTAB")) (setvar "TILEMODE" 1)))
  (vla-startundomark sx:doc)
  (setq undo-open T)
  (if (not sx:batch)
    (progn (if panel (setenv "SX_LastPanel" panel)) (setenv "SX_LastXls" sx:path)))
  (setq sx:style (sx:ensure-style))
  (sx:log (strcat "style=" sx:style))
  (setq oldanno (sx:anno-1to1))
  ;; Adopt the matching manual sample before clearing generated geometry.
  (sx:mark-legacy-copies)
  (sx:layers) (sx:summary-capture)
  (if (or sx:part sx:do-clear) (sx:adopt-inputs draw))
  (sx:stg "clear")
  (if sx:part
    (setq ndel (sx:del-keys panel dkeys))
    (if sx:do-clear (sx:clear)))
  (sx:del-keys panel '("U"))
  (sx:stg "layers") (sx:layers)
  (sx:stg "roles") (sx:roles)
  (sx:stg "make-blocks") (sx:make-blocks T)
  (sx:lib-fix)
  (if (and (not sx:batch) sx:lib (/= sx:lib "")) (setenv "SX_LibDwg" sx:lib))
  (sx:stg "import-blocks")
  (setq sx:custom nil)
  (foreach d draw
    (setq sym (sx:s (sx:c d sx:cSym)))
    (if (and (/= sym "") (not (assoc sym sx:ugo)) (not (member sym sx:custom)))
      (setq sx:custom (cons sym sx:custom))))
  (if sx:custom (sx:log (strcat "custom UGO blocks: " (sx:str sx:custom))))
  (sx:try (function (lambda ()
    (sx:import-blocks sx:lib
      (append (list sx:bQF sx:bBUS sx:bHEAD sx:bXT sx:bXT2 sx:bOut sx:bT sx:bPS sx:bMK sx:bKUP) (mapcar 'cadr sx:ugo) sx:custom))))
    "import-blocks")
  (sx:lib-close)
  (setq sx:blkcache nil)
  (foreach n (append (list sx:bQF sx:bBUS sx:bHEAD sx:bXT sx:bXT2 sx:bOut sx:bT sx:bPS sx:bMK sx:bKUP) (mapcar 'cadr sx:ugo))
    (sx:log (strcat "block " n (if (tblsearch "BLOCK" n) " OK" " MISSING"))))
  (if (not (tblsearch "BLOCK" sx:bQF))
    (progn (princ (strcat "\n" (sx:ru '(1042 1085 1080 1084 1072 1085 1080 1077 58 32 1085 1077 32 1085 1072 1081 1076 1077 1085 1099 32 1074 1072 1096 1080 32 1073 1083 1086 1082 1080 32 40 81 70 49 44 32 88 84 46 46 46 41 32 8212 32 1085 1072 1088 1080 1089 1086 1074 1072 1085 1099 32 1079 1072 1084 1077 1085 1080 1090 1077 1083 1080 46 32 1055 1088 1086 1074 1077 1088 1100 1090 1077 32 1087 1091 1090 1100 32 1082 32 1073 1080 1073 1083 1080 1086 1090 1077 1082 1077 32 48 50 95 1054 1076 1085 1086 1083 1080 1085 1077 1081 1082 1072 46 100 119 103 44 32 1089 1084 46 32 83 88 95 108 111 103 46 116 120 116))))
           (setq sx:errs (cons "blocks: QF1 missing" sx:errs))))
    (sx:ld-index draw)
  (sx:stg "table")   (sx:try (function (lambda () (sx:draw-table recs))) "table")
  (if (or (not sx:part) sx:onlyS)
    (progn (sx:stg "sheets") (sx:try (function (lambda () (sx:draw-sheets draw panel))) "sheets")))
  ;; Allocate ordinary PS numbers before WD, including on the first update.
  (if sxwd:groups (setq draw (vl-remove-if 'sxwd:member draw)))
  (sx:stg "groups")  (sx:try (function (lambda () (sx:draw-groups draw))) "groups")
  (if sxwd:groups
    (progn
      (sx:stg "WD")
      (sx:try (function (lambda () (sxwd:draw sxwd:groups))) "WD")))
  (sx:stg "modules") (sx:try (function (lambda () (sx:draw-modules draw))) "modules")
  (sx:stg "rows")    (sx:try (function (lambda () (sx:draw-rows draw))) "rows")
  (sx:stg "summary") (sx:try 'sx:draw-summary "summary")
  (sx:stg "sources") (sx:try 'sx:draw-sources "sources")
  (sx:stg "project") (sx:try (function (lambda () (sxpr:draw recs panel))) "project")
  (sx:stg "done")
  (if (not sx:part)
    (progn
      (sx:save-params panel)
      (if (null sx:errs)
        (progn
          (vlax-ldata-put "SX_Schema" "snapshot331" state)
          (vlax-ldata-put "SX_Schema" "changes" (list sx:P0 *sx-step* changes))))))
  (sx:anno-back oldanno)
  (vla-endundomark sx:doc)
  (setq undo-open nil)
  (sx:restore-layout sx:return-tab)
  (if (and (= upd T) (not sx:batch) changes (not sx:errs)) (sx:highlight sx:P0 *sx-step* changes))
  (setvar "CMDECHO" oldcmd)
  ;; v3.26: отметка построения для программы «Объект» (контроль актуальности схемы)
  (if (and (not sx:part) (null sx:errs) panel)
    (sx:try (function (lambda () (sx:stamp panel))) "stamp")
    (sx:log "stamp: skipped (partial update or errors)"))
  (if sx:part
    (princ (strcat "\n" (sx:ru '(1055 1077 1088 1077 1089 1090 1088 1086 1077 1085 1086 32 1074 1099 1073 1086 1088 1086 1095 1085 1086 58 32 1083 1080 1089 1090 1086 1074 32)) (itoa (length sx:onlyS))
                   (sx:ru '(44 32 1084 1077 1089 1090 32)) (itoa (length (vl-remove-if-not '(lambda (d) (sx:wantP (sx:i d))) recs)))
                   (sx:ru '(44 32 1072 1074 1090 1086 1084 1072 1090 1086 1074 32)) (itoa (length sx:onlyG))
                   (sx:ru '(44 32 1084 1086 1076 1091 1083 1077 1081 32)) (itoa (length sx:onlyM))
                   (sx:ru '(32 40 1091 1076 1072 1083 1077 1085 1086 32 1089 1090 1072 1088 1099 1093 32 1086 1073 1098 1077 1082 1090 1086 1074 58 32)) (itoa ndel) ")"))
  (princ (strcat "\n" (sx:ru '(1043 1086 1090 1086 1074 1086 58 32 1089 1093 1077 1084 1072 32 1087 1086 1089 1090 1088 1086 1077 1085 1072 32 1085 1072 32 1089 1083 1086 1103 1093 32 83 88 95 42 46 32 1052 1077 1089 1090 58)) " " (itoa (length recs)))))
  (if sx:errs
    (progn
      (princ (strcat "\nErrors: " (itoa (length sx:errs))))
      (foreach e (reverse sx:errs) (princ (strcat "\n  " e)))))
  (sx:logdump)
  (if sx:batch (not sx:errs) (princ)))))

(princ (strcat "\n[SX_Schema " sx:ver "] SXDRAW / SXUPDATE / SXUPDSEL / SXUPDSHEET / SXPREVIEW / SXCHANGES / SXPAGINATE / SXKNX / SXLEAK / SXCLEAR"))
(princ)
