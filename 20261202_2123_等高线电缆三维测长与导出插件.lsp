;;; ============================================================================
;;; 集中式光伏等高线地形图交流电缆三维测长与清册导出插件
;;; 配套压降计算表: 20261202_2123_逆变器与35kV箱变出线电缆压降计算表.xlsx
;;; 适用电缆型号:
;;;   1) 320kW组串式逆变器出线: ZR-YJLHY23-1.8/3kV
;;;   2) 35kV箱式升压变出线:   ZR-YJLHY23-26/35kV
;;; 兼容平台: AutoCAD 2010~2026 / 天正电气 / 中望CAD / 浩辰CAD (Windows)
;;; 核心命令:
;;;   PVCABLE  - 等高线交点三维测长、图面自动标注及 Excel(CSV) 清册导出
;;;   PV3DLINE - 将二维电缆路由线一键投影生成贴地三维多段线 (3DPOLY)
;;;   PVELEV   - 针对 Z=0 假等高线，提取图面高程文字批量赋予真实标高
;;;   PVHELP   - 查看插件命令与工程预留参数说明
;;; ============================================================================

(vl-load-com)

(setq *pv-temp-objs* nil)
(setq *pv-locked-layers* nil)
(setq *pv-old-cmdecho* nil)

;;; ----------------------------------------------------------------------------
;;; 基础环境清理与图层解锁保护（兼容锁定的测绘地形图层）
;;; ----------------------------------------------------------------------------
(defun pv:unlock-all-layers (doc / lyr)
  (setq *pv-locked-layers* nil)
  (vlax-for lyr (vla-get-Layers doc)
    (if (eq (vla-get-Lock lyr) :vlax-true)
      (progn
        (setq *pv-locked-layers* (cons lyr *pv-locked-layers*))
        (vl-catch-all-apply 'vla-put-Lock (list lyr :vlax-false))
      )
    )
  )
)

(defun pv:cleanup ()
  (if *pv-temp-objs*
    (progn
      (foreach obj *pv-temp-objs*
        (if (and obj (not (vlax-erased-p obj)))
          (vl-catch-all-apply 'vla-Delete (list obj))
        )
      )
      (setq *pv-temp-objs* nil)
    )
  )
  (if *pv-locked-layers*
    (progn
      (foreach lyr *pv-locked-layers*
        (vl-catch-all-apply 'vla-put-Lock (list lyr :vlax-true))
      )
      (setq *pv-locked-layers* nil)
    )
  )
  (if *pv-old-cmdecho*
    (progn
      (setvar "CMDECHO" *pv-old-cmdecho*)
      (setq *pv-old-cmdecho* nil)
    )
  )
)

(defun pv:ensure-layer (doc lyrName colorIdx / lyrs lyrObj)
  (setq lyrs (vla-get-Layers doc))
  (if (vl-catch-all-error-p
        (setq lyrObj (vl-catch-all-apply 'vla-Item (list lyrs lyrName))))
    (progn
      (setq lyrObj (vla-Add lyrs lyrName))
      (vla-put-Color lyrObj colorIdx)
    )
  )
  (vl-catch-all-apply 'vla-put-Lock (list lyrObj :vlax-false))
  (vl-catch-all-apply 'vla-put-Freeze (list lyrObj :vlax-false))
  (vl-catch-all-apply 'vla-put-LayerOn (list lyrObj :vlax-true))
  lyrObj
)

;;; ----------------------------------------------------------------------------
;;; 列表与字符串工具函数（全迭代实现，防止多段线顶点过多导致栈溢出）
;;; ----------------------------------------------------------------------------
(defun pv:zero-z-flatlist (coords / acc x y)
  (setq acc nil)
  (while coords
    (setq x (car coords)
          y (cadr coords)
          coords (cdddr coords))
    (setq acc (cons 0.0 (cons y (cons x acc))))
  )
  (reverse acc)
)

(defun pv:group3-xy0 (coords / acc x y)
  (setq acc nil)
  (while coords
    (setq x (car coords)
          y (cadr coords)
          coords (cdddr coords))
    (setq acc (cons (list x y 0.0) acc))
  )
  (reverse acc)
)

(defun pv:clean-csv-str (s)
  (if (not s)
    ""
    (progn
      ;; 剥离常见 MTEXT 换行与大括号格式头
      (while (vl-string-search "\\P" s)
        (setq s (vl-string-subst "-" "\\P" s))
      )
      (while (vl-string-search "\\p" s)
        (setq s (vl-string-subst "-" "\\p" s))
      )
      (while (vl-string-search "{" s)
        (setq s (vl-string-subst "" "{" s))
      )
      (while (vl-string-search "}" s)
        (setq s (vl-string-subst "" "}" s))
      )
      (while (and (vl-string-search "\\" s) (vl-string-search ";" s))
        (setq s (substr s (+ 2 (vl-string-position (ascii ";") s))))
      )
      (while (vl-string-search "," s)
        (setq s (vl-string-subst ";" "," s))
      )
      (while (vl-string-search "\r" s)
        (setq s (vl-string-subst "" "\r" s))
      )
      (while (vl-string-search "\n" s)
        (setq s (vl-string-subst "-" "\n" s))
      )
      (vl-string-trim " \t" s)
    )
  )
)

(defun pv:ceil-int (val / iv)
  (setq iv (fix val))
  (if (> (- val iv) 1e-6)
    (+ iv 1)
    iv
  )
)

;;; ----------------------------------------------------------------------------
;;; 提取等高线标高（兼容 LWPOLYLINE / POLYLINE / LINE / SPLINE 及南方CASS扩展属性）
;;; ----------------------------------------------------------------------------
(defun pv:get-contour-elev (en / ed typ z vEn vEd xd southList item)
  (setq ed (entget en '("SOUTH"))
        typ (cdr (assoc 0 ed))
        z 0.0)
  (cond
    ((= typ "LWPOLYLINE")
     (if (assoc 38 ed)
       (setq z (float (cdr (assoc 38 ed))))
     )
    )
    ((= typ "POLYLINE")
     (if (assoc 10 ed)
       (setq z (float (caddr (cdr (assoc 10 ed)))))
     )
     (if (< (abs z) 1e-6)
       (progn
         (setq vEn (entnext en))
         (if vEn
           (progn
             (setq vEd (entget vEn))
             (if (and vEd (= (cdr (assoc 0 vEd)) "VERTEX") (assoc 10 vEd))
               (setq z (float (caddr (cdr (assoc 10 vEd)))))
             )
           )
         )
       )
     )
    )
    ((= typ "LINE")
     (setq z (* 0.5 (+ (caddr (cdr (assoc 10 ed))) (caddr (cdr (assoc 11 ed))))))
    )
    ((= typ "SPLINE")
     (cond
       ((assoc 11 ed) (setq z (float (caddr (cdr (assoc 11 ed))))))
       ((assoc 10 ed) (setq z (float (caddr (cdr (assoc 10 ed))))))
     )
    )
    ((or (= typ "ARC") (= typ "CIRCLE"))
     (if (assoc 10 ed)
       (setq z (float (caddr (cdr (assoc 10 ed)))))
     )
    )
  )
  ;; 若常规标高为 0，尝试读取南方 CASS 的 SOUTH XData (1040 实数高程码)
  (if (< (abs z) 1e-6)
    (progn
      (setq xd (assoc -3 ed))
      (if xd
        (progn
          (setq southList (cdr (assoc "SOUTH" (cdr xd))))
          (foreach item southList
            (if (= (car item) 1040)
              (setq z (float (cdr item)))
            )
          )
        )
      )
    )
  )
  z
)

;;; ----------------------------------------------------------------------------
;;; 创建临时 Z=0 平面投影副本并返回二维包围盒 (obj minX minY maxX maxY)
;;; 解决 AutoCAD 不同标高图元 IntersectWith 无法三维相交的核心问题
;;; ----------------------------------------------------------------------------
(defun pv:make-flat-copy (en / vlaObj cp objName coords sp ep cen minVar maxVar minPt maxPt ok)
  (setq vlaObj (vlax-ename->vla-object en))
  (if (vl-catch-all-error-p (setq cp (vl-catch-all-apply 'vla-Copy (list vlaObj))))
    nil
    (progn
      (setq *pv-temp-objs* (cons cp *pv-temp-objs*))
      (vl-catch-all-apply 'vla-put-Visible (list cp :vlax-false))
      (setq objName (vla-get-ObjectName cp)
            ok T)
      (cond
        ((or (= objName "AcDbPolyline") (= objName "AcDb2dPolyline"))
         (vl-catch-all-apply 'vla-put-Elevation (list cp 0.0))
        )
        ((= objName "AcDb3dPolyline")
         (setq coords (vlax-get cp 'Coordinates))
         (vl-catch-all-apply 'vlax-put (list cp 'Coordinates (pv:zero-z-flatlist coords)))
        )
        ((= objName "AcDbLine")
         (setq sp (vlax-get cp 'StartPoint)
               ep (vlax-get cp 'EndPoint))
         (vlax-put cp 'StartPoint (list (car sp) (cadr sp) 0.0))
         (vlax-put cp 'EndPoint (list (car ep) (cadr ep) 0.0))
        )
        ((= objName "AcDbSpline")
         (setq coords (vlax-get cp 'ControlPoints))
         (if coords
           (vl-catch-all-apply 'vlax-put (list cp 'ControlPoints (pv:zero-z-flatlist coords)))
         )
         (if (> (vla-get-NumberOfFitPoints cp) 0)
           (progn
             (setq coords (vlax-get cp 'FitPoints))
             (if coords
               (vl-catch-all-apply 'vlax-put (list cp 'FitPoints (pv:zero-z-flatlist coords)))
             )
           )
         )
        )
        ((or (= objName "AcDbArc") (= objName "AcDbCircle"))
         (setq cen (vlax-get cp 'Center))
         (vlax-put cp 'Center (list (car cen) (cadr cen) 0.0))
        )
        (T (setq ok nil))
      )
      (if (and ok
               (not (vl-catch-all-error-p
                      (vl-catch-all-apply 'vla-GetBoundingBox (list cp 'minVar 'maxVar)))))
        (progn
          (setq minPt (vlax-safearray->list minVar)
                maxPt (vlax-safearray->list maxVar))
          (list cp (car minPt) (cadr minPt) (car maxPt) (cadr maxPt))
        )
        nil
      )
    )
  )
)

;;; ----------------------------------------------------------------------------
;;; 分支定界加速的等高线反距离线性高程插值 (IDW)
;;; 用于精确求取电缆起点、终点及未穿等高线区段拐点的地形标高
;;; ----------------------------------------------------------------------------
(defun pv:point-box-dist (px py minX minY maxX maxY / dx dy)
  (setq dx (max 0.0 (- minX px) (- px maxX))
        dy (max 0.0 (- minY py) (- py maxY)))
  (sqrt (+ (* dx dx) (* dy dy)))
)

(defun pv:interp-elev (pt2d contourList / px py d1 z1 d2 z2 item cObj cElev minX minY maxX maxY bDist nearPt d)
  (setq px (car pt2d)
        py (cadr pt2d)
        d1 1e30 z1 nil
        d2 1e30 z2 nil)
  (foreach item contourList
    (setq cObj  (nth 0 item)
          cElev (nth 1 item)
          minX  (nth 2 item)
          minY  (nth 3 item)
          maxX  (nth 4 item)
          maxY  (nth 5 item)
          bDist (pv:point-box-dist px py minX minY maxX maxY))
    ;; 包围盒剪枝：若包围盒距离已大于第2近有效等高线距离，直接跳过曲线最近点计算
    (if (or (null z2) (< bDist d2))
      (progn
        (setq nearPt (vl-catch-all-apply 'vlax-curve-getClosestPointTo (list cObj (list px py 0.0))))
        (if (not (vl-catch-all-error-p nearPt))
          (progn
            (setq d (distance (list px py 0.0) (list (car nearPt) (cadr nearPt) 0.0)))
            (cond
              ((or (null z1) (< d d1))
               (if (and z1 (> (abs (- cElev z1)) 1e-3))
                 (setq d2 d1 z2 z1)
               )
               (setq d1 d z1 cElev)
              )
              ((and (> (abs (- cElev z1)) 1e-3) (or (null z2) (< d d2)))
               (setq d2 d z2 cElev)
              )
            )
          )
        )
      )
    )
  )
  (cond
    ((null z1) 0.0)
    ((< d1 1e-4) z1)
    ((null z2) z1)
    (T (/ (+ (/ z1 d1) (/ z2 d2)) (+ (/ 1.0 d1) (/ 1.0 d2))))
  )
)

;;; ----------------------------------------------------------------------------
;;; 提取曲线顶点列表 ((dist (x y 0.0)) ...)
;;; ----------------------------------------------------------------------------
(defun pv:get-curve-BreakPts (flatObj / objName startP endP totLen idx maxIdx step p dist pt acc)
  (setq objName (vla-get-ObjectName flatObj)
        startP  (vlax-curve-getStartParam flatObj)
        endP    (vlax-curve-getEndParam flatObj)
        totLen  (vlax-curve-getDistAtParam flatObj endP)
        acc     nil)
  (if (= objName "AcDbSpline")
    (progn
      (setq step (/ (- endP startP) 30.0)
            p startP)
      (repeat 31
        (if (> p endP) (setq p endP))
        (setq pt   (vlax-curve-getPointAtParam flatObj p)
              dist (vlax-curve-getDistAtParam flatObj p)
              acc  (cons (list dist (list (car pt) (cadr pt) 0.0)) acc)
              p    (+ p step))
      )
    )
    (progn
      (setq idx (fix startP)
            maxIdx (fix (+ endP 0.0001)))
      (while (<= idx maxIdx)
        (setq pt   (vlax-curve-getPointAtParam flatObj (float idx))
              dist (vlax-curve-getDistAtParam flatObj (float idx)))
        (if (and pt dist)
          (setq acc (cons (list dist (list (car pt) (cadr pt) 0.0)) acc))
        )
        (setq idx (+ idx 1))
      )
      ;; 确保终点精确纳入
      (setq pt (vlax-curve-getEndPoint flatObj))
      (setq acc (cons (list totLen (list (car pt) (cadr pt) 0.0)) acc))
    )
  )
  (reverse acc)
)

;;; ----------------------------------------------------------------------------
;;; 排序并去重沿线高程采样点 ((s z (x y 0)) ...)
;;; ----------------------------------------------------------------------------
(defun pv:sort-dedup-profile (profList tol / sorted res prev)
  (setq sorted (vl-sort profList '(lambda (a b) (< (car a) (car b))))
        res nil
        prev nil)
  (foreach item sorted
    (if (or (null prev) (> (- (car item) (car prev)) tol))
      (progn
        (setq res (cons item res)
              prev item)
      )
    )
  )
  (reverse res)
)

;;; ----------------------------------------------------------------------------
;;; 在给定有序高程剖面 prof 中按曲线距离 s 线性内插标高（用于生成贴地3DPOLY拐点）
;;; ----------------------------------------------------------------------------
(defun pv:profile-z-at-s (s prof / prev cur zOut done ratio)
  (setq prev (car prof)
        zOut (cadr prev)
        done nil)
  (foreach cur (cdr prof)
    (if (not done)
      (if (<= s (+ (car cur) 1e-6))
        (progn
          (if (< (- (car cur) (car prev)) 1e-6)
            (setq zOut (cadr cur))
            (progn
              (setq ratio (/ (- s (car prev)) (- (car cur) (car prev))))
              (setq zOut (+ (cadr prev) (* ratio (- (cadr cur) (cadr prev)))))
            )
          )
          (setq done T)
        )
        (setq prev cur
              zOut (cadr cur))
      )
    )
  )
  zOut
)

;;; ----------------------------------------------------------------------------
;;; 核心计算：单根电缆与等高线群求交 + 三维斜长积分 + 三维顶点生成
;;; 返回: (list L2d_m zStart zEnd netDH sumAbsDH crossCnt L3d_m pts3d midPt)
;;; ----------------------------------------------------------------------------
(defun pv:calc-cable-contour (en contourList mScale / flatPack flatObj kMinX kMinY kMaxX kMaxY
                              endP totLen L2d_m crossPts crossCnt item cObj cElev cMinX cMinY cMaxX cMaxY
                              rawInts pList pt onPt d startPt endPt zStart zEnd prof vtxList v
                              prev cur ds_m dz seg3d L3d_m sumAbsDH merged3d vDist vPt vZ pts3d midPt)
  (setq flatPack (pv:make-flat-copy en))
  (if (null flatPack)
    nil
    (progn
      (setq flatObj (nth 0 flatPack)
            kMinX   (nth 1 flatPack)
            kMinY   (nth 2 flatPack)
            kMaxX   (nth 3 flatPack)
            kMaxY   (nth 4 flatPack)
            endP    (vlax-curve-getEndParam flatObj)
            totLen  (vlax-curve-getDistAtParam flatObj endP)
            L2d_m   (* totLen mScale)
            crossPts nil
            crossCnt 0)

      ;; 1. 包围盒快速预筛 + 平面求交
      (foreach item contourList
        (setq cObj  (nth 0 item)
              cElev (nth 1 item)
              cMinX (nth 2 item)
              cMinY (nth 3 item)
              cMaxX (nth 4 item)
              cMaxY (nth 5 item))
        (if (and (<= cMinX kMaxX) (>= cMaxX kMinX)
                 (<= cMinY kMaxY) (>= cMaxY kMinY))
          (progn
            (setq rawInts (vl-catch-all-apply 'vlax-invoke (list flatObj 'IntersectWith cObj acExtendNone)))
            (if (and rawInts (not (vl-catch-all-error-p rawInts)))
              (progn
                (setq pList (pv:group3-xy0 rawInts))
                (foreach pt pList
                  (setq onPt (vlax-curve-getClosestPointTo flatObj pt)
                        d    (vlax-curve-getDistAtPoint flatObj onPt))
                  (if d
                    (setq crossPts (cons (list d cElev onPt) crossPts)
                          crossCnt (+ crossCnt 1))
                  )
                )
              )
            )
          )
        )
      )

      ;; 2. 起点、终点地形标高插值（若整根电缆未穿过等高线，也将中间拐点纳入插值）
      (setq startPt (vlax-curve-getStartPoint flatObj)
            endPt   (vlax-curve-getEndPoint flatObj)
            startPt (list (car startPt) (cadr startPt) 0.0)
            endPt   (list (car endPt) (cadr endPt) 0.0)
            zStart  (pv:interp-elev startPt contourList)
            zEnd    (pv:interp-elev endPt contourList)
            vtxList (pv:get-curve-BreakPts flatObj))

      (if (= crossCnt 0)
        (progn
          ;; 未跨越等高线时，对每个拐点做精细地形插值，捕捉等高线带内微坡度
          (setq prof nil)
          (foreach v vtxList
            (setq prof (cons (list (car v) (pv:interp-elev (cadr v) contourList) (cadr v)) prof))
          )
          (setq prof (pv:sort-dedup-profile prof (* 0.02 (/ 1.0 mScale))))
        )
        (progn
          (setq prof (cons (list 0.0 zStart startPt)
                           (cons (list totLen zEnd endPt) crossPts)))
          (setq prof (pv:sort-dedup-profile prof (* 0.02 (/ 1.0 mScale))))
          ;; 修正起终点若恰好落在等高线上时的精确标高
          (setq zStart (cadr (car prof))
                zEnd   (cadr (last prof)))
        )
      )

      ;; 3. 逐段积分三维贴地斜长与累计绝对高差
      (setq L3d_m    0.0
            sumAbsDH 0.0
            prev     (car prof))
      (foreach cur (cdr prof)
        (setq ds_m  (* (- (car cur) (car prev)) mScale)
              dz    (- (cadr cur) (cadr prev))
              seg3d (sqrt (+ (* ds_m ds_m) (* dz dz)))
              L3d_m (+ L3d_m seg3d)
              sumAbsDH (+ sumAbsDH (abs dz))
              prev  cur)
      )

      ;; 4. 合并原多段线拐点与等高线交点，构建完整三维坐标序列（供 PV3DLINE 生成贴地三维线）
      (setq merged3d prof)
      (foreach v vtxList
        (setq vDist (car v)
              vPt   (cadr v)
              vZ    (pv:profile-z-at-s vDist prof))
        (setq merged3d (cons (list vDist vZ vPt) merged3d))
      )
      (setq merged3d (pv:sort-dedup-profile merged3d (* 0.005 (/ 1.0 mScale))))
      (setq pts3d
            (mapcar '(lambda ( node / p2 )
                       (setq p2 (nth 2 node))
                       (list (car p2) (cadr p2) (nth 1 node))
                     )
                    merged3d))

      (setq midPt (vlax-curve-getPointAtDist flatObj (* 0.5 totLen)))
      (list L2d_m zStart zEnd (abs (- zEnd zStart)) sumAbsDH crossCnt L3d_m pts3d midPt startPt endPt)
    )
  )
)

;;; ----------------------------------------------------------------------------
;;; 搜索电缆端点附近的设备编号文字 (TEXT / MTEXT)
;;; ----------------------------------------------------------------------------
(defun pv:collect-texts ( / ss i en ed pt txt lst)
  (setq ss (ssget "_X" '((0 . "TEXT,MTEXT") (-4 . "<NOT") (8 . "PV_CABLE_TAG") (-4 . "NOT>")))
        lst nil)
  (if ss
    (progn
      (setq i 0)
      (while (< i (sslength ss))
        (setq en  (ssname ss i)
              ed  (entget en)
              pt  (cdr (assoc 10 ed))
              txt (pv:clean-csv-str (cdr (assoc 1 ed))))
        (if (and pt (> (strlen txt) 0))
          (setq lst (cons (list (list (car pt) (cadr pt) 0.0) txt) lst))
        )
        (setq i (+ i 1))
      )
    )
  )
  lst
)

(defun pv:find-nearest-label (pt2d txtList maxRad / bestD bestStr item p2 d)
  (setq bestD maxRad
        bestStr "")
  (foreach item txtList
    (setq p2 (car item)
          d  (distance (list (car pt2d) (cadr pt2d) 0.0) p2))
    (if (< d bestD)
      (setq bestD d
            bestStr (cadr item))
    )
  )
  bestStr
)

;;; ----------------------------------------------------------------------------
;;; 交互式采集等高线选择集（支持框选，或点选1条自动抓取同图层全部等高线）
;;; ----------------------------------------------------------------------------
(defun pv:select-contours ( / kw sampleEnt sampleLyr ss i en elev flatPack cList minZ maxZ zeroCnt)
  (initget "Layer Manual")
  (setq kw (getkword "\n选择等高线方式 [按图层自动全选(Layer)/手动框选(Manual)] <按图层自动全选>: "))
  (if (null kw) (setq kw "Layer"))
  (if (= kw "Layer")
    (progn
      (setq sampleEnt (car (entsel "\n请点选任意一条代表性的【等高线】: ")))
      (if sampleEnt
        (progn
          (setq sampleLyr (cdr (assoc 8 (entget sampleEnt))))
          (princ (strcat "\n>> 正在自动检索图层 [" sampleLyr "] 上的全部等高线..."))
          (setq ss (ssget "_X" (list '(0 . "LWPOLYLINE,POLYLINE,LINE,SPLINE") (cons 8 sampleLyr))))
        )
      )
    )
    (progn
      (princ "\n请框选覆盖电缆区域的【等高线】图元 (支持多段线/样条曲线/直线): ")
      (setq ss (ssget '((0 . "LWPOLYLINE,POLYLINE,LINE,SPLINE"))))
    )
  )
  (if (null ss)
    nil
    (progn
      (setq cList nil
            minZ 1e30
            maxZ -1e30
            zeroCnt 0
            i 0)
      (while (< i (sslength ss))
        (setq en   (ssname ss i)
              elev (pv:get-contour-elev en))
        (if (< (abs elev) 1e-6)
          (setq zeroCnt (+ zeroCnt 1))
          (progn
            (setq flatPack (pv:make-flat-copy en))
            (if flatPack
              (progn
                (setq cList (cons (list (nth 0 flatPack) elev
                                        (nth 1 flatPack) (nth 2 flatPack)
                                        (nth 3 flatPack) (nth 4 flatPack))
                                  cList))
                (if (< elev minZ) (setq minZ elev))
                (if (> elev maxZ) (setq maxZ elev))
              )
            )
          )
        )
        (setq i (+ i 1))
      )
      (list cList zeroCnt (sslength ss) minZ maxZ)
    )
  )
)

;;; ============================================================================
;;; 主命令 1: PVCABLE — 等高线交流电缆三维测长、标注及导出清册
;;; ============================================================================
(defun C:PVCABLE ( / *error* doc mSpace presetKw cableModel prefix hVert lTerm kMargin jointStep jointAllow
                  scaleAns mScale modeKw cPack cList zeroCnt totalSel minZ maxZ slopeDeg cosVal
                  ssCab cabEnts cabItem i en sp ep rawData sortedCab txtList searchRad tagH
                  idx loopId devStart devEnd L2d zS zE netDH sumDH crossCnt L3d midPt
                  slopeRatio extraJoint totalReserve Lcalc Lbuy tagStr tagPt txtObj rows r sumL2d sumL3d sumBuy
                  dwgDir defaultCsv csvPath fp rowStr)

  (defun *error* (msg)
    (pv:cleanup)
    (if (not (wcmatch (strcase msg) "*BREAK,*CANCEL*,*EXIT*"))
      (princ (strcat "\n[PVCABLE 错误] " msg))
    )
    (princ)
  )

  (setq doc (vla-get-ActiveDocument (vlax-get-acad-object))
        mSpace (vla-get-ModelSpace doc)
        *pv-old-cmdecho* (getvar "CMDECHO"))
  (setvar "CMDECHO" 0)
  (vla-StartUndoMark doc)
  (pv:unlock-all-layers doc)

  (princ "\n================================================================")
  (princ "\n  集中式光伏等高线交流电缆三维测长与清册导出工具 [PVCABLE]")
  (princ "\n================================================================")

  ;; 1. 选择电缆回路工程预设
  (initget "1 2 3")
  (setq presetKw (getkword "\n选择电缆类型 [1-320kW逆变器出线(1.8/3kV)/2-35kV箱变出线(26/35kV)/3-自定义预留参数] <1>: "))
  (if (null presetKw) (setq presetKw "1"))

  (cond
    ((= presetKw "1")
     (setq cableModel "ZR-YJLHY23-1.8/3kV"
           prefix     "INV-"
           hVert      4.5     ;; 逆变器立管+电缆沟上下返埋深合计(m)
           lTerm      3.5     ;; 两端终端头制作及检修预留合计(m)
           kMargin    4.5     ;; 2.5%波形弛度 + 2.0%山地微地形系数(%)
           jointStep  0.0
           jointAllow 0.0)
     (princ "\n>> 已加载【320kW逆变器出线 ZR-YJLHY23-1.8/3kV】默认参数: 竖向高差=4.5m, 终端预留=3.5m, 波形与微地形裕度=4.5%")
    )
    ((= presetKw "2")
     (setq cableModel "ZR-YJLHY23-26/35kV"
           prefix     "BX-"
           hVert      6.0     ;; 两端箱变/开关柜电缆井上下返合计(m)
           lTerm      5.0     ;; 35kV两端冷缩终端头及井内盘留(m)
           kMargin    4.5     ;; 2.5%波形弛度 + 2.0%山地微地形系数(%)
           jointStep  300.0   ;; 每超过300m计入1处中间接头井预留
           jointAllow 4.0)
     (princ "\n>> 已加载【35kV箱变出线 ZR-YJLHY23-26/35kV】默认参数: 竖向高差=6.0m, 终端预留=5.0m(+每300m中间头4.0m), 裕度=4.5%")
    )
    (T
     (setq cableModel (getstring T "\n请输入电缆型号名称 <ZR-YJLHY23-1.8/3kV>: "))
     (if (= cableModel "") (setq cableModel "ZR-YJLHY23-1.8/3kV"))
     (setq prefix "AC-")
     (setq hVert (getreal "\n请输入两端竖向立管与沟深高差合计 H_vert (m) <4.5>: "))
     (if (null hVert) (setq hVert 4.5))
     (setq lTerm (getreal "\n请输入两端电缆头制作与检修预留合计 L_term (m) <3.5>: "))
     (if (null lTerm) (setq lTerm 3.5))
     (setq kMargin (getreal "\n请输入波形敷设及微地形综合裕度百分比 (%) <4.5>: "))
     (if (null kMargin) (setq kMargin 4.5))
     (setq jointStep 0.0 jointAllow 0.0)
    )
  )

  ;; 2. 确认图纸单位比例（默认 1 CAD 单位 = 1 米；若为毫米图可输入 0.001）
  (setq scaleAns (getreal "\n请输入图纸平面单位换算为【米】的比例系数 (米制图输1，毫米制图输0.001) <1.0>: "))
  (if (or (null scaleAns) (<= scaleAns 0.0))
    (setq mScale 1.0)
    (setq mScale scaleAns)
  )

  ;; 3. 选择三维测量模式
  (initget "1 2 3")
  (setq modeKw (getkword "\n选择三维测长模式 [1-等高线交点精算(推荐)/2-平均坡度角折算/3-已有三维线直接统计] <1>: "))
  (if (null modeKw) (setq modeKw "1"))

  (if (= modeKw "1")
    (progn
      (setq cPack (pv:select-contours))
      (if (null cPack)
        (progn
          (princ "\n[取消] 未选择任何等高线。")
          (pv:cleanup)
          (vla-EndUndoMark doc)
          (exit)
        )
      )
      (setq cList    (nth 0 cPack)
            zeroCnt  (nth 1 cPack)
            totalSel (nth 2 cPack)
            minZ     (nth 3 cPack)
            maxZ     (nth 4 cPack))
      (if (null cList)
        (progn
          (princ (strcat "\n[警告] 所选 " (itoa totalSel) " 条等高线标高全部为 0（无高程Z值）！"))
          (princ "\n>> 请先运行【PVELEV】命令提取图面高程文字赋标高，或自动切换至【模式2-平均坡度角折算】。")
          (setq slopeDeg (getreal "\n请输入该区域平均自然坡度角 (度，如 18) <15.0>: "))
          (if (null slopeDeg) (setq slopeDeg 15.0))
          (setq modeKw "2")
        )
        (princ (strcat "\n>> 成功加载带高程等高线 " (itoa (length cList)) " 条 (标高范围: "
                       (rtos minZ 2 2) "m ~ " (rtos maxZ 2 2) "m"
                       (if (> zeroCnt 0) (strcat "，已忽略Z=0图元 " (itoa zeroCnt) " 条") "")
                       ")"))
      )
    )
  )

  (if (= modeKw "2")
    (if (null slopeDeg)
      (progn
        (setq slopeDeg (getreal "\n请输入子阵区域平均地形坡度角 (度，0~60) <15.0>: "))
        (if (null slopeDeg) (setq slopeDeg 15.0))
      )
    )
  )

  ;; 4. 选择待统计的电缆路由线
  (princ "\n请框选已绘制的【电缆路由多段线/直线】: ")
  (setq ssCab (ssget '((0 . "LWPOLYLINE,POLYLINE,LINE,SPLINE")
                       (-4 . "<NOT") (8 . "PV_CABLE_3D,PV_CABLE_TAG") (-4 . "NOT>"))))
  (if (null ssCab)
    (progn
      (princ "\n[取消] 未选择任何电缆路由线。")
      (pv:cleanup)
      (vla-EndUndoMark doc)
      (exit)
    )
  )

  ;; 按电缆起点从北到南(Y降序)、从西到东(X升序)排序，使编号与图纸方位一致
  (setq cabEnts nil
        i 0)
  (while (< i (sslength ssCab))
    (setq en (ssname ssCab i)
          sp (vlax-curve-getStartPoint en))
    (if sp
      (setq cabEnts (cons (list en (car sp) (cadr sp)) cabEnts))
    )
    (setq i (+ i 1))
  )
  (setq sortedCab
        (vl-sort cabEnts
                 '(lambda (a b)
                    (if (> (abs (- (nth 2 a) (nth 2 b))) (/ 2.0 mScale))
                      (> (nth 2 a) (nth 2 b))
                      (< (nth 1 a) (nth 1 b))
                    ))))

  ;; 5. 收集图面设备编号文字并准备标注图层
  (setq txtList   (pv:collect-texts)
        searchRad (/ 8.0 mScale)
        tagH      (/ 2.2 mScale))
  (pv:ensure-layer doc "PV_CABLE_TAG" 4)

  (setq rows   nil
        idx    1
        sumL2d 0.0
        sumL3d 0.0
        sumBuy 0)

  (princ (strcat "\n>> 正在计算 " (itoa (length sortedCab)) " 条电缆路由三维斜长..."))

  (foreach cabItem sortedCab
    (setq en (car cabItem))
    (cond
      ;; 模式 1：等高线交点精算
      ((= modeKw "1")
       (setq rawData (pv:calc-cable-contour en cList mScale))
       (if rawData
         (setq L2d      (nth 0 rawData)
               zS       (nth 1 rawData)
               zE       (nth 2 rawData)
               netDH    (nth 3 rawData)
               sumDH    (nth 4 rawData)
               crossCnt (nth 5 rawData)
               L3d      (nth 6 rawData)
               midPt    (nth 8 rawData)
               sp       (nth 9 rawData)
               ep       (nth 10 rawData))
       )
      )
      ;; 模式 2：平均坡度角折算
      ((= modeKw "2")
       (setq rawData (pv:make-flat-copy en))
       (if rawData
         (progn
           (setq cosVal   (cos (* slopeDeg (/ pi 180.0))))
           (if (< cosVal 0.2) (setq cosVal 0.2))
           (setq L2d      (* (vlax-curve-getDistAtParam (car rawData) (vlax-curve-getEndParam (car rawData))) mScale)
                 L3d      (/ L2d cosVal)
                 zS       0.0
                 zE       0.0
                 netDH    (* L2d ( (/ (sin (* slopeDeg (/ pi 180.0))) cosVal) ))
                 sumDH    netDH
                 crossCnt 0
                 midPt    (vlax-curve-getPointAtDist (car rawData) (* 0.5 (/ L2d mScale)))
                 sp       (vlax-curve-getStartPoint (car rawData))
                 ep       (vlax-curve-getEndPoint (car rawData)))
         )
       )
      )
      ;; 模式 3：已有三维多段线直接统计
      (T
       (setq sp       (vlax-curve-getStartPoint en)
             ep       (vlax-curve-getEndPoint en)
             L3d      (* (vlax-curve-getDistAtParam en (vlax-curve-getEndParam en)) mScale)
             rawData  (pv:make-flat-copy en)
             L2d      (if rawData
                        (* (vlax-curve-getDistAtParam (car rawData) (vlax-curve-getEndParam (car rawData))) mScale)
                        L3d)
             zS       (caddr sp)
             zE       (caddr ep)
             netDH    (abs (- zE zS))
             sumDH    netDH
             crossCnt 0
             midPt    (vlax-curve-getPointAtDist en (* 0.5 (/ L3d mScale))))
      )
    )

    (if (and L2d (> L2d 0.01))
      (progn
        (setq loopId (strcat prefix (if (< idx 10) "00" (if (< idx 100) "0" "")) (itoa idx))
              devStart (pv:find-nearest-label sp txtList searchRad)
              devEnd   (pv:find-nearest-label ep txtList searchRad))
        (if (= devStart "") (setq devStart (strcat "起点-" (itoa idx))))
        (if (= devEnd "")   (setq devEnd   (strcat "终点-" (itoa idx))))

        ;; 35kV 超长电缆中间接头附加预留
        (if (and (> jointStep 0.0) (> L3d jointStep))
          (setq extraJoint (* (fix (/ L3d jointStep)) jointAllow))
          (setq extraJoint 0.0)
        )
        (setq totalReserve (+ lTerm extraJoint)
              slopeRatio   (if (> L2d 1e-4) (* (- (/ L3d L2d) 1.0) 100.0) 0.0)
              Lcalc        (* (+ L3d hVert totalReserve) (+ 1.0 (/ kMargin 100.0)))
              Lbuy         (pv:ceil-int Lcalc))

        ;; 在图面 PV_CABLE_TAG 图层生成标注文字
        (if midPt
          (progn
            (setq tagPt  (list (car midPt) (cadr midPt) 0.0)
                  tagStr (strcat loopId " L=" (itoa Lbuy) "m(平" (rtos L2d 2 1) "m)"))
            (setq txtObj (vla-AddText mSpace tagStr (vlax-3d-point tagPt) tagH))
            (vla-put-Layer txtObj "PV_CABLE_TAG")
          )
        )

        (setq rows (cons (list idx loopId devStart devEnd cableModel
                               L2d zS zE netDH sumDH crossCnt L3d slopeRatio
                               hVert totalReserve kMargin Lcalc Lbuy)
                         rows))
        (setq sumL2d (+ sumL2d L2d)
              sumL3d (+ sumL3d L3d)
              sumBuy (+ sumBuy Lbuy)
              idx    (+ idx 1))
      )
    )
  )

  (setq rows (reverse rows))

  ;; 6. 打印汇总摘要并导出 CSV 清册
  (princ "\n----------------------------------------------------------------")
  (princ (strcat "\n  统计完成！共处理电缆回路: " (itoa (length rows)) " 条"))
  (princ (strcat "\n  平面投影总长: " (rtos sumL2d 2 1) " m"))
  (princ (strcat "\n  三维贴地斜长: " (rtos sumL3d 2 1) " m"))
  (princ (strcat "\n  计入立管+预留+裕度后采购总长: " (itoa sumBuy) " m"))
  (princ "\n  (图面标注已写入独立图层 PV_CABLE_TAG，可随时冻结开关)")
  (princ "\n----------------------------------------------------------------")

  (setq dwgDir (getvar "DWGPREFIX")
        defaultCsv (strcat dwgDir "电缆三维测长清册_" prefix "统计.csv")
        csvPath (getfiled "保存电缆三维测长清册 (可直接复制粘贴至配套压降计算Excel表)" defaultCsv "csv" 1))

  (if csvPath
    (progn
      (setq fp (open csvPath "w"))
      (if fp
        (progn
          (write-line "序号,回路编号,起点设备(自动识别),终点设备(自动识别),电缆型号,平面投影长度L2D(m),起点标高(m),终点标高(m),首尾净高差(m),沿线累计起伏高差(m),穿等高线次数,三维贴地斜长L3D(m),地形斜长放大率(%),竖向立管与埋深(m),终端及接头预留(m),波形与微地形裕度(%),计算全长(m),建议采购取整总长(m)" fp)
          (foreach r rows
            (setq rowStr
                  (strcat
                    (itoa (nth 0 r)) ","
                    (nth 1 r) ","
                    (nth 2 r) ","
                    (nth 3 r) ","
                    (nth 4 r) ","
                    (rtos (nth 5 r) 2 2) ","
                    (rtos (nth 6 r) 2 2) ","
                    (rtos (nth 7 r) 2 2) ","
                    (rtos (nth 8 r) 2 2) ","
                    (rtos (nth 9 r) 2 2) ","
                    (itoa (nth 10 r)) ","
                    (rtos (nth 11 r) 2 2) ","
                    (rtos (nth 12 r) 2 2) ","
                    (rtos (nth 13 r) 2 2) ","
                    (rtos (nth 14 r) 2 2) ","
                    (rtos (nth 15 r) 2 2) ","
                    (rtos (nth 16 r) 2 2) ","
                    (itoa (nth 17 r))
                  ))
            (write-line rowStr fp)
          )
          (write-line
            (strcat "合计," (itoa (length rows)) "条回路,-,-," cableModel ","
                    (rtos sumL2d 2 2) ",-,-,-,-,-,"
                    (rtos sumL3d 2 2) ",-,-,-,-,-,"
                    (itoa sumBuy))
            fp)
          (close fp)
          (princ (strcat "\n>> 清册已成功导出至: " csvPath))
          (princ "\n>> 可将【建议采购取整总长(m)】列直接粘贴至配套 Excel 压降计算表完成压降与截面校核！")
        )
        (princ "\n[警告] 无法写入该 CSV 文件，请检查文件是否已在 Excel 中打开占用。")
      )
    )
  )

  (pv:cleanup)
  (vla-EndUndoMark doc)
  (princ)
)

;;; ============================================================================
;;; 辅助命令 2: PV3DLINE — 将二维电缆路由投影生成真实贴地三维多段线 (3DPOLY)
;;; ============================================================================
(defun C:PV3DLINE ( / *error* doc mSpace scaleAns mScale cPack cList ssCab i en res pts3d flatCoords
                   sa var poly3d cnt)
  (defun *error* (msg)
    (pv:cleanup)
    (if (not (wcmatch (strcase msg) "*BREAK,*CANCEL*,*EXIT*"))
      (princ (strcat "\n[PV3DLINE 错误] " msg))
    )
    (princ)
  )

  (setq doc (vla-get-ActiveDocument (vlax-get-acad-object))
        mSpace (vla-get-ModelSpace doc)
        *pv-old-cmdecho* (getvar "CMDECHO"))
  (setvar "CMDECHO" 0)
  (vla-StartUndoMark doc)
  (pv:unlock-all-layers doc)

  (princ "\n=== 二维电缆路由一键贴地生成三维多段线 [PV3DLINE] ===")
  (setq scaleAns (getreal "\n请输入图纸平面单位换算为【米】的比例系数 <1.0>: "))
  (setq mScale (if (or (null scaleAns) (<= scaleAns 0.0)) 1.0 scaleAns))

  (setq cPack (pv:select-contours))
  (if (or (null cPack) (null (car cPack)))
    (progn
      (princ "\n[取消] 未读取到带高程的等高线。")
      (pv:cleanup)
      (vla-EndUndoMark doc)
      (exit)
    )
  )
  (setq cList (car cPack))

  (princ "\n请框选需要生成贴地三维线的【二维电缆路由线】: ")
  (setq ssCab (ssget '((0 . "LWPOLYLINE,POLYLINE,LINE,SPLINE")
                       (-4 . "<NOT") (8 . "PV_CABLE_3D") (-4 . "NOT>"))))
  (if ssCab
    (progn
      (pv:ensure-layer doc "PV_CABLE_3D" 6)
      (setq i 0 cnt 0)
      (while (< i (sslength ssCab))
        (setq en  (ssname ssCab i)
              res (pv:calc-cable-contour en cList mScale))
        (if res
          (progn
            (setq pts3d (nth 7 res)
                  flatCoords (apply 'append pts3d))
            (if (>= (length flatCoords) 6)
              (progn
                (setq sa  (vlax-make-safearray vlax-vbDouble (cons 0 (- (length flatCoords) 1))))
                (vlax-safearray-fill sa flatCoords)
                (setq var (vlax-make-variant sa)
                      poly3d (vla-Add3DPoly mSpace var))
                (vla-put-Layer poly3d "PV_CABLE_3D")
                (setq cnt (+ cnt 1))
              )
            )
          )
        )
        (setq i (+ i 1))
      )
      (princ (strcat "\n>> 已在图层 [PV_CABLE_3D] (洋红色) 生成 " (itoa cnt) " 条真实贴地三维多段线！"))
      (princ "\n>> 提示: 使用 3DORBIT 三维动态观察即可直观查看电缆沿山地起伏爬坡路径。")
    )
  )

  (pv:cleanup)
  (vla-EndUndoMark doc)
  (princ)
)

;;; ============================================================================
;;; 辅助命令 3: PVELEV — 针对 Z=0 假等高线，提取图面高程文字批量赋真实标高
;;; ============================================================================
(defun C:PVELEV ( / *error* doc tol ssTxt ssCon conPacks cp i en flatPack ed txt val pt
                 bestEn bestD cObj nearPt d vlaCon cnt)
  (defun *error* (msg)
    (pv:cleanup)
    (if (not (wcmatch (strcase msg) "*BREAK,*CANCEL*,*EXIT*"))
      (princ (strcat "\n[PVELEV 错误] " msg))
    )
    (princ)
  )

  (setq doc (vla-get-ActiveDocument (vlax-get-acad-object))
        *pv-old-cmdecho* (getvar "CMDECHO"))
  (setvar "CMDECHO" 0)
  (vla-StartUndoMark doc)
  (pv:unlock-all-layers doc)

  (princ "\n=== 假等高线(Z=0)提取高程文字自动赋标高工具 [PVELEV] ===")
  (setq tol (getreal "\n请输入高程文字与所属等高线的最大匹配距离 (CAD单位) <5.0>: "))
  (if (or (null tol) (<= tol 0.0)) (setq tol 5.0))

  (princ "\n第1步: 请框选图面上的【等高线高程数字文字 (TEXT/MTEXT)】: ")
  (setq ssTxt (ssget '((0 . "TEXT,MTEXT"))))
  (princ "\n第2步: 请框选需要赋予标高的【等高线 (LWPOLYLINE/POLYLINE)】: ")
  (setq ssCon (ssget '((0 . "LWPOLYLINE,POLYLINE"))))

  (if (and ssTxt ssCon)
    (progn
      (setq conPacks nil i 0)
      (while (< i (sslength ssCon))
        (setq en (ssname ssCon i)
              flatPack (pv:make-flat-copy en))
        (if flatPack
          (setq conPacks (cons (list en (car flatPack)) conPacks))
        )
        (setq i (+ i 1))
      )

      (setq i 0 cnt 0)
      (while (< i (sslength ssTxt))
        (setq en  (ssname ssTxt i)
              ed  (entget en)
              txt (pv:clean-csv-str (cdr (assoc 1 ed)))
              val (distof txt 2)
              pt  (cdr (assoc 10 ed)))
        (if (and val pt (> (abs val) 1e-4))
          (progn
            (setq bestEn nil
                  bestD  tol)
            (foreach cp conPacks
              (setq cObj   (cadr cp)
                    nearPt (vl-catch-all-apply 'vlax-curve-getClosestPointTo
                                               (list cObj (list (car pt) (cadr pt) 0.0))))
              (if (not (vl-catch-all-error-p nearPt))
                (progn
                  (setq d (distance (list (car pt) (cadr pt) 0.0)
                                    (list (car nearPt) (cadr nearPt) 0.0)))
                  (if (< d bestD)
                    (setq bestD d
                          bestEn (car cp))
                  )
                )
              )
            )
            (if bestEn
              (progn
                (setq vlaCon (vlax-ename->vla-object bestEn))
                (if (not (vl-catch-all-error-p
                           (vl-catch-all-apply 'vla-put-Elevation (list vlaCon val))))
                  (setq cnt (+ cnt 1))
                )
              )
            )
          )
        )
        (setq i (+ i 1))
      )
      (princ (strcat "\n>> 赋标高完成！成功为 " (itoa cnt) " 处等高线写入真实高程 Z 值。现在可运行 PVCABLE 进行三维精算！"))
    )
    (princ "\n[取消] 未完整选择文字或等高线。")
  )

  (pv:cleanup)
  (vla-EndUndoMark doc)
  (princ)
)

;;; ============================================================================
;;; 辅助命令 4: PVHELP — 命令帮助面板
;;; ============================================================================
(defun C:PVHELP ()
  (princ "\n================================================================")
  (princ "\n  光伏等高线交流电缆三维测长插件命令说明")
  (princ "\n  1. PVCABLE  : 主命令，读取等高线标高计算电缆三维贴地斜长、")
  (princ "\n                叠加立管+终端预留+波形弛度，自动图面标注并导出CSV")
  (princ "\n  2. PV3DLINE : 将二维电缆多段线投影生成真实贴地三维多段线(3DPOLY)")
  (princ "\n  3. PVELEV   : 当等高线Z=0时，自动拾取图面高程文字批量赋予标高")
  (princ "\n  4. PVHELP   : 显示本帮助信息")
  (princ "\n================================================================")
  (princ)
)

(princ "\n>> 光伏等高线电缆三维测长插件加载成功！输入 [PVCABLE] 开始测长导出，输入 [PVHELP] 查看全部命令。")
(princ)
