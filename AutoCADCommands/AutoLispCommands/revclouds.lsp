;; LISP script for an enhanced REV command.

(defun rev-read-file (path / file line text)
  (if (setq file (open path "r"))
    (progn
      (setq text "")
      (while (setq line (read-line file))
        (setq text (strcat text line))
      )
      (close file)
      text
    )
  )
)

(defun rev-extract-quoted-values (text / values idx start end)
  (setq values '())
  (setq idx 0)
  (while (setq start (vl-string-search "\"" text idx))
    (setq end (vl-string-search "\"" text (+ start 1)))
    (if end
      (progn
        (setq values (append values (list (substr text (+ start 2) (- end start 1)))))
        (setq idx (+ end 1))
      )
      (setq idx (strlen text))
    )
  )
  values
)

(defun rev-read-disciplines (/ path contents key-pos list-start list-end list-text)
  (vl-load-com)
  (setq path (strcat (getenv "APPDATA") "\\ProjectManagementApp\\settings.json"))
  (setq contents (rev-read-file path))
  (if contents
    (progn
      (setq key-pos (vl-string-search "\"discipline\"" contents))
      (if key-pos
        (progn
          (setq list-start (vl-string-search "[" contents key-pos))
          (if list-start
            (progn
              (setq list-end (vl-string-search "]" contents list-start))
              (if list-end
                (progn
                  (setq list-text (substr contents (+ list-start 2) (- list-end list-start 1)))
                  (rev-extract-quoted-values list-text)
                )
              )
            )
          )
        )
      )
    )
  )
)

(defun rev-discipline-to-letter (name / upper)
  (setq upper (strcase name))
  (cond
    ((= upper "ELECTRICAL") "E")
    ((= upper "MECHANICAL") "M")
    ((= upper "PLUMBING") "P")
    (T nil)
  )
)

(defun rev-discipline-letters (names / letters letter)
  (setq letters '())
  (foreach name names
    (setq letter (rev-discipline-to-letter name))
    (if letter
      (setq letters (append letters (list letter)))
    )
  )
  letters
)

(defun rev-letter-from-leading (text / first)
  (if (and text (> (strlen text) 0))
    (progn
      (setq first (substr (strcase text) 1 1))
      (if (member first '("E" "M" "P")) first nil)
    )
  )
)

(defun rev-discipline-prefix (/ discipline_letters discipline_count file_letter layout_letter)
  (setq discipline_letters (rev-discipline-letters (rev-read-disciplines)))
  (setq discipline_count (length discipline_letters))
  (setq file_letter (rev-letter-from-leading (getvar "DWGNAME")))
  (setq layout_letter (rev-letter-from-leading (getvar "CTAB")))
  (cond
    ((> discipline_count 1) (or file_letter layout_letter (car discipline_letters)))
    ((= discipline_count 1) (car discipline_letters))
    (T (or file_letter layout_letter))
  )
)

(defun rev-start-cloud ()
  ;; Seed the shared setting with 1/8" when AutoCAD has no saved arc length.
  (if (zerop (getvar "REVCLOUDAPPROXARCLEN"))
    (setvar "REVCLOUDAPPROXARCLEN" 0.125))
  ;; Request the current command version, which uses one approximate arc length.
  (initcommandversion)
  (command "_.REVCLOUD"))

(defun c:REV (/ input loop start_pt mode ent_before ent_data new_data rev_layer_name delta_layer_name temp_val approx_arc last_ent env_val discipline_prefix *error*)
  (defun *error* (msg)
    (if (and msg (not (wcmatch (strcase msg) "*CANCEL*,*QUIT*,*BREAK*")))
      (princ (strcat "\nREV: " msg)))
    (princ))

  ;; --- 1. Memory Setup ---
  (if (null *last_rev_val*)
    (progn
      (setq env_val (getenv "REV_LAST_VAL"))
      (if (and env_val (/= env_val ""))
        (setq *last_rev_val* env_val)
        (setq *last_rev_val* "1")
      )
    )
  )

  (setq loop T)
  (setq mode "_R") ; Default mode
  (setq start_pt nil)

  ;; --- 2. The Main Prompt Loop ---
  (while loop
    (initget "Value Arc Rectangular Polygonal Freehand Object Style Modify")
    
    (setq input 
      (getpoint (strcat "\nCurrent Rev: " *last_rev_val* " - Specify start point or [Value/Arc/Rectangular/Polygonal/Freehand/Object/Style/Modify] <Rectangular>: "))
    )
    
    (cond
      ;; --- Option: Value ---
      ((= input "Value")
       (setq temp_val (getstring (strcat "\nEnter new revision value <" *last_rev_val* ">: ")))
       (if (/= temp_val "") 
           (progn
             (setq *last_rev_val* temp_val)
             (setenv "REV_LAST_VAL" *last_rev_val*)
           )
       )
      )

      ;; --- Option: Arc Length ---
      ((= input "Arc")
       (initget 6)
       (setq approx_arc (getdist "\nSpecify approximate length of arc: "))
       (if approx_arc
         (progn
           ;; Let REVCLOUD save the setting and cancel only the unfinished cloud.
           (rev-start-cloud)
           (command "_A" approx_arc)
           (command)
         )
       )
      )

      ;; --- Drawing Modes & Style ---
      ((= input "Style")       (setq mode "_S") (setq loop nil))
      ((= input "Rectangular") (setq mode "_R") (setq loop nil))
      ((= input "Polygonal")   (setq mode "_P") (setq loop nil))
      ((= input "Freehand")    (setq mode "_F") (setq loop nil))
      ((= input "Object")      (setq mode "_O") (setq loop nil))
      ((= input "Modify")      (setq mode "_M") (setq loop nil))

      ;; --- User Clicked a Point ---
      ((listp input)
       (setq start_pt input)
       (setq mode "_R")
       (setq loop nil)
      )

      ;; --- User hit Enter ---
      ((null input)
       (setq mode "_R")
       (setq loop nil)
      )
    )
  )

  ;; --- 3. Execute Drawing & Layer Management ---
  (setq discipline_prefix (rev-discipline-prefix))
  (if discipline_prefix
    (progn
      (setq rev_layer_name (strcat discipline_prefix "-Rev-" *last_rev_val*))
      (setq delta_layer_name (strcat discipline_prefix "-Delta-" *last_rev_val*))
    )
    (progn
      (setq rev_layer_name (strcat "rev-" *last_rev_val*))
      (setq delta_layer_name (strcat "delta-" *last_rev_val*))
    )
  )

  (if (not (tblsearch "LAYER" rev_layer_name))
    (command "_.-LAYER" "_NEW" rev_layer_name "_COLOR" "6" rev_layer_name "")
  )
  (if (not (tblsearch "LAYER" delta_layer_name))
    (command "_.-LAYER" "_NEW" delta_layer_name "_COLOR" "6" delta_layer_name "")
  )

  (setq ent_before (entlast))

  (rev-start-cloud)
  
  ;; Feed the mode and any preselected point to the active command.
  (cond
    ;; Case A: Rectangular with a pre-selected start point
    ((and (= mode "_R") start_pt)
      (command "_R")       ; Switch to Rectangular
      (command start_pt)   ; Feed the point we clicked earlier
    )
    
    ;; Case B: Just Rectangular (no point yet)
    ((= mode "_R")
      (command "_R")
    )

    ;; Case C: Any other mode (Polygonal, Object, etc)
    (T
      (command mode)
    )
  )

  ;; Wait for the native command, including when REV runs from a script.
  (while (/= 0 (logand 1 (getvar "CMDACTIVE")))
    (command PAUSE)
  )

  ;; --- 4. Tagging ---
  (setq last_ent (entlast))

  (if (not (equal ent_before last_ent))
    (progn
      (setq ent_data (entget last_ent))
      (setq new_data (subst (cons 8 rev_layer_name) (assoc 8 ent_data) ent_data))
      (entmod new_data)
      (create-rev-tag-only *last_rev_val* delta_layer_name)
    )
  )
  (princ)
)

;; --- Helper Function: Tag ---
(defun create-rev-tag-only (num layer_name)
  (prompt "\nSelect location for revision tag: ")
  (setq side_length 0.296) 
  (setq h (* side_length (/ (sqrt 3.0) 2.0)))
  (setq R (* h (/ 2.0 3.0)))
  (setq tag_center nil)
  (setq done nil)
  (while (not done)
    (setq gr (grread T 15 0))
    (setq event_type (car gr))
    (setq current_point (cadr gr))
    (cond
      ((= event_type 5)
        (redraw) 
        (setq p1 (polar current_point (* 0.5 pi) R))
        (setq p2 (polar current_point (* (/ 7.0 6.0) pi) R))
        (setq p3 (polar current_point (* (/ 11.0 6.0) pi) R))
        (grdraw p1 p2 6 -1) (grdraw p2 p3 6 -1) (grdraw p3 p1 6 -1)
      )
      ((= event_type 3) (setq tag_center current_point) (setq done T))
      ((or (= event_type 2) (= event_type 25)) (setq done T))
    )
  )
  (redraw) 
  (if tag_center
    (progn
      (setq p1 (polar tag_center (* 0.5 pi) R))
      (setq p2 (polar tag_center (* (/ 7.0 6.0) pi) R))
      (setq p3 (polar tag_center (* (/ 11.0 6.0) pi) R))
      (entmake (list (cons 0 "LWPOLYLINE") (cons 100 "AcDbEntity") (cons 8 layer_name) (cons 100 "AcDbPolyline") (cons 90 3) (cons 70 1) (cons 10 p1) (cons 10 p2) (cons 10 p3)))
      (if (not (tblsearch "STYLE" "Arial"))
        (entmake '((0 . "STYLE") (100 . "AcDbSymbolTableRecord") (100 . "AcDbTextStyleTableRecord")
                   (2 . "Arial") (70 . 0) (40 . 0.0) (41 . 1.0) (50 . 0.0)
                   (71 . 0) (42 . 0.0) (3 . "arial.ttf") (4 . ""))))
      (entmake (list (cons 0 "MTEXT") (cons 100 "AcDbEntity") (cons 8 layer_name) (cons 100 "AcDbMText") (cons 10 tag_center) (cons 40 0.1185) (cons 71 5) (cons 7 "Arial") (cons 1 num) (cons 41 0.0)))
    )
  )
)
(princ "\nCommand 'REV' loaded.")
(princ)
