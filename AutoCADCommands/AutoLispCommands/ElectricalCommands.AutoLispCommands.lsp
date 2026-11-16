;; ElectricalCommands AutoLISP Loader
;; Loads all bundled LSP utilities safely.

(vl-load-com)
(setq ec-loader-file "ElectricalCommands.AutoLispCommands.lsp")

;; Function to safely find the bundle directory based on this file's location
(defun ec-get-bundle-dir ( / this-file full-path dir)
  ;; 1. Try to find this loader file itself
  (setq this-file "ElectricalCommands.AutoLispCommands.lsp")
  (setq full-path (findfile this-file))
  
  (cond
    ;; Case A: File found and is a string
    ((= (type full-path) 'STR)
      (setq dir (vl-filename-directory full-path))
      (princ (strcat "\n[ElectricalCommands] Bundle Root detected: " dir))
      dir ;; Return directory string
    )
    ;; Case B: Not found, return nil
    (t 
      (princ "\n[ElectricalCommands] Warning: Could not detect bundle root path.")
      nil
    )
  )
)

;; Initialize the base directory variable
(setq ec-base-dir (ec-get-bundle-dir))

;; Function to load a specific file
(defun ec-load-lisp (fname / full-path loaded)
  ;; 1. Try to find file using standard AutoCAD support paths
  (setq full-path (findfile fname))
  
  ;; 2. If not found, and we know the bundle dir, look there explicitly
  (if (and (null full-path) (= (type ec-base-dir) 'STR))
    (setq full-path (findfile (strcat ec-base-dir "\\" fname)))
  )

  ;; 3. Load it if found
  (if (and full-path (= (type full-path) 'STR))
    (progn
      ;; Use vl-catch-all-apply to prevent one bad file from crashing the whole loader
      (if (vl-catch-all-error-p (vl-catch-all-apply 'load (list full-path)))
        (princ (strcat "\n[ElectricalCommands] ERROR loading file: " fname))
        (setq loaded T)
      )
    )
    (princ (strcat "\n[ElectricalCommands] Missing file: " fname))
  )
  loaded
)

;; Discover utility files in the bundle folder and exclude the loader itself.
(defun ec-discover-lisp-files ( / files)
  (if (= (type ec-base-dir) 'STR)
    (progn
      (setq files (vl-directory-files ec-base-dir "*.lsp" 1))
      (if files
        (setq files
          (vl-remove-if
            '(lambda (x) (= (strcase x) (strcase ec-loader-file)))
            files
          )
        )
      )
      (if files
        (acad_strlsort files)
        nil
      )
    )
    nil
  )
)

;; ---------------------------------------------------------------------------
;; Command switches
;; The ACIES desktop app (Tools > AutoCAD Plugins > Commands) writes the names
;; of switched-off commands, one per line, to
;; %USERPROFILE%\Documents\ProjectManagementApp\autocad_disabled_commands.txt.
;; ec-lisp-commands.txt (written at build time, one "file.lsp|COMMAND" per
;; line) says which file defines which command.
;; ---------------------------------------------------------------------------

;; Returns the non-blank, non-comment lines of a text file in upper case.
(defun ec-read-name-list (path / f line names)
  (if (and (= (type path) 'STR) (setq f (open path "r")))
    (progn
      (while (setq line (read-line f))
        (setq line (strcase (vl-string-trim " \t\r" line)))
        (if (and (/= line "") (/= (substr line 1 1) "#"))
          (setq names (cons line names))
        )
      )
      (close f)
    )
  )
  names
)

;; Returns ((FILE . COMMAND) ...) from ec-lisp-commands.txt, in upper case.
(defun ec-read-command-map ( / pairs pos)
  (if (= (type ec-base-dir) 'STR)
    (foreach line (ec-read-name-list (strcat ec-base-dir "\\ec-lisp-commands.txt"))
      (if (setq pos (vl-string-position (ascii "|") line))
        (setq pairs
          (cons (cons (substr line 1 pos) (substr line (+ pos 2))) pairs)
        )
      )
    )
  )
  pairs
)

;; The commands a file defines, per ec-lisp-commands.txt.
(defun ec-file-commands (fname / names)
  (foreach pair ec-command-map
    (if (= (car pair) (strcase fname))
      (setq names (cons (cdr pair) names))
    )
  )
  names
)

;; T when every command a file defines is switched off. Such a file is not
;; loaded at all, which leaves its command names free for the user's own
;; aliases and functions.
(defun ec-file-switched-off (fname / names)
  (setq names (ec-file-commands fname))
  (and
    names
    ec-commands-off
    (vl-every '(lambda (name) (member name ec-commands-off)) names)
  )
)

(setq ec-command-map (ec-read-command-map))
(setq ec-commands-off
  (if (getenv "USERPROFILE")
    (ec-read-name-list
      (strcat
        (getenv "USERPROFILE")
        "\\Documents\\ProjectManagementApp\\autocad_disabled_commands.txt"
      )
    )
  )
)

(setq ec-autolisp-files (ec-discover-lisp-files))

(if ec-autolisp-files
  (progn
    (setq ec-total-count (length ec-autolisp-files))
    (setq ec-loaded-count 0)
    (setq ec-off-count 0)
    (princ (strcat "\n[ElectricalCommands] Discovered " (itoa ec-total-count) " utility .lsp file(s)."))

    (foreach f ec-autolisp-files
      (if (ec-file-switched-off f)
        (setq ec-off-count (+ ec-off-count (length (ec-file-commands f))))
        (if (ec-load-lisp f)
          (progn
            (setq ec-loaded-count (+ ec-loaded-count 1))
            ;; A file with some commands on and some off: clear the ones that are off.
            (foreach name (ec-file-commands f)
              (if (member name ec-commands-off)
                (progn
                  (set (read (strcat "c:" name)) nil)
                  (setq ec-off-count (+ ec-off-count 1))
                )
              )
            )
          )
        )
      )
    )

    (princ
      (strcat
        "\nElectricalCommands AutoLISP commands loaded ("
        (itoa ec-loaded-count)
        "/"
        (itoa ec-total-count)
        ")."
      )
    )
    (if (> ec-off-count 0)
      (princ
        (strcat
          "\n[ElectricalCommands] "
          (itoa ec-off-count)
          " AutoLISP command(s) switched off in the ACIES app."
        )
      )
    )
  )
  (princ "\n[ElectricalCommands] Warning: No utility .lsp files discovered to load.")
)

(princ)