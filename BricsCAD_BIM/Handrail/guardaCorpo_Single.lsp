;; GuardaCorpo_Single - draws 3D handrail posts and top rail segment by segment.
;; Author: Felipe Brandão
;; Requires: BricsCAD BIM (_bimlinearsolid)
;; Units: meters (edit r and h below to change post radius and height)

(defun C:GuardaCorpo_Single (/ *error* ortho r h ducs orthomode osmode check p1 p2 p3 p4 align)

  (setq ducs (getvar "UcsDetect")) ; salva o estado do DUCS
  (setq orthomode (getvar "orthomode"))
  (setq osmode (getvar "osmode"))

  (defun *error* (msg)
    (if ducs (setvar "UcsDetect" ducs))
    (if orthomode (setvar "OrthoMode" orthomode))
    (if osmode (setvar "OSMODE" osmode))
    (if (and msg (not (wcmatch (strcase msg t) "*break*,*cancel*,*exit*")))
      (princ (strcat "\nError: " msg))
    )
    (princ)
  )

  ; dados iniciais (em metros)
  (initget "Yes No")
  (setq ortho (getkword "\nOrtogonal Apenas? [Yes/No] <Yes>: ")) ; se deseja desenhar ortogonal ou não
  (if (and (/= ortho "Yes") (/= ortho "No"))
    (setq ortho "Yes")
  )
  (princ (strcat "\nOrtogonal apenas: " ortho))
  (setq r 0.024) ; raio dos cilindros do guarda-corpo
  (setq h 0.9)   ; altura dos cilindros
  (setq check nil) ; quando um ponto é selecionado, check passa a ser o ponto

  (while (not (and check (listp check)))
    (initget 128)
    (command "cylinder" (setq check (getpoint "\nEscolha o primeiro ponto <Mudar>: ")) (command)) ; cancela o comando auxiliar
    (if (not (and check (listp check)))
      (progn
        (if (= ortho "Yes")
          (setq ortho "No")
          (setq ortho "Yes")
        )
        (princ (strcat "\nOrtogonal apenas: " ortho))
      )
    )
  )
  (setq p1 (getvar "LastPoint"))
  (command "cylinder" p1 r h)

  (while p1
    (setq check nil)

    (while (not (and check (listp check)))
      (if (= ortho "Yes")
        (progn
          (if ducs (setvar "ucsdetect" -1))
          (setvar "orthomode" 1)
          (setvar "osmode" 16393)
          (initget 128)
          (command "cylinder" (setq check (getpoint p1 "\nEscolha o próximo ponto <Mudar>: ")) (command))
          (if (and check (listp check))
            (setq p2 (getvar "LastPoint"))
          )
          (if ducs (setvar "ucsdetect" ducs))
          (setvar "OrthoMode" orthomode)
          (setvar "osmode" osmode)
        )
        (progn ; ortho = No
          (initget 128)
          (command "cylinder" (setq check (getpoint "\nEscolha o próximo ponto <Mudar>: ")) (command))
          (if (and check (listp check))
            (progn
              (setq p2 (getvar "LastPoint"))
              (initget "X Y Z Nada")
              (setq align (getkword "\nDeseja alinhar coordenada com [X/Y/Z/Nada] <Nada>: "))
              (cond
                ((= align "X") (setq p2 (list (car p2) (cadr p1) (caddr p2))))
                ((= align "Y") (setq p2 (list (car p1) (cadr p2) (caddr p2))))
                ((= align "Z") (setq p2 (list (car p2) (cadr p2) (caddr p1))))
              )
            )
          )
        )
      )

      (if (not (and check (listp check)))
        (progn
          (if (= ortho "Yes")
            (setq ortho "No")
            (setq ortho "Yes")
          )
          (princ (strcat "\nOrtogonal apenas: " ortho))
        )
      )
    )

    (command "cylinder" p2 r h)

    ; pontos iniciais e finais para o corrimão
    (setq p3 (list (car p1) (cadr p1) (+ (caddr p1) h)))
    (setq p4 (list (car p2) (cadr p2) (+ (caddr p2) h)))

    ; faz o corrimão
    (command "_bimlinearsolid" "Circular" "j" r p3 p4 "")

    (setq p1 p2)
  )

  (if ducs (setvar "UcsDetect" ducs))
  (if orthomode (setvar "OrthoMode" orthomode))
  (if osmode (setvar "OSMODE" osmode))
  (princ)
)

(princ "\nGuardaCorpo_Single loaded. Command: GUARDACORPO_SINGLE.")
(princ)
