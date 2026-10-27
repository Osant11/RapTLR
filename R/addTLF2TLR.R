#' Create the appendix of a docx file
#'
#' This function create the appendix of docx file that as been imported into a R object.
#'
#' @param imported_docx_object An imported docx file saved as R object .
#' @param path_TLFs Path of the TLFs
#' @param output_structure_list List of the outputs to be imported to the TLR
#' @noRd


addTLF2TLR <- function(imported_docx_object = imported_docx_object,
                       path_TLFs = path_TLFs,
                       output_structure_list = output_structure_list,
                       keyword = "LISTOFAPPENDICES") {

  # Path of bookmark outputs
  path_docx_bk <- file.path(path_TLFs, "bookmarked")

  # List of bookmark outputs
  list_outputs <- list.files(path_docx_bk)

  # Path of each bookmark outputs
  file_path_outputs <- file.path(path_docx_bk, list_outputs)


  message("Outputs to be loaded into the appendice: ", paste(list_outputs, collapse = ", "))


  # Printing Sections and associated outputs
  purrr::iwalk(output_structure_list, \(output, section){

    msg <- glue::glue( "Section: {section}; Outputs: {paste(paste0('LK', output), collapse = ', ')}" )
    message(msg)

  })


  #
  docx_appendice <- officer::cursor_reach(x = imported_docx_object, keyword = keyword)
  docx_appendice <- officer::cursor_end(docx_appendice)
  docx_appendice <- officer::body_add_break(docx_appendice, pos = "after")

  docx_appendice <- officer::body_end_section_portrait(docx_appendice)

  title1 <- NULL; iduApp <- NULL; dim1 <- NULL; iduj <- NULL


  for (i2 in 1:length(output_structure_list)) {

    docx_appendice=officer::body_add_par(docx_appendice, names( output_structure_list[i2] ), style = "heading 3", pos = "after")
    docx_appendice=officer::body_add_par(docx_appendice, "")

    sub_list = output_structure_list[[i2]]
    i=1; iduj=NULL

    for (i in 1:length(sub_list)) {
      docx_appendice=officer::body_add_par(docx_appendice, "")
      #print( file_path_outputs[ i ] )
      #idui=idu2[i]
      if (i!=1) {
        docx_appendice=officer::body_add_par(docx_appendice, "", pos = "after")
      }

      path_i <- file.path( path_docx_bk, paste0( "LK", sub_list[ i ], ".docx" ) )

      tb1=officer::read_docx( path_i )
      dim1=tb1$sect_dim

      # Detect landscape from orient attribute OR page dimensions (width > height).
      # Some RTF-to-DOCX converters set landscape dimensions but omit the
      # w:orient="landscape" XML attribute, causing officer to report
      # sect_dim$landscape = FALSE even though the page is landscape.
      is_landscape <- dim1$landscape ||
        (dim1$page["width"] > dim1$page["height"])

      ##
      tbi=officer::docx_summary(tb1)
      tbj=tbi[which(tbi$is_header),]
      tbj=tbj[order(tbj$row_id),]
      idujj=strsplit(tbj$text[1],":")[[1]][1]


      iduApp=c(iduApp, idujj)

      tmpi=officer::docx_summary(tb1)
      temi=tmpi$text
      temi=temi[temi!=""][1]
      temi=substr(temi,regexec("[:]", temi)[[1]][1]+1, nchar(temi))
      isim=1
      while(1){
        temi=gsub("^ ","",temi)
        isim=isim+1
        if (isim==5) break
      }

      title1=c(title1,temi)

      ##
      docx_appendice=officer::body_add_docx(docx_appendice, src= path_i)

      # if (!(i2==length(sec1) & i==length(idu2))) {
      if (is_landscape) {
        docx_appendice=officer::body_end_section_landscape(docx_appendice)
      } else {
        docx_appendice=officer::body_end_section_portrait(docx_appendice)
      }

    }
  }

  docx_appendice=officer::cursor_end(docx_appendice)
  docx_appendice=officer::body_remove(docx_appendice)
  docx_appendice=officer::cursor_end(docx_appendice)
  if (!is.null(dim1)) {
    is_landscape <- dim1$landscape ||
      (dim1$page["width"] > dim1$page["height"])
    if (is_landscape) {
      docx_appendice=officer::body_end_section_landscape(docx_appendice)
    }
  }


  docx_appendice=officer::cursor_reach(docx_appendice, keyword)

  for (i in 1:length(iduApp)) {

    idui=iduApp[i]
    idui=gsub(" ","_",idui)

    # Build a complete OOXML paragraph with a 5-run REF field structure.
    # This is more robust than run_word_field(..., prop = fp_text(bold = TRUE))
    # because officer's run_word_field emits only begin + instrText + end runs
    # with no 'separate' result run. When Word updates the field (Ctrl+A -> F9),
    # it inserts a fresh result run using the bookmark target's formatting,
    # discarding the field instruction's rPr -> bold is lost.
    #
    # The fix uses two mechanisms together:
    #   1. \* MERGEFORMAT in the field instruction: tells Word to preserve the
    #      formatting of the existing result run when updating the field.
    #   2. Pre-populated result run (fldChar separate + bold w:t + fldChar end):
    #      supplies the bold rPr that MERGEFORMAT will then preserve on update.
    #
    # Result: bold survives Ctrl+A -> F9. The \h switch is preserved for hyperlinks.
    wp_ns      <- "xmlns:w=\"http://schemas.openxmlformats.org/wordprocessingml/2006/main\""
    run_begin  <- "<w:r><w:rPr><w:b/><w:bCs/></w:rPr><w:fldChar w:fldCharType=\"begin\"/></w:r>"
    run_instr  <- sprintf("<w:r><w:rPr><w:b/><w:bCs/></w:rPr><w:instrText xml:space=\"preserve\"> REF %s \\h \\* MERGEFORMAT </w:instrText></w:r>", idui)
    run_sep    <- "<w:r><w:rPr><w:b/><w:bCs/></w:rPr><w:fldChar w:fldCharType=\"separate\"/></w:r>"
    run_result <- sprintf("<w:r><w:rPr><w:b/><w:bCs/></w:rPr><w:t>%s</w:t></w:r>", idui)
    run_end    <- "<w:r><w:rPr><w:b/><w:bCs/></w:rPr><w:fldChar w:fldCharType=\"end\"/></w:r>"
    run_suffix <- sprintf("<w:r><w:t xml:space=\"preserve\">: %s</w:t></w:r>", title1[i])

    para_xml <- sprintf("<w:p %s>%s%s%s%s%s%s</w:p>",
      wp_ns, run_begin, run_instr, run_sep, run_result, run_end, run_suffix)

    docx_appendice=officer::body_add_xml(docx_appendice, str = para_xml, pos = "after")
  }

  docx_appendice=officer::body_replace_all_text(docx_appendice, keyword, "List of Tables/Figures")

  return(docx_appendice)

}
