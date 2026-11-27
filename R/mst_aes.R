#' Generate Most Common Adverse Events Summary Text
#'
#' This function analyzes adverse event data to identify and summarize the most common
#' treatment-emergent adverse events (TEAEs) by treatment group. It merges AE data with
#' subject-level data, calculates frequencies, filters by a specified threshold, and
#' generates a formatted text summary suitable for clinical study reports.
#'
#' @param arg_data A data frame containing adverse event data (e.g., ADAE dataset).
#'   Must include USUBJID for subject identification.
#' @param arg_data_adsl A data frame containing subject-level data (ADSL dataset).
#'   Must include USUBJID and the grouping variable specified in arg_grp.
#' @param arg_grp A grouping variable (unquoted) for treatment groups (e.g., ARM, TRT01A).
#' @param arg_var A variable (unquoted) containing the adverse event terms to analyze
#'   (e.g., AEDECOD for preferred terms, AEBODSYS for system organ class).
#' @param arg_fl_rest Unquoted expression. Optional filter condition to subset the AE
#'   dataset before analysis. Default is NULL (no filtering).
#' @param arg_trt_flt A treatment group column name (unquoted, use backticks for names
#'   with spaces) to use for frequency filtering. Only events with frequency >= arg_frq
#'   in this treatment group will be included. When \code{NULL} (the default), events
#'   meeting the threshold in **any** treatment arm are included, and the trailing
#'   sentence will read "in any treatment group" rather than naming a specific arm.
#' @param arg_frq Numeric threshold for minimum frequency percentage. When
#'   \code{arg_trt_flt} is provided, only events with frequency >= this value in that
#'   arm are included. When \code{arg_trt_flt = NULL}, events where at least one arm
#'   has frequency >= this value are included. Default is 15.
#' @param arg_freq_num Logical. If TRUE, returns frequency as numeric; if FALSE, as
#'   percentage string. Default is TRUE.
#' @param arg_rounding Number of decimal places for rounding frequencies. Default is 1.
#'
#' @return A character string containing a formatted summary of the most common adverse
#'   events, including frequencies for each treatment group, suitable for inclusion in
#'   clinical study reports.
#'
#' @examples
#'
#' # Find most common AEs (>=15%) in Xanomeline High Dose group
#' fct_mst_aes(
#'   arg_data = tlr_adae,
#'   arg_data_adsl = tlr_adsl,
#'   arg_grp = ARM,
#'   arg_var = AEDECOD,
#'   arg_fl_rest = TRTEMFL == "Y",
#'   arg_trt_flt = `Xanomeline High Dose`
#' )
#'
#' # Find most common AEs (>=15%) in ANY treatment group (arg_trt_flt = NULL)
#' fct_mst_aes(
#'   arg_data = tlr_adae,
#'   arg_data_adsl = tlr_adsl,
#'   arg_grp = ARM,
#'   arg_var = AEDECOD,
#'   arg_fl_rest = TRTEMFL == "Y",
#'   arg_trt_flt = NULL,
#'   arg_frq = 15
#' )
#'
#' # Find most common AEs (>=10%) with 2 decimal places
#' fct_mst_aes(
#'   arg_data = tlr_adae,
#'   arg_data_adsl = tlr_adsl,
#'   arg_grp = TRT01A,
#'   arg_var = AEDECOD,
#'   arg_fl_rest = TRTEMFL == "Y",
#'   arg_trt_flt = `Xanomeline High Dose`,
#'   arg_frq = 10,
#'   arg_rounding = 2
#' )
#'
#' # Analyze by system organ class instead of preferred term
#' fct_mst_aes(
#'   arg_data = tlr_adae,
#'   arg_data_adsl = tlr_adsl,
#'   arg_grp = ARM,
#'   arg_var = AEBODSYS,
#'   arg_fl_rest = TRTEMFL == "Y",
#'   arg_trt_flt = `Xanomeline High Dose`,
#'   arg_frq = 20
#' )
#'
#' @export


fct_mst_aes <- function( arg_data, arg_data_adsl, arg_grp, arg_var, arg_fl_rest = NULL, arg_trt_flt = NULL, arg_frq = 15, arg_freq_num = TRUE, arg_rounding = 1 ) {

  cond_fl   <- rlang::enquo( arg_fl_rest )
  trt_quo   <- rlang::enquo( arg_trt_flt )
  use_any   <- rlang::quo_is_null( trt_quo )

  data_grp <- arg_data_adsl %>%
    dplyr::select( USUBJID, {{ arg_grp }} )

  int_col <- dplyr::intersect( colnames( data_grp ), colnames( arg_data ) )

  wide_data <- arg_data %>%
    dplyr::filter( if( !rlang::quo_is_null( cond_fl ) ) !!cond_fl else TRUE ) %>%
    dplyr::left_join( data_grp, by = int_col ) %>%
    dplyr::group_by( {{ arg_grp }}, {{ arg_var }} ) %>% 
    dplyr::summarise( count = dplyr::n_distinct( USUBJID ), .groups = "drop" ) %>% 
    dplyr::left_join( fct_grp_tbl( arg_data = arg_data_adsl, arg_grp = {{ arg_grp }} ), by = dplyr::join_by( {{ arg_grp }} ) ) %>%
    dplyr::mutate( dplyr::across( dplyr::everything(), ~ ifelse( is.na( . ), 0, . ) ),
                   Freq = round( 100 * count / n_rand, arg_rounding ) ) %>% 
    dplyr::arrange( dplyr::desc( count ) ) %>%
    tidyr::pivot_wider( id_cols = -c( n_rand, count ),
                        names_from =  {{ arg_grp }},
                        values_from = c( Freq ), 
                        values_fill = 0 )

  if ( use_any ) {
    # Keep rows where at least one numeric arm column meets the threshold.
    # Ordering is inherited from the pre-pivot arrange(desc(count)) above.
    wide_data <- wide_data %>%
      dplyr::filter( dplyr::if_any( dplyr::where( is.numeric ), ~ . >= arg_frq ) )
  } else {
    # Original behaviour: filter and sort on the specified arm column.
    wide_data <- wide_data %>%
      dplyr::arrange( dplyr::desc( !!trt_quo ) ) %>%
      dplyr::filter( !!trt_quo >= arg_frq )
  }

  # Build the trailing sentence depending on whether a specific arm was supplied.
  if ( use_any ) {
    suffix <- paste0( "The most common TEAEs with frequency \u2265", arg_frq, "% in any treatment group were: " )
  } else {
    suffix <- paste0( "The most common TEAEs with frequency \u2265", arg_frq,
                      "% on ", stringr::str_to_title( rlang::as_name( trt_quo ) ), " were: " )
  }

  wide_data %>%
    dplyr::mutate( dplyr::across( dplyr::where( is.numeric ), ~ paste0( ., "%" ) ),
                   dplyr::across( -{{ arg_var }}, ~ paste( .x, stringr::str_to_sentence( dplyr::cur_column( ) ) ) ) ) %>% 
    tidyr::unite( LABEL_TEXT, -{{ arg_var }}, sep = "; " ) %>% 
    dplyr::mutate( LABEL_TEXT = paste0( " (", LABEL_TEXT, ")" ), 
                   {{ arg_var }} := tolower( {{ arg_var }} ) ) %>% 
    tidyr::unite( LABEL_TEXT, dplyr::everything( ), sep = "" ) %>% 
    dplyr::pull( LABEL_TEXT ) %>% 
    paste( collapse = ", " ) %>% 
    stringr::str_replace( replacement = "), and", pattern = "(\\),)(?!(.|\n)*\\),)" ) %>% 
    paste0( suffix, . )
  
}