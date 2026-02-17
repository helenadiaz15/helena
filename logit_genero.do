*=================================
* LOGIT PRELIMINAR - CON ANÁLISIS POR GÉNERO
* Autor: Helena Diaz
* Fecha de creación: 15/feb/2025
* Última modificación: 17/feb/2026
*==================================

clear all

*-----------------------------------------------------------*
* Ruta de los archivos
*-----------------------------------------------------------*
global dir         "/Users/helenadiaz/Documents/EAFIT/Pagadiarios/Datos/Original"
global descriptivas "/Users/helenadiaz/Documents/EAFIT/Pagadiarios/Outputs/Descriptivas"
global dir_process "/Users/helenadiaz/Documents/EAFIT/Pagadiarios/Datos/Procesados"
global modelos     "/Users/helenadiaz/Documents/EAFIT/Pagadiarios/Outputs/Modelos"

*-----------------------------------------------------------*
* Importando los datos
*-----------------------------------------------------------*
use "$dir_process/base_pagadiarios_complete_final.dta", clear

*-----------------------------------------------------------*
* Globals de variables
*-----------------------------------------------------------*
global sociodemo "sexo edad2 escolaridad estado_civil estrato rango_ingreso responsable_dinero convive ciclo2 ocupacion_general prestamos_general ahorro_formal ahorro_general"

global financial "financial_literacy cognitive_reflection"

* Nota: se eliminó el duplicado de "estrato" que existía en la versión anterior
global soc_fin "sexo edad2 escolaridad estado_civil estrato responsable_dinero convive ciclo2 ocupacion_general prestamos_general ahorro_formal ahorro_general financial_literacy cognitive_reflection"

* Variables sin sexo (para modelos por género, donde sexo no es regresor)
global sociodemo_nosexo "edad2 escolaridad estado_civil estrato rango_ingreso responsable_dinero convive ciclo2 ocupacion_general prestamos_general ahorro_formal ahorro_general"

global soc_fin_nosexo "edad2 escolaridad estado_civil estrato responsable_dinero convive ciclo2 ocupacion_general prestamos_general ahorro_formal ahorro_general financial_literacy cognitive_reflection"

global sesgos "present_bias1 present_bias_mean risk_averse_mean autocontrol disponibilidad attibution halo_banco halo_coop halo_pagad familiaridad sobreconfianza optimismo herding"

*-----------------------------------------------------------*
* Programas auxiliares para evitar repetición de código
*-----------------------------------------------------------*

* Programa: escribe encabezados en la hoja de Excel activa
capture program drop escribir_encabezados
program define escribir_encabezados
    args titulo
    putexcel A1:F1 = "`titulo'", hcenter merge bold border(bottom)
    putexcel A2 = "Variable", bold
    putexcel B2 = "Coeficiente", bold
    putexcel C2 = "SE", bold
    putexcel D2 = "N", bold
    putexcel E2 = "p-valor", bold
    putexcel F2 = "Sig", bold
    putexcel A2:F2, border(bottom)
end

* Programa: exporta resultados de un logit conjunto (ya estimado) a Excel
* Uso: exportar_conjunto "lista de variables" num_vars
capture program drop exportar_conjunto
program define exportar_conjunto
    args varlist nvars

    mat def resultados = r(table)
    local N = e(N)

    * Nombres de variables
    local fila = 3
    foreach var in `varlist' {
        putexcel A`fila' = "`var'"
        local ++fila
    }

    * Coeficientes y estadísticas
    local fila = 3
    forvalues j = 1/`nvars' {
        putexcel B`fila' = resultados[1,`j']
        putexcel C`fila' = resultados[2,`j']
        putexcel D`fila' = `N'
        putexcel E`fila' = resultados[4,`j']

        local pval = resultados[4,`j']
        if `pval' < 0.01 {
            local sig "***"
        }
        else if `pval' < 0.05 {
            local sig "**"
        }
        else if `pval' < 0.10 {
            local sig "*"
        }
        else {
            local sig ""
        }
        putexcel F`fila' = "`sig'"

        local ++fila
    }
end

* Programa: corre logits una a una y exporta a Excel
* Uso: logit_una_a_una depvar "lista de variables"
capture program drop logit_una_a_una
program define logit_una_a_una
    args depvar varlist

    local fila = 3
    foreach var in `varlist' {
        di as text "Procesando: `var'"

        logit `depvar' `var'

        local coef = _b[`var']
        local sd   = _se[`var']
        local N    = e(N)

        local z    = `coef'/`sd'
        local pval = 2*(1-normal(abs(`z')))

        if `pval' < 0.01 {
            local sig "***"
        }
        else if `pval' < 0.05 {
            local sig "**"
        }
        else if `pval' < 0.10 {
            local sig "*"
        }
        else {
            local sig ""
        }

        qui putexcel A`fila' = "`var'"
        qui putexcel B`fila' = `coef', nformat(number_d3)
        qui putexcel C`fila' = `sd', nformat(number_d3)
        qui putexcel D`fila' = `N', nformat(number)
        qui putexcel E`fila' = `pval', nformat(number_d3)
        qui putexcel F`fila' = "`sig'"

        local ++fila
    }
end

*===================================================================*
*  SECCIÓN 1: MODELOS CON MUESTRA COMPLETA (como el original)
*===================================================================*

di as result "============================================="
di as result "  MUESTRA COMPLETA"
di as result "============================================="

*----- 1.1 Logit conjunto socio y financial -----*
putexcel set "$modelos/Logit.xlsx", replace sheet("Socio_finan_conjunto")
escribir_encabezados "Variables sociodemográficas y financieras conjunto"

logit pagadiario_general_personal $soc_fin
local nvars : word count $soc_fin
exportar_conjunto "$soc_fin" `nvars'

*----- 1.2 Logit conjunto socio -----*
putexcel set "$modelos/Logit.xlsx", modify sheet("Socio_conjunto")
escribir_encabezados "Variables sociodemográficas conjunto"

logit pagadiario_general_personal $sociodemo
local nvars : word count $sociodemo
exportar_conjunto "$sociodemo" `nvars'

*----- 1.3 Logit conjunto financial -----*
putexcel set "$modelos/Logit.xlsx", modify sheet("Financ_conjunto")
escribir_encabezados "Variables financieras conjunto"

logit pagadiario_general_personal $financial
local nvars : word count $financial
exportar_conjunto "$financial" `nvars'

*----- 1.4 Sociodemográficas una a una -----*
putexcel set "$modelos/Logit.xlsx", modify sheet("Sociodemo_una_a_una")
escribir_encabezados "Variables sociodemográficas una a una"
logit_una_a_una pagadiario_general_personal "$sociodemo"

*----- 1.5 Sesgos una a una -----*
putexcel set "$modelos/Logit.xlsx", modify sheet("sesgos")
escribir_encabezados "Sesgos uno a uno"
logit_una_a_una pagadiario_general_personal "$sesgos"

*----- 1.6 Logit conjunto sesgos -----*
putexcel set "$modelos/Logit.xlsx", modify sheet("sesgos_conjunto")
escribir_encabezados "Sesgos conjunto"

logit pagadiario_general_personal $sesgos
local nvars : word count $sesgos
exportar_conjunto "$sesgos" `nvars'

*----- 1.7 Modelo completo (sesgos + socio + financial) -----*
putexcel set "$modelos/Logit.xlsx", modify sheet("Modelo_completo")
escribir_encabezados "Modelo completo: sesgos + sociodemográficas + financieras"

global modelo_completo "$sesgos $soc_fin"
logit pagadiario_general_personal $modelo_completo
local nvars : word count $modelo_completo
exportar_conjunto "$modelo_completo" `nvars'


*===================================================================*
*  SECCIÓN 2: MODELOS POR GÉNERO
*===================================================================*
* sexo == 0: Mujeres   |   sexo == 1: Hombres
* En los modelos por género, sexo se excluye como regresor.
*===================================================================*

foreach g in 0 1 {

    if `g' == 0 {
        local genero_label "Mujeres"
        local genero_suffix "_mujeres"
    }
    else {
        local genero_label "Hombres"
        local genero_suffix "_hombres"
    }

    di as result "============================================="
    di as result "  `genero_label'"
    di as result "============================================="

    preserve
    keep if sexo == `g'

    *----- 2.1 Logit conjunto socio y financial (sin sexo) -----*
    putexcel set "$modelos/Logit.xlsx", modify sheet("Socio_finan`genero_suffix'")
    escribir_encabezados "Sociodemográficas y financieras conjunto - `genero_label'"

    logit pagadiario_general_personal $soc_fin_nosexo
    local nvars : word count $soc_fin_nosexo
    exportar_conjunto "$soc_fin_nosexo" `nvars'

    *----- 2.2 Logit conjunto socio (sin sexo) -----*
    putexcel set "$modelos/Logit.xlsx", modify sheet("Socio_conj`genero_suffix'")
    escribir_encabezados "Sociodemográficas conjunto - `genero_label'"

    logit pagadiario_general_personal $sociodemo_nosexo
    local nvars : word count $sociodemo_nosexo
    exportar_conjunto "$sociodemo_nosexo" `nvars'

    *----- 2.3 Logit conjunto financial -----*
    putexcel set "$modelos/Logit.xlsx", modify sheet("Financ_conj`genero_suffix'")
    escribir_encabezados "Variables financieras conjunto - `genero_label'"

    logit pagadiario_general_personal $financial
    local nvars : word count $financial
    exportar_conjunto "$financial" `nvars'

    *----- 2.4 Sociodemográficas una a una (sin sexo) -----*
    putexcel set "$modelos/Logit.xlsx", modify sheet("Socio_1a1`genero_suffix'")
    escribir_encabezados "Sociodemográficas una a una - `genero_label'"
    logit_una_a_una pagadiario_general_personal "$sociodemo_nosexo"

    *----- 2.5 Sesgos una a una -----*
    putexcel set "$modelos/Logit.xlsx", modify sheet("sesgos_1a1`genero_suffix'")
    escribir_encabezados "Sesgos uno a uno - `genero_label'"
    logit_una_a_una pagadiario_general_personal "$sesgos"

    *----- 2.6 Logit conjunto sesgos -----*
    putexcel set "$modelos/Logit.xlsx", modify sheet("sesgos_conj`genero_suffix'")
    escribir_encabezados "Sesgos conjunto - `genero_label'"

    logit pagadiario_general_personal $sesgos
    local nvars : word count $sesgos
    exportar_conjunto "$sesgos" `nvars'

    *----- 2.7 Modelo completo (sesgos + socio + financial, sin sexo) -----*
    global modelo_completo_nosexo "$sesgos $soc_fin_nosexo"
    putexcel set "$modelos/Logit.xlsx", modify sheet("Completo`genero_suffix'")
    escribir_encabezados "Modelo completo - `genero_label'"

    logit pagadiario_general_personal $modelo_completo_nosexo
    local nvars : word count $modelo_completo_nosexo
    exportar_conjunto "$modelo_completo_nosexo" `nvars'

    restore
}

di as result "============================================="
di as result "  PROCESO COMPLETADO"
di as result "============================================="
