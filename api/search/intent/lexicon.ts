/**
 * Vocabulario controlado de conceptos de Excel: puerto fiel de
 * un prototipo en Go que sirvió de referencia (ya eliminado). Solo datos; la lógica de detección vive en
 * `detect.ts`. Las formas superficiales (`forms`) están escritas ya en
 * minúsculas y sin acentos, igual que en el léxico de Go: pasan por la misma
 * canalización (normalizar + pre-paso + tokenizar + derivar) que las consultas,
 * así que las inflexiones coinciden solas.
 */

/** Categorías temáticas del catálogo, en el orden del léxico de Go. */
export type CategoryId = 'fundamentos' | 'ordenar' | 'formulas' | 'texto-fechas' | 'graficas' | 'macros';

export interface ConceptDef {
  id: string;
  label: string;
  /** Vacío (raíz del árbol) cuando el concepto no tiene padre. */
  parent: string;
  category: CategoryId;
  /** Formas superficiales que disparan el concepto, tal cual están en el léxico. */
  forms: string[];
}

/** Orden usado en «explorar por tema»; deriva del léxico original de Go. */
export const conceptDefs: ConceptDef[] = [
  // fundamentos
  {
    id: 'seleccion', label: 'Selección de celdas', parent: '', category: 'fundamentos',
    forms: [
      'seleccionar', 'seleccion', 'seleccionar celdas', 'seleccionar un rango',
      'rango de celdas', 'rangos', 'marcar celdas', 'select', 'selection',
      'ctrl clic', 'seleccionar varias celdas', 'rango',
    ],
  },
  {
    id: 'introducir-datos', label: 'Introducir datos', parent: '', category: 'fundamentos',
    forms: [
      'introducir datos', 'ingresar datos', 'escribir datos', 'capturar datos',
      'llenar celdas', 'escribir en una celda', 'editar celda', 'entrar datos',
      'enter data', 'cargar datos',
    ],
  },
  {
    id: 'copiar-pegar', label: 'Copiar, cortar y pegar', parent: '', category: 'fundamentos',
    forms: [
      'copiar', 'cortar', 'pegar', 'copiar y pegar', 'cortar y pegar',
      'portapapeles', 'ctrl c', 'ctrl x', 'ctrl v', 'copy', 'cut', 'paste',
      'duplicar tabla', 'duplicar celdas', 'mover celdas', 'mover una tabla',
      'copiar formulas', 'copiar formato',
    ],
  },
  {
    id: 'series-autocompletar', label: 'Series y autocompletar', parent: '', category: 'fundamentos',
    forms: [
      'autocompletar', 'autocompletado', 'series', 'serie de datos',
      'rellenar series', 'autofill', 'fill handle', 'serie de fechas',
      'serie de numeros', 'autocompletar dias', 'autocompletar meses',
      'llenado automatico',
    ],
  },
  {
    id: 'deshacer', label: 'Deshacer y rehacer', parent: '', category: 'fundamentos',
    forms: [
      'deshacer', 'rehacer', 'deshacer cambios', 'ctrl z', 'ctrl y', 'undo',
      'redo', 'volver atras', 'recuperar lo borrado', 'me equivoque',
    ],
  },
  {
    id: 'formato-numeros', label: 'Formato de números', parent: '', category: 'fundamentos',
    forms: [
      'formato de numeros', 'formato numerico', 'formato de moneda', 'moneda',
      'divisas', 'porcentaje', 'porcentajes', 'como poner porcentaje',
      'formato de porcentaje', 'decimales', 'separador de miles',
      'number format', 'simbolo de moneda', 'aplicar moneda',
    ],
  },
  {
    id: 'formato-celdas', label: 'Formato de celdas', parent: '', category: 'fundamentos',
    forms: [
      'formato de celdas', 'dar formato', 'formato', 'negrita', 'poner negrita',
      'negrillas', 'bold', 'cursiva', 'italica', 'italic', 'subrayado',
      'underline', 'color de letra', 'color de fuente', 'bordes', 'borde',
      'poner bordes', 'alinear texto', 'alineacion', 'ajustar texto',
      'copiar formato', 'pincel de formato', 'estilos de celda',
      'color de celda', 'relleno', 'resaltar',
    ],
  },
  {
    id: 'referencias-relativas', label: 'Referencias relativas', parent: '', category: 'fundamentos',
    forms: [
      'referencia relativa', 'referencias relativas', 'relativa', 'relativas',
      'la referencia cambia al copiar', 'relative reference',
      'la referencia se desplaza',
    ],
  },
  {
    id: 'referencias-absolutas', label: 'Referencias absolutas', parent: '', category: 'fundamentos',
    forms: [
      'referencia absoluta', 'referencias absolutas', 'absoluta', 'absolutas',
      'signo dolar', 'dolar', 'f4', 'tecla f4', 'fijar una celda',
      'bloquear celda', 'bloquear rango', 'bloquear la tabla',
      'absolute reference', 'que no cambie la referencia',
    ],
  },
  {
    id: 'referencias-mixtas', label: 'Referencias mixtas', parent: '', category: 'fundamentos',
    forms: [
      'referencia mixta', 'referencias mixtas', 'mixta', 'mixtas',
      'mixed reference', 'semifija', 'columna fija fila libre',
    ],
  },
  {
    id: 'rellenar-formulas', label: 'Rellenar fórmulas', parent: '', category: 'fundamentos',
    forms: [
      'rellenar formulas', 'copiar formula', 'arrastrar la formula',
      'controlador de relleno', 'fill down', 'rellenar hacia abajo',
      'doble clic relleno', 'extender la formula', 'fill formulas',
      'copiar la formula hacia abajo',
    ],
  },
  // ordenar
  {
    id: 'ordenar', label: 'Ordenar datos', parent: '', category: 'ordenar',
    forms: [
      'ordenar', 'ordenar datos', 'ordenar la tabla', 'ordenar una lista',
      'clasificar', 'ordenacion', 'reordenar', 'organizar', 'sort',
      'sorting', 'sort data', 'acomodar',
    ],
  },
  {
    id: 'ordenar-asc', label: 'Ordenar de A a Z', parent: 'ordenar', category: 'ordenar',
    forms: [
      'de a a z', 'a a z', 'de la a a la z', 'ascendente', 'de menor a mayor',
      'menor a mayor', 'del mas chico al mas grande', 'mas chico primero',
      'mas pequeno primero', 'sort ascending', 'ascending', 'orden creciente',
      'alfabetico',
    ],
  },
  {
    id: 'ordenar-desc', label: 'Ordenar de mayor a menor', parent: 'ordenar', category: 'ordenar',
    forms: [
      'de mayor a menor', 'mayor a menor', 'descendente', 'de la z a la a',
      'z a a', 'mas grande primero', 'mas alto primero',
      'del mas grande al mas chico', 'de mas alto a mas bajo',
      'sort descending', 'descending', 'orden decreciente',
    ],
  },
  {
    id: 'ordenar-texto', label: 'Ordenar texto', parent: 'ordenar', category: 'ordenar',
    forms: [
      'ordenar texto', 'ordenar nombres', 'ordenar apellidos',
      'ordenar palabras', 'orden alfabetico', 'sort text',
      'ordenar celdas de texto', 'alfabetico',
    ],
  },
  {
    id: 'ordenar-numeros', label: 'Ordenar números', parent: 'ordenar', category: 'ordenar',
    forms: [
      'ordenar numeros', 'ordenar cifras', 'ordenar valores',
      'ordenar importes', 'ordenar montos', 'sort numbers', 'orden numerico',
      'ordenar datos numericos',
    ],
  },
  {
    id: 'ordenar-fechas', label: 'Ordenar fechas', parent: 'ordenar', category: 'ordenar',
    forms: [
      'ordenar fechas', 'ordenar por fecha', 'ordenar cronologicamente',
      'mas reciente primero', 'mas antiguo primero',
      'del mas viejo al mas nuevo', 'de mas viejo a mas nuevo', 'sort dates',
      'orden por fecha', 'fecha mas reciente',
    ],
  },
  {
    id: 'ordenar-multicriterio', label: 'Ordenar por varios criterios', parent: 'ordenar', category: 'ordenar',
    forms: [
      'ordenar por varios criterios', 'varios criterios', 'multiples criterios',
      'dos criterios', 'tres criterios', 'por dos columnas',
      'ordenar por dos columnas', 'ordenar por varias columnas',
      'varias columnas', 'dos columnas', 'y luego', 'despues por',
      'primero por', 'desempatar', 'desempate', 'segundo criterio',
      'tercer criterio', 'agregar nivel', 'varios niveles',
      'niveles de ordenacion', 'multi-level sort',
      'sort by multiple columns', 'segunda columna', 'luego por',
    ],
  },
  {
    id: 'ordenar-encabezados', label: 'Encabezados al ordenar', parent: 'ordenar', category: 'ordenar',
    forms: [
      'encabezados', 'encabezado', 'fila de encabezados', 'titulos',
      'titulo de columna', 'fila de titulos', 'mis datos tienen encabezados',
      'mis datos tienen titulos', 'headers', 'header',
      'my data has headers', 'se movio la fila de titulos',
      'los titulos se ordenaron', 'la primera fila se ordeno',
      'marcar encabezados',
    ],
  },
  {
    id: 'ordenar-error-columna', label: 'Datos desalineados al ordenar', parent: 'ordenar', category: 'ordenar',
    forms: [
      'se desalineo', 'desalineado', 'desalineada', 'desalineadas',
      'desalineados', 'las filas ya no coinciden', 'los datos no coinciden',
      'solo una columna', 'ordenar una columna', 'ordenar una sola columna',
      'ordenar solo una columna', 'se mezclaron los datos',
      'los nombres ya no corresponden', 'expandir la seleccion',
      'continuar con la seleccion actual', 'la columna se ordeno sola',
      'datos corridos', 'se corrieron los datos',
    ],
  },
  {
    id: 'ordenar-lista-personalizada', label: 'Lista personalizada de orden', parent: 'ordenar', category: 'ordenar',
    forms: [
      'lista personalizada', 'listas personalizadas', 'orden personalizado',
      'ordenar por lista', 'custom list', 'custom order',
      'ordenar dias de la semana', 'dias de la semana',
      'lunes martes miercoles', 'ordenar por talla', 'pequeno mediano grande',
      'alta media baja', 'ordenar por jerarquia',
    ],
  },
  {
    id: 'ordenar-por-color', label: 'Ordenar por color', parent: 'ordenar', category: 'ordenar',
    forms: [
      'ordenar por color', 'ordenar por color de relleno',
      'ordenar por color de celda', 'por color', 'sort by color',
      'color de relleno primero', 'las celdas con color primero',
      'ordenar segun color',
    ],
  },
  {
    id: 'ordenar-izquierda-derecha', label: 'Ordenar de izquierda a derecha', parent: 'ordenar', category: 'ordenar',
    forms: [
      'de izquierda a derecha', 'izquierda a derecha', 'ordenar por filas',
      'orden horizontal', 'horizontal', 'left to right',
      'ordenar filas en horizontal', 'orientacion de la ordenacion',
    ],
  },
  {
    id: 'ordenar-formula', label: 'Ordenar con fórmulas', parent: 'ordenar', category: 'ordenar',
    forms: [
      'ordenar con formulas', 'formula para ordenar', 'funcion ordenar',
      'funcion sort', 'ordenar sin macro', 'sort formula',
      'ordenar automatico', 'formula sort', 'ordenar dinamicamente',
    ],
  },
  {
    id: 'filtrar', label: 'Filtrar datos', parent: '', category: 'ordenar',
    forms: [
      'filtrar', 'filtrar datos', 'filtro', 'filtros', 'autofiltro',
      'filter', 'filtering', 'ver solo algunas filas', 'ocultar filas',
      'filtrar tabla', 'filtrar por valor', 'aplicar un filtro',
      'quitar el filtro',
    ],
  },
  {
    id: 'quitar-duplicados', label: 'Quitar duplicados', parent: '', category: 'ordenar',
    forms: [
      'quitar duplicados', 'eliminar duplicados', 'quitar repetidos',
      'eliminar repetidos', 'valores repetidos', 'datos repetidos',
      'duplicados', 'remove duplicates', 'quitar datos repetidos',
      'borrar duplicados', 'repetidos',
    ],
  },
  {
    id: 'filtrar-autofiltro', label: 'Autofiltro', parent: 'filtrar', category: 'ordenar',
    forms: [
      'autofiltro', 'botones de filtro', 'flecha de filtro', 'filtro por columna',
      'filtrar una tabla', 'filtro de tabla', 'datos filtro', 'poner filtro',
      'activar filtro', 'quitar el filtro', 'filtro de excel', 'auto filter',
      'mostrar solo los que', 'ocultar filas que no', 'filtrar por valor',
    ],
  },
  {
    id: 'filtrar-condiciones', label: 'Filtros de texto y número', parent: 'filtrar', category: 'ordenar',
    forms: [
      'empieza con', 'termina con', 'no contiene',
      'filtro personalizado', 'custom filter', 'filtro de texto', 'filtro de numero',
      'filtrar por condicion', 'filtro mayor que', 'filtro menor que',
      'filtrar mayores a', 'filtrar menores a', 'filtrar que empiecen con',
      'filtrar que contengan', 'filtro numerico', 'filtro por texto',
      'filtrar por rango', 'entre dos valores', 'celdas vacias', 'que no esten vacias',
    ],
  },
  {
    id: 'filtrar-varios-criterios', label: 'Filtrar por varios criterios', parent: 'filtrar', category: 'ordenar',
    forms: [
      'filtrar por varios criterios', 'dos filtros a la vez', 'varios filtros',
      'filtro combinado', 'filtrar por dos columnas', 'filtrar por varias columnas',
      'filtrar con dos condiciones', 'combinar filtros', 'filter multiple columns',
      'filtrar que cumplan dos condiciones',
    ],
  },
  {
    id: 'filtrar-formula', label: 'Filtrar con fórmulas', parent: 'filtrar', category: 'ordenar',
    forms: [
      'funcion filtrar', 'filtrar con formula', 'formula para filtrar',
      'filter formula', 'funcion filter', 'filtrar sin ocultar filas',
      'filtrar y copiar a otro lado', 'extraer los que cumplen', 'filtrar dinamicamente',
      'matriz de filtro', 'lista con los que',
    ],
  },
  // fórmulas
  {
    id: 'formula', label: 'Fórmulas y funciones', parent: '', category: 'formulas',
    forms: [
      'formula', 'formulas', 'funcion', 'funciones', 'barra de formulas',
      'empezar con igual', 'signo igual', 'que es una formula',
      'crear una formula', 'function', 'formula basica', 'insertar funcion',
    ],
  },
  {
    id: 'operadores', label: 'Operadores', parent: 'formula', category: 'formulas',
    forms: [
      'operadores', 'operador', 'operadores aritmeticos', 'multiplicar',
      'dividir', 'potencia', 'elevar al cuadrado', 'mayor que', 'menor que',
      'igual que', 'diferente de', 'operadores de comparacion',
      'orden de las operaciones', 'parentesis en formulas',
      'simbolos de operacion',
    ],
  },
  {
    id: 'suma', label: 'SUMA', parent: 'formula', category: 'formulas',
    forms: [
      'suma', 'sumar', 'funcion suma', 'autosuma', 'sum', 'sumar columnas',
      'sumar celdas', 'sumar un rango', 'calcular el total', 'total',
      'sumar todo', 'sumar numeros',
    ],
  },
  {
    id: 'promedio', label: 'PROMEDIO', parent: 'formula', category: 'formulas',
    forms: [
      'promedio', 'sacar promedio', 'calcular promedio', 'media',
      'media aritmetica', 'average', 'mean', 'promedio de un rango',
    ],
  },
  {
    id: 'max-min', label: 'MAX y MIN', parent: 'formula', category: 'formulas',
    forms: [
      'max', 'min', 'maximo', 'minimo', 'maximo y minimo', 'valor mas alto',
      'valor mas bajo', 'el numero mas grande', 'el numero mas chico',
      'mayor valor', 'menor valor', 'large', 'small',
    ],
  },
  {
    id: 'si', label: 'Función SI', parent: 'formula', category: 'formulas',
    forms: [
      'funcion si', 'formula si', 'condicional', 'condicional si',
      'si condicional', 'if function', 'si se cumple', 'si es verdadero',
      'si falso', 'valor si verdadero', 'si', 'if',
    ],
  },
  {
    id: 'si-anidado', label: 'SI anidado', parent: 'si', category: 'formulas',
    forms: [
      'si anidado', 'si anidados', 'anidar si', 'varios si', 'si dentro de si',
      'si dentro de otro si', 'nested if', 'si con varias salidas',
      'mas de un si',
    ],
  },
  {
    id: 'y-o', label: 'Funciones Y y O', parent: 'formula', category: 'formulas',
    forms: [
      'funcion y', 'funcion o', 'funciones y y o', 'y y o', 'and', 'or',
      'cumple las dos condiciones', 'cumple cualquiera de las dos',
      'y junto con o', 'operadores logicos',
    ],
  },
  {
    id: 'si-conjunto', label: 'SI con varias condiciones', parent: 'si', category: 'formulas',
    forms: [
      'si conjunto', 'si con varias condiciones', 'si con dos condiciones',
      'si con y', 'si con o', 'si y o juntos', 'si doble condicion',
      'condicion doble en si',
    ],
  },
  {
    id: 'contar-si', label: 'CONTAR.SI', parent: 'formula', category: 'formulas',
    forms: [
      'contar si', 'contarsi', 'contar.si', 'countif',
      'contar celdas que cumplen', 'contar segun condicion',
      'cuantas veces aparece', 'contar coincidencias', 'contar los que son',
      'cuantos hay de', 'contar con una condicion',
    ],
  },
  {
    id: 'sumar-si', label: 'SUMAR.SI', parent: 'formula', category: 'formulas',
    forms: [
      'sumar si', 'sumarsi', 'sumar.si', 'sumif', 'suma condicional',
      'sumar segun condicion', 'sumar solo los que', 'sumar con una condicion',
      'sumar cuando cumple', 'suma con condicion',
    ],
  },
  {
    id: 'condiciones-multiples', label: 'Varias condiciones', parent: 'formula', category: 'formulas',
    forms: [
      'condiciones multiples', 'varias condiciones', 'dos condiciones',
      'dos condiciones o mas', 'mas de una condicion',
      'varias condiciones a la vez', 'sumar.si.conjunto', 'sumarsiconjunto',
      'sumar si conjunto', 'sumifs', 'contar.si.conjunto', 'contarsiconjunto',
      'contar si conjunto', 'countifs', 'sumar con varias condiciones',
      'contar con varias condiciones', 'condicion y condicion',
    ],
  },
  {
    id: 'buscar-datos', label: 'Buscar datos entre tablas', parent: 'formula', category: 'formulas',
    forms: [
      'buscar datos', 'buscar entre tablas', 'cruzar datos', 'cruzar tablas',
      'relacionar tablas', 'traer informacion de otra tabla',
      'buscar en otra hoja', 'lookup', 'buscar coincidencias',
      'unir dos tablas', 'traer datos',
    ],
  },
  {
    id: 'buscarv', label: 'BUSCARV', parent: 'buscar-datos', category: 'formulas',
    forms: [
      'buscarv', 'buscar v', 'buscar vertical', 'vlookup', 'buscar un valor',
      'buscar un dato', 'buscar en otra tabla', 'traer dato de otra tabla',
      'traer un dato', 'coincidencia exacta', 'exact match',
      'buscar por clave', 'buscar en una tabla', 'buscarv exacto',
    ],
  },
  {
    id: 'buscarx', label: 'BUSCARX', parent: 'buscar-datos', category: 'formulas',
    forms: [
      'buscarx', 'buscar x', 'xlookup', 'buscarx moderno',
      'alternativa a buscarv', 'buscar en cualquier columna',
      'buscar en horizontal y vertical',
    ],
  },
  {
    id: 'indice-coincidir', label: 'INDICE y COINCIDIR', parent: 'buscar-datos', category: 'formulas',
    forms: [
      'indice', 'coincidir', 'indice y coincidir', 'indice coincidir',
      'combinar indice y coincidir', 'index', 'match', 'index match',
      'buscar con indice', 'funciones indice y coincidir',
    ],
  },
  {
    id: 'errores', label: 'Errores de Excel', parent: 'formula', category: 'formulas',
    forms: [
      'errores', 'error', 'sale error', 'me sale error',
      'la formula da error', 'codigo de error', 'signos de error',
      'formula no funciona', 'no disponible', 'no encuentra el valor',
      'error en buscarv', '#n/d', '#div/0', '#nombre?', '#valor!', '#ref!',
      'errnd', 'errdivcero', 'errnombre', 'errvalor', 'errref',
      'error de formula',
    ],
  },
  {
    id: 'si-error', label: 'SI.ERROR', parent: 'formula', category: 'formulas',
    forms: [
      'si.error', 'si error', 'sierror', 'iferror', 'ocultar errores',
      'ocultar el error', 'que no aparezca error', 'reemplazar error por',
      'reemplazar el error', 'evitar errores', 'en vez de error',
      'poner guion en vez del error', 'dejar la celda vacia si da error',
      'si da error pon', 'sierror con texto',
    ],
  },
  // texto y fechas
  {
    id: 'funciones-texto', label: 'Funciones de texto', parent: '', category: 'texto-fechas',
    forms: [
      'funciones de texto', 'texto', 'manejar texto', 'limpiar texto',
      'mayusculas', 'convertir a mayusculas', 'minusculas',
      'convertir a minusculas', 'nombres en mayuscula', 'upper', 'lower',
      'proper', 'nompropio', 'primera letra mayuscula', 'largo de un texto',
      'len', 'contar letras', 'espacios', 'quitar espacios',
      'espacios de mas', 'funcion espacios', 'quitar los espacios',
    ],
  },
  {
    id: 'extraer-texto', label: 'Extraer texto', parent: '', category: 'texto-fechas',
    forms: [
      'extraer texto', 'extraer', 'sacar parte del texto', 'separar texto',
      'extraer la primera palabra', 'extraer la ultima palabra', 'cortar texto',
      'parte de un texto', 'extraer numeros de un texto', 'izquierda',
      'derecha', 'extrae', 'left', 'right', 'mid', 'extraer iniciales',
      'subcadena',
    ],
  },
  {
    id: 'concatenar', label: 'Concatenar', parent: '', category: 'texto-fechas',
    forms: [
      'concatenar', 'concatenar texto', 'unir texto', 'juntar texto',
      'juntar celdas de texto', 'combinar texto', 'concatenate', 'concat',
      'unircadenas', 'textjoin', 'unir nombre y apellido', 'pegar dos textos',
      'unir celdas con texto',
    ],
  },
  {
    id: 'funciones-fecha', label: 'Funciones de fecha', parent: '', category: 'texto-fechas',
    forms: [
      'funciones de fecha', 'fechas', 'fecha', 'trabajar con fechas', 'hoy',
      'fecha de hoy', 'ahora', 'today', 'now', 'dia de la semana de una fecha',
      'numero de mes', 'nombre del mes', 'calcular edad',
      'diferencia entre fechas', 'dias entre dos fechas',
      'sumar dias a una fecha', 'sumar meses', 'date',
    ],
  },
  // gráficas
  {
    id: 'grafica', label: 'Gráficas', parent: '', category: 'graficas',
    forms: [
      'grafica', 'graficas', 'grafico', 'graficos', 'chart', 'charts',
      'hacer una grafica', 'crear un grafico', 'insertar grafico', 'insertar un grafico',
      'graficar', 'graficar datos', 'visualizar datos', 'representar datos',
      'como hacer una grafica', 'poner una grafica', 'agregar grafico',
      'grafica en excel', 'grafico de excel', 'graficas de excel', 'plot',
    ],
  },
  {
    id: 'grafica-columnas', label: 'Gráfica de columnas', parent: 'grafica', category: 'graficas',
    forms: [
      'columnas', 'grafica de columnas', 'columnas agrupadas', 'grafica de barras',
      'barras', 'grafica de barras verticales', 'column chart', 'bar chart',
      'grafica de columnas comparando', 'barras comparativas', 'comparar dos periodos con barras',
      'columnas por mes', 'barras por mes', 'clustered',
    ],
  },
  {
    id: 'grafica-linea', label: 'Gráfica de línea', parent: 'grafica', category: 'graficas',
    forms: [
      'linea', 'lineas', 'grafica de linea', 'grafica de lineas', 'line chart',
      'tendencia', 'grafica de tendencia', 'evolucion', 'evolucion mensual',
      'serie de tiempo', 'serie temporal', 'comportamiento a lo largo del tiempo',
    ],
  },
  {
    id: 'grafica-circular', label: 'Gráfica circular', parent: 'grafica', category: 'graficas',
    forms: [
      'circular', 'grafica circular', 'pastel', 'grafica de pastel', 'pie',
      'pie chart', 'torta', 'grafica de torta', 'dona', 'grafica de dona',
      'porcentajes de un total', 'participacion', 'proporcion', 'composicion',
      'reparto', 'que porcentaje representa cada',
    ],
  },
  {
    id: 'grafica-eje-secundario', label: 'Eje secundario', parent: 'grafica', category: 'graficas',
    forms: [
      'eje secundario', 'segundo eje', 'dos ejes', 'varios ejes', 'eje derecho',
      'secondary axis', 'grafica combinada', 'grafica de dos ejes', 'combinar columna y linea',
      'columna y linea', 'combo chart', 'grafico combo', 'dos escalas',
      'escala distinta', 'porcentaje y cantidad en la misma grafica',
    ],
  },
  {
    id: 'grafica-series', label: 'Series y categorías', parent: 'grafica', category: 'graficas',
    forms: [
      'series', 'serie', 'categorias', 'categoria', 'leyenda', 'dos series',
      'varias series', 'comparar dos anos', 'colores por serie',
      'un color por ano', 'cambiar el color de las barras',
      'series en filas', 'series en columnas', 'elegir los datos del grafico',
      'rango del grafico', 'que es una serie',
    ],
  },
  // macros y VBA
  {
    id: 'macro', label: 'Macros y VBA', parent: '', category: 'macros',
    forms: [
      'macro', 'macros', 'vba', 'visual basic', 'automatizar',
      'automatizar tareas', 'automatizacion', 'programar en excel', 'codigo',
      'macro de excel', 'escribir macros',
    ],
  },
  {
    id: 'grabar-macro', label: 'Grabar macros', parent: 'macro', category: 'macros',
    forms: [
      'grabar macro', 'grabar una macro', 'grabadora de macros',
      'record macro', 'grabar macros', 'macro sin escribir codigo',
      'grabacion de una macro',
    ],
  },
  {
    id: 'vba-editor', label: 'Editor de VBA', parent: 'macro', category: 'macros',
    forms: [
      'editor de vba', 'editor de visual basic', 'vbe',
      'abrir el editor de vba', 'alt f11', 'insertar un modulo', 'modulo',
      'vba editor', 'editor de codigo', 'donde se escribe el codigo',
    ],
  },
  {
    id: 'vba-celdas', label: 'Celdas y rangos en VBA', parent: 'macro', category: 'macros',
    forms: [
      'celdas en vba', 'rangos en vba', 'range', 'cells', 'range en vba',
      'cells en vba', 'value en vba', 'offset en vba', 'resize en vba',
      'modificar una celda con macro', 'escribir en una celda con macro',
      'seleccionar un rango con macro', 'activecell',
    ],
  },
  {
    id: 'vba-variables', label: 'Variables en VBA', parent: 'macro', category: 'macros',
    forms: [
      'variables', 'variable', 'declarar variables', 'declarar una variable',
      'dim', 'tipos de datos en vba', 'option explicit', 'integer',
      'variant', 'variables en vba', 'constantes en vba', 'const',
    ],
  },
  {
    id: 'vba-bucle-for', label: 'Bucles For en VBA', parent: 'macro', category: 'macros',
    forms: [
      'bucle', 'bucles', 'bucle for', 'for next', 'for i', 'loop', 'ciclo',
      'ciclos', 'repetir codigo', 'repetir', 'recorrer filas',
      'recorrer celdas', 'recorrer todas las filas', 'iterar',
      'repetir varias veces', 'bucles en vba', 'vba loop', 'for loop',
    ],
  },
  {
    id: 'vba-for-each', label: 'For Each en VBA', parent: 'macro', category: 'macros',
    forms: [
      'for each', 'for each celda', 'for each hoja', 'por cada',
      'por cada celda', 'por cada hoja', 'recorrer un rango celda por celda',
      'recorrer las hojas', 'for each en vba',
    ],
  },
  {
    id: 'vba-if', label: 'If en VBA', parent: 'macro', category: 'macros',
    forms: [
      'if en vba', 'si en vba', 'condicional en vba', 'if then',
      'if then else', 'elseif', 'end if', 'decision en vba',
      'if en una macro', 'tomar decisiones en vba',
    ],
  },
  {
    id: 'vba-do-while', label: 'Do While y Do Until', parent: 'macro', category: 'macros',
    forms: [
      'do while', 'do until', 'do loop', 'loop while', 'loop until',
      'mientras', 'repetir mientras', 'hasta que se cumpla',
      'do while en vba', 'bucle mientras',
    ],
  },
  {
    id: 'vba-ultima-fila', label: 'Última fila con datos', parent: 'macro', category: 'macros',
    forms: [
      'ultima fila', 'ultima fila con datos', 'ultima celda con datos',
      'ultima celda', 'end xlup', 'xlup', 'hasta la ultima fila', 'last row',
      'detectar la ultima fila', 'encontrar la ultima fila',
      'saber donde terminan los datos', 'filas con datos',
    ],
  },
  {
    id: 'vba-color', label: 'Colores en VBA', parent: 'macro', category: 'macros',
    forms: [
      'colorear', 'colorear celdas', 'colorear filas', 'color de celda',
      'poner color', 'cambiar color con macro', 'resaltar', 'relleno',
      'interior', 'interior color', 'colorindex', 'rgb',
      'pintar celdas con macro', 'dar color con macro', 'highlight',
      'pintar filas',
    ],
  },
  {
    id: 'vba-ordenar', label: 'Ordenar con VBA', parent: 'macro', category: 'macros',
    forms: [
      'ordenar con macro', 'ordenar con vba', 'macro que ordene',
      'sort en vba', 'vba sort', 'ordenar una tabla con macro',
      'clasificar con macro', 'ordenar datos con codigo',
    ],
  },
  {
    id: 'vba-otra-hoja', label: 'Otras hojas en VBA', parent: 'macro', category: 'macros',
    forms: [
      'otra hoja', 'otras hojas', 'worksheets', 'sheets',
      'trabajar con otra hoja', 'escribir en otra hoja', 'otro libro',
      'workbook', 'activar una hoja', 'seleccionar hoja con macro',
      'entre hojas', 'hoja diferente',
    ],
  },
  {
    id: 'vba-botones', label: 'Botones y formas', parent: 'macro', category: 'macros',
    forms: [
      'boton', 'botones', 'asignar macro a un boton', 'insertar un boton',
      'crear un boton', 'button', 'formas', 'forma', 'control de formulario',
      'ejecutar macro con boton', 'boton de macro',
    ],
  },
  {
    id: 'vba-worksheetfunction', label: 'WorksheetFunction', parent: 'macro', category: 'macros',
    forms: [
      'worksheetfunction', 'application worksheetfunction',
      'worksheet function', 'usar funciones de excel en vba',
      'funciones de hoja en vba', 'worksheetfunction sum',
      'llamar funciones desde vba',
    ],
  },
  {
    id: 'vba-inputbox-msgbox', label: 'InputBox y MsgBox', parent: 'macro', category: 'macros',
    forms: [
      'msgbox', 'inputbox', 'message box', 'input box', 'cuadro de mensaje',
      'mostrar un mensaje', 'pedir un dato', 'preguntar al usuario',
      'ventana emergente', 'mensaje en pantalla', 'alerta con macro',
    ],
  },
  {
    id: 'vba-depurador', label: 'Depurador de VBA', parent: 'macro', category: 'macros',
    forms: [
      'depurar', 'depurador', 'debug', 'debug print', 'punto de interrupcion',
      'breakpoint', 'ejecutar paso a paso', 'paso a paso en vba', 'f8',
      'ventana inmediato', 'la macro no funciona', 'error en la macro',
      'encontrar el error del codigo', 'revisar el codigo paso a paso',
    ],
  },
];

/**
 * Familias de conceptos que se explican entre sí: la relación es simétrica
 * dentro de cada familia (puerto de `relatedPairs`).
 */
export const relatedPairs: string[][] = [
  ['buscarv', 'buscarx', 'indice-coincidir'],
  ['contar-si', 'sumar-si', 'condiciones-multiples'],
  ['ordenar-formula', 'ordenar'],
  ['errores', 'si-error', 'buscarv'],
  ['formato-numeros', 'formato-celdas'],
  ['vba-bucle-for', 'vba-for-each', 'vba-do-while'],
  ['grafica-columnas', 'grafica-linea', 'grafica-circular', 'grafica-eje-secundario'],
  ['ordenar-formula', 'filtrar-formula'],
  ['filtrar-autofiltro', 'filtrar-varios-criterios', 'filtrar-condiciones'],
];

/**
 * Nombre visible en español de cada token canónico de función; sirve para las
 * sugerencias («Quizás quisiste decir «BUSCARV»») y para los códigos de error
 * (#N/D, #DIV/0!…). Puerto de `functionDisplay`.
 */
export const functionDisplay: Record<string, string> = {
  buscarv: 'BUSCARV', buscarx: 'BUSCARX', indice: 'INDICE',
  coincidir: 'COINCIDIR', sumarsi: 'SUMAR.SI', contarsi: 'CONTAR.SI',
  sumarsiconjunto: 'SUMAR.SI.CONJUNTO', contarsiconjunto: 'CONTAR.SI.CONJUNTO',
  sierror: 'SI.ERROR', espacios: 'ESPACIOS', izquierda: 'IZQUIERDA',
  derecha: 'DERECHA', extrae: 'EXTRAE', concatenar: 'CONCATENAR',
  unircadenas: 'UNIRCADENAS', contar: 'CONTAR', contara: 'CONTARA',
  hoy: 'HOY', ahora: 'AHORA', mayusc: 'MAYUSC', minusc: 'MINUSC',
  nompropio: 'NOMPROPIO', redondear: 'REDONDEAR', filtrar: 'FILTRAR',
  unicos: 'UNICOS', ordenarpor: 'ORDENARPOR', promedio: 'PROMEDIO',
  errnd: '#N/D', errdivcero: '#DIV/0!', errnombre: '#¿NOMBRE?',
  errvalor: '#¡VALOR!', errref: '#REF!',
};

/**
 * Formas ambiguas con peso reducido: pueden significar dos cosas o ser
 * palabras demasiado comunes. Puerto de `lowWeightForms`.
 */
export const lowWeightForms: Record<string, number> = {
  si: 0.3, // «si» es palabra española antes que la función SI
  if: 0.4,
  alfabetico: 0.5,
  texto: 0.5,
  relleno: 0.5,
  resaltar: 0.5,
  'color de celda': 0.6,
  codigo: 0.4,
  'luego por': 0.5,
  repetidos: 0.6,
  'primero por': 0.6,
  interior: 0.5,
  rgb: 0.5,
  media: 0.6,
  total: 0.6,
  forma: 0.5,
  modulo: 0.6,
  range: 0.5,
  cells: 0.5,
  date: 0.5,
  hoy: 0.7,
  ahora: 0.6,
  error: 0.8,
  'titulo de columna': 0.8,
};

// ---------------------------------------------------------------- derivados

export const conceptDefById: Map<string, ConceptDef> = new Map(
  conceptDefs.map(c => [c.id, c]),
);

/** Hijos directos de cada concepto, en el orden del léxico. */
export const childrenOfMap: Map<string, string[]> = (() => {
  const map = new Map<string, string[]>();
  for (const c of conceptDefs) {
    if (c.parent === '') continue;
    const list = map.get(c.parent);
    if (list) list.push(c.id);
    else map.set(c.parent, [c.id]);
  }
  return map;
})();

/** Relacionados de cada concepto (simétricos dentro de cada familia). */
export const relatedOfMap: Map<string, string[]> = (() => {
  const map = new Map<string, string[]>();
  for (const pair of relatedPairs) {
    for (const a of pair) {
      for (const b of pair) {
        if (a === b) continue;
        const list = map.get(a);
        if (list) list.push(b);
        else map.set(a, [b]);
      }
    }
  }
  return map;
})();
