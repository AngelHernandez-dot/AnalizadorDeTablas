package analizadordetablas;
import java.io.*;
import java.util.*;
import java.util.function.BiFunction;
import org.apache.poi.ss.usermodel.*;
import org.apache.poi.xssf.usermodel.XSSFWorkbook;

public class AnalizadorDeTablas {
    
    public static void main(String[] args) {
        //nombre del archivo que se va analizar
        String archivo = "Simulacion U2-E1.xlsx";

        //aqui es para abrir y leer el archivo de forma segura
        try (FileInputStream entrada = new FileInputStream(archivo);
             Workbook libro = new XSSFWorkbook(entrada)) {

            //crea objeto para procesar la hoja de datos
            HojaDatos datos = new HojaDatos(libro.getSheetAt(0));
            datos.procesar(); //extrae la info como la frecuencia

            //crea objetos para realizar los calculosñ
            TablaEstadistica tabla = new TablaEstadistica(datos.getFrecuencias(), datos.getCategorias());

            //imprime tabla de frecuencias observadas
            tabla.imprimirObservadas();
            //imprime tabla de frecuencias esperadas
            tabla.imprimirEsperadas();
            //imprime tabla de chi-cuadrado
            tabla.imprimirChiCuadrado();

        } catch (IOException e) {
            //mensaje por si el archivo no se puede leer
            System.err.println("Error al leer el archivo:");
            e.printStackTrace();
        }
    }
}

    class HojaDatos {
        private final Sheet hoja; //es la hoja de Excel
        private final Map<String, Map<String, Integer>> frecuencias = new LinkedHashMap<>(); // Frecuencias por grupo y categoría
        private final Set<String> categorias = new LinkedHashSet<>(); //las categorias

    public HojaDatos(Sheet hoja) {
        this.hoja = hoja;
    }

    //procesa la hoja de Excel y llena la tabla con los datos
    public void procesar() {
        DataFormatter formato = new DataFormatter(); //para leer valores como texto

        //itera desde la segunda fila
        for (int i = 1; i < hoja.getPhysicalNumberOfRows(); i++) {
            Row fila = hoja.getRow(i);
            if (fila == null) continue;

            //lee los valores de la fila como la edad o el genero
            String grupo = formato.formatCellValue(fila.getCell(0));     
            String categoria = formato.formatCellValue(fila.getCell(1)); 

            categorias.add(categoria); //registrar categoría si no existe
            frecuencias.computeIfAbsent(grupo, k -> new LinkedHashMap<>()); //inicializar grupo si no existe

            //hace crecer el conteo para esa combinacion grupo categoría
            Map<String, Integer> filaGrupo = frecuencias.get(grupo);
            filaGrupo.put(categoria, filaGrupo.getOrDefault(categoria, 0) + 1);
        }
    }

    //devuelve el mapa de frecuencias observadas
    public Map<String, Map<String, Integer>> getFrecuencias() {
        return frecuencias;
    }

    //devuelve el conjunto de categorías unicas
    public Set<String> getCategorias() {
        return categorias;
    }
}

    class TablaEstadistica {
        private final Map<String, Map<String, Integer>> observadas; //frecuencias observadas
        private final Set<String> categorias; //categorias unicas

    public TablaEstadistica(Map<String, Map<String, Integer>> observadas, Set<String> categorias) {
        this.observadas = observadas;
        this.categorias = categorias;
    }

    //imprime la tabla de frecuencias observadas
    public void imprimirObservadas() {
        System.out.println("\nFrecuencias observadas:");
        imprimirTabla((grupo, cat) -> (double) observadas.get(grupo).getOrDefault(cat, 0));
    }

    //imprime la tabla de frecuencias esperadas bajo independencia
    public void imprimirEsperadas() {
        System.out.println("\nFrecuencias esperadas:");
        Map<String, Integer> totalesFila = calcularTotalesFila();
        Map<String, Integer> totalesColumna = calcularTotalesColumna();
        int total = totalesFila.values().stream().mapToInt(Integer::intValue).sum();

        //formula: (total fila * total columna) / total general
        imprimirTabla((grupo, cat) -> {
            double esperado = (double) totalesFila.get(grupo) * totalesColumna.get(cat) / total;
            return esperado;
        });
    }

    //imprime la tabla de contribuciones a chi-cuadrado
    public void imprimirChiCuadrado() {
        System.out.println("\nContribuciones chi-cuadrado:");
        Map<String, Integer> totalesFila = calcularTotalesFila();
        Map<String, Integer> totalesColumna = calcularTotalesColumna();
        int total = totalesFila.values().stream().mapToInt(Integer::intValue).sum();

        // Fórmula: (O - E)^2 / E
        imprimirTabla((grupo, cat) -> {
            int observado = observadas.get(grupo).getOrDefault(cat, 0);
            double esperado = (double) totalesFila.get(grupo) * totalesColumna.get(cat) / total;
            return Math.pow(observado - esperado, 2) / esperado;
        });
    }

    //calcula totales por fila grupo
    private Map<String, Integer> calcularTotalesFila() {
        Map<String, Integer> totales = new LinkedHashMap<>();
        for (String grupo : observadas.keySet()) {
            int suma = observadas.get(grupo).values().stream().mapToInt(Integer::intValue).sum();
            totales.put(grupo, suma);
        }
        return totales;
    }

    //calcula totales por columna
    private Map<String, Integer> calcularTotalesColumna() {
        Map<String, Integer> totales = new LinkedHashMap<>();
        for (String cat : categorias) {
            int suma = 0;
            for (Map<String, Integer> fila : observadas.values()) {
                suma += fila.getOrDefault(cat, 0);
            }
            totales.put(cat, suma);
        }
        return totales;
    }

    //imprime cualquier tabla generada por una funcion lambda que calcule el valor de cada celda
    private void imprimirTabla(BiFunction<String, String, Double> valorCelda) {
        //encabezado
        System.out.printf("%-15s", "");
        for (String cat : categorias) System.out.printf("%-12s", cat);
        System.out.printf("%-12s\n", "Total");

        double totalGeneral = 0;
        Map<String, Double> sumaColumna = new LinkedHashMap<>();
        for (String cat : categorias) sumaColumna.put(cat, 0.0);

        //filas
        for (String grupo : observadas.keySet()) {
            System.out.printf("%-15s", grupo);
            double sumaFila = 0;
            for (String cat : categorias) {
                double valor = valorCelda.apply(grupo, cat);
                System.out.printf("%-12.2f", valor);
                sumaFila += valor;
                sumaColumna.put(cat, sumaColumna.get(cat) + valor);
            }
            System.out.printf("%-12.2f\n", sumaFila);
            totalGeneral += sumaFila;
        }

        //totales por columna
        System.out.printf("%-15s", "Total");
        for (String cat : categorias) System.out.printf("%-12.2f", sumaColumna.get(cat));
        System.out.printf("%-12.2f\n", totalGeneral);
    }
}