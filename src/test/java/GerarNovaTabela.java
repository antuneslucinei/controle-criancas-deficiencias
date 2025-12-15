
import org.apache.poi.ss.usermodel.*;
import org.apache.poi.xssf.usermodel.XSSFWorkbook;

import java.io.FileInputStream;
import java.io.FileOutputStream;
import java.io.IOException;
import java.util.ArrayList;
import java.util.List;

public class GerarNovaTabela {
    public static void main(String[] args) {
        String excelFilePath = "BANCO DE DADOS 2024 MATRÍCULA CADASTRO ESTUDANTES INFOREDE.xlsx";
        String outputFilePath = "criancas_com_deficiencia.xlsx";

        // Verificar se o arquivo de entrada está em uso
        if (isFileInUse(excelFilePath)) {
            System.out.println(
                    "O arquivo de banco de dados está em uso por outro processo. Por favor, feche-o e tente novamente.");
            return;
        }

        // Verificar se o arquivo de saída está em uso
        if (isFileInUse(outputFilePath)) {
            System.out.println(
                    "O arquivo crianças com deficiências já aberto. \nPor favor, feche-o e tente novamente para atualizar.");
            return;
        }

        try {
            try (FileInputStream inputStream = new FileInputStream(excelFilePath)) {
                Workbook workbook = WorkbookFactory.create(inputStream);

                Sheet sheet = workbook.getSheetAt(0);
                List<Crianca> criancasComDeficiencia = new ArrayList<>();

                for (Row row : sheet) {
                    if (row.getRowNum() == 0) {
                        continue; // Ignorar a linha de cabeçalho
                    }

                    Cell possuiDeficienciaCell = row.getCell(16);
                    if (possuiDeficienciaCell == null) {
                        continue; // Ignorar linhas com células nulas
                    }

                    String possuiDeficiencia = possuiDeficienciaCell.getStringCellValue();
                    // Verificar se a criança possui deficiência
                    if ("SIM".equalsIgnoreCase(possuiDeficiencia) ||
                            "OBSERVAÇÃO DA PROFESSORA".equalsIgnoreCase(possuiDeficiencia) ||
                            "INVESTIGAÇÃO".equalsIgnoreCase(possuiDeficiencia)) {
                        Crianca crianca = new Crianca();
                        // Preencher dados da criança
                        preencherDadosCrianca(crianca, row);
                        criancasComDeficiencia.add(crianca);
                    }
                }

                try (Workbook novoWorkbook = new XSSFWorkbook()) {
                    Sheet sheetNova = novoWorkbook.createSheet("Crianças com Deficiência");

                    int rowNum = 0;
                    criarCabecalho(sheetNova.createRow(rowNum++));
                    for (Crianca crianca : criancasComDeficiencia) {
                        preencherLinha(sheetNova.createRow(rowNum++), crianca);
                    }

                    try (FileOutputStream outputStream = new FileOutputStream(outputFilePath)) {
                        novoWorkbook.write(outputStream);
                    }
                } catch (IOException ex) {
                    ex.printStackTrace();
                }

                workbook.close(); // Fechar o workbook explicitamente
                System.out.println("Sua nova tabela foi gerada com sucesso!");
            }
        } catch (IOException ex) {
            ex.printStackTrace();
        }
    }

    private static void preencherDadosCrianca(Crianca crianca, Row row) {
        crianca.nome = getStringValue(row.getCell(8));
        crianca.dataNascimento = getStringValue(row.getCell(10)); // Ajuste para tratar data como string
        crianca.turno = getStringValue(row.getCell(62));
        crianca.turmaCodigo = getStringValue(row.getCell(3));
        crianca.anoEscolaridade = getStringValue(row.getCell(5));
        crianca.referenciaProf = getStringValue(row.getCell(59));
        crianca.possuiDeficiencia = getStringValue(row.getCell(16));
        crianca.descricaoDeficiencia = getStringValue(row.getCell(49));
        crianca.cidDeficiencia = getStringValue(row.getCell(50));
        crianca.entregouLaudo = getStringValue(row.getCell(51));
        crianca.monitora = getStringValue(row.getCell(73)); // Coluna MONITORA
        crianca.atendimento = getStringValue(row.getCell(74)); // Coluna ATENDIMENTO
    }

    private static String getStringValue(Cell cell) {
        return (cell != null) ? cell.toString() : "";
    }

    private static void criarCabecalho(Row row) {
        String[] headers = { "Nome", "Data Nascimento", "Turno (Descricao)", "Turma (Codigo)", "Ano Escolaridade",
                "Referencia (Prof)", "Possui Deficiencia", "Descricao Deficiencia", "Cid Deficiencia",
                "Entregou Laudo", "Monitora", "Atendimento" };
        for (int i = 0; i < headers.length; i++) {
            row.createCell(i).setCellValue(headers[i]);
        }
    }

    private static void preencherLinha(Row row, Crianca crianca) {
        row.createCell(0).setCellValue(crianca.nome);
        row.createCell(1).setCellValue(crianca.dataNascimento);
        row.createCell(2).setCellValue(crianca.turno);
        row.createCell(3).setCellValue(crianca.turmaCodigo);
        row.createCell(4).setCellValue(crianca.anoEscolaridade);
        row.createCell(5).setCellValue(crianca.referenciaProf);
        row.createCell(6).setCellValue(crianca.possuiDeficiencia);
        row.createCell(7).setCellValue(crianca.descricaoDeficiencia);
        row.createCell(8).setCellValue(crianca.cidDeficiencia);
        row.createCell(9).setCellValue(crianca.entregouLaudo);
        row.createCell(10).setCellValue(crianca.monitora);
        row.createCell(11).setCellValue(crianca.atendimento);
    }

    // Verifica se o arquivo está em uso por outro processo
    private static boolean isFileInUse(String filePath) {
        java.io.File file = new java.io.File(filePath);
        return file.exists() && !file.renameTo(file);
    }
}
