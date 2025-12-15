package com.faculdadetrabalho;

import org.apache.poi.ss.usermodel.*;
import org.apache.poi.xssf.usermodel.XSSFWorkbook;

import java.io.FileInputStream;
import java.io.FileOutputStream;
import java.io.IOException;
import java.util.ArrayList;
import java.util.List;
import java.util.Scanner;

public class GerarNovaTabela {
    private static FormulaEvaluator formulaEvaluator;

    public static void main(String[] args) {
        String excelFilePath = "BANCO DE DADOS 2024 MATRÍCULA CADASTRO ESTUDANTES INFOREDE.xlsx";
        String monitorasFilePath = "Lista Servidores CEMEI VALE DAS ORQUIDEAS 2024 - COMPLETO.xlsx";
        String outputFilePath = "criancas_com_deficiencia.xlsx";

        if (isFileInUse(excelFilePath)) {
            System.out.println(
                    "O arquivo de banco de dados está em uso por outro processo. Por favor, feche-o e tente novamente.");
            return;
        }

        if (isFileInUse(outputFilePath)) {
            System.out.println(
                    "O arquivo crianças com deficiências já está aberto. \nPor favor, feche-o e tente novamente para atualizar.");
            return;
        }

        Scanner scanner = new Scanner(System.in);
        try {
            List<Monitora> monitoras = lerListaDeMonitoras(monitorasFilePath);
            List<Crianca> criancasComDeficiencia = lerCriancasComDeficiencia(excelFilePath);

            boolean continuarAlterando = true;
            while (continuarAlterando) {
                int criancaIndex = selecionarCrianca(criancasComDeficiencia, scanner);
                if (criancaIndex == -1) {
                    continuarAlterando = false; // Sair do loop
                    continue;
                }
                if (criancaIndex >= 0 && criancaIndex < criancasComDeficiencia.size()) {
                    Crianca criancaSelecionada = criancasComDeficiencia.get(criancaIndex);
                    preencherDadosMonitoras(criancaSelecionada, monitoras, scanner);
                } else {
                    System.out.println("Código inválido. Selecione uma criança dentro da lista.");
                    continue;
                }

                boolean respostaValida;
                do {
                    System.out.print("Deseja alterar outra criança? (S/N): ");
                    String resposta = scanner.next();
                    if (resposta.equalsIgnoreCase("S")) {
                        continuarAlterando = true;
                        respostaValida = true;
                    } else if (resposta.equalsIgnoreCase("N")) {
                        continuarAlterando = false;
                        respostaValida = true;
                    } else {
                        System.out.println("Valor inválido. Digite 'S' para sim ou 'N' para não.");
                        respostaValida = false;
                    }
                } while (!respostaValida);
            }

            atualizarPlanilhaOriginal(criancasComDeficiencia, excelFilePath); // Atualizar a planilha original
            gerarNovaTabela(criancasComDeficiencia, outputFilePath);
            System.out.println("Sua nova tabela foi gerada com sucesso!");
        } catch (IOException ex) {
            ex.printStackTrace();
        } finally {
            scanner.close(); // Fechando o objeto Scanner
        }
    }

    private static List<Monitora> lerListaDeMonitoras(String monitorasFilePath) throws IOException {
        List<Monitora> monitoras = new ArrayList<>();
        try (FileInputStream inputStream = new FileInputStream(monitorasFilePath)) {
            Workbook workbook = WorkbookFactory.create(inputStream);
            Sheet sheet = workbook.getSheetAt(1);

            boolean isFirstRow = true;
            for (Row row : sheet) {
                if (isFirstRow) {
                    isFirstRow = false;
                    continue;
                }

                Cell nomeCell = row.getCell(1);
                Cell atividadeCell = row.getCell(3); // Verificando coluna 3 para "Em Atividade da Escola"

                if (nomeCell != null && atividadeCell != null) {
                    if (atividadeCell.getCellType() == CellType.STRING &&
                            atividadeCell.getStringCellValue().equalsIgnoreCase("ATIVO")) {

                        if (nomeCell.getCellType() == CellType.STRING) {
                            monitoras.add(new Monitora(nomeCell.getStringCellValue()));
                        } else if (nomeCell.getCellType() == CellType.NUMERIC) {
                            monitoras.add(new Monitora(String.valueOf((int) nomeCell.getNumericCellValue())));
                        }
                    }
                }
            }
            workbook.close();
        }
        monitoras.add(new Monitora("Sem Atendimento"));
        return monitoras;
    }

    private static List<Crianca> lerCriancasComDeficiencia(String excelFilePath) throws IOException {
        List<Crianca> criancasComDeficiencia = new ArrayList<>();
        try (FileInputStream inputStream = new FileInputStream(excelFilePath)) {
            Workbook workbook = WorkbookFactory.create(inputStream);
            Sheet sheet = workbook.getSheetAt(0);

            for (Row row : sheet) {
                if (row.getRowNum() == 0) {
                    continue;
                }

                Cell possuiDeficienciaCell = row.getCell(16);
                if (possuiDeficienciaCell == null) {
                    continue;
                }

                String possuiDeficiencia = possuiDeficienciaCell.getStringCellValue();
                if ("SIM".equalsIgnoreCase(possuiDeficiencia) ||
                        "OBSERVAÇÃO DA PROFESSORA".equalsIgnoreCase(possuiDeficiencia) ||
                        "INVESTIGAÇÃO".equalsIgnoreCase(possuiDeficiencia)) {
                    Crianca crianca = new Crianca(
                            getStringValue(row.getCell(8)),
                            getStringValue(row.getCell(10)),
                            getStringValue(row.getCell(62)),
                            getStringValue(row.getCell(3)),
                            getStringValue(row.getCell(5)),
                            getStringValue(row.getCell(59)),
                            getStringValue(row.getCell(16)),
                            getStringValue(row.getCell(49)),
                            getStringValue(row.getCell(50)),
                            getStringValue(row.getCell(51)),
                            getStringValue(row.getCell(73)),
                            getStringValue(row.getCell(74)));
                    criancasComDeficiencia.add(crianca);
                }
            }
            workbook.close();
        }
        return criancasComDeficiencia;
    }

    private static int selecionarCrianca(List<Crianca> criancas, Scanner scanner) {
        System.out.println("Lista de crianças com deficiências:");
        for (int i = 0; i < criancas.size(); i++) {
            Crianca crianca = criancas.get(i);
            System.out.println((i + 1) + ". " + crianca.getNome() + " - Turma: " + crianca.getTurmaCodigo()
                    + " - Profª " + crianca.getReferenciaProf() + " - Deficiência: " + crianca.getPossuiDeficiencia());
        }

        int criancaIndex = -1;
        boolean indexValido;
        do {
            System.out.println("---------------------------------");
            System.out.print("Selecione o número da criança que deseja alterar (ou 0 para sair): ");
            if (scanner.hasNextInt()) {
                criancaIndex = scanner.nextInt() - 1;
                if (criancaIndex == -1) {
                    return criancaIndex; // Retorna -1 para sinalizar que o usuário deseja sair
                }
                indexValido = criancaIndex >= 0 && criancaIndex < criancas.size();
                if (!indexValido) {
                    System.out.println("Código inválido. Selecione uma criança dentro da lista.");
                }
            } else {
                System.out.println("Entrada inválida. Por favor, digite um número.");
                scanner.next(); // descarta a entrada inválida
                indexValido = false;
            }
        } while (!indexValido);

        return criancaIndex;
    }

    private static void preencherDadosMonitoras(Crianca crianca, List<Monitora> monitoras, Scanner scanner)
            throws IOException {
        System.out.println("Criança: " + crianca.getNome() + " - Turma: " + crianca.getTurmaCodigo()
                + " - Profª " + crianca.getReferenciaProf() + " - Deficiência: " + crianca.getPossuiDeficiencia());
        System.out.println("Monitora Atual: " + crianca.getMonitora());
        System.out.println("Atendimento Atual: " + crianca.getAtendimento());

        int opcao;
        do {
            System.out.println("Selecione o que deseja alterar:");
            System.out.println("1. Monitora");
            System.out.println("2. Tipo de Atendimento");
            System.out.println("3. Ambos");
            System.out.println("4. Nenhum (Continuar)");
            System.out.print("Digite o número correspondente à opção desejada: ");
            opcao = scanner.nextInt();

            if (opcao < 1 || opcao > 4) {
                System.out.println("Opção inválida. Digite um número válido.");
                System.out.println("---------------------------------");
            }
        } while (opcao < 1 || opcao > 4);

        if (opcao == 4) {
            return;
        }

        if (opcao == 1 || opcao == 3) {
            System.out.println("---------------------------------");
            System.out.println("Selecione a nova monitora para " + crianca.getNome() + " - Turma: "
                    + crianca.getTurmaCodigo() + " - Profª " + crianca.getReferenciaProf() + " - Deficiência: "
                    + crianca.getPossuiDeficiencia() + ":");

            for (int i = 0; i < monitoras.size(); i++) {
                System.out.println((i + 1) + ". " + monitoras.get(i).getNome());
            }

            int monitoraIndex;
            do {
                System.out.print("Digite o código da nova monitora que atende a criança " + crianca.getNome() + ": ");
                monitoraIndex = scanner.nextInt();

                if (monitoraIndex < 1 || monitoraIndex > monitoras.size() + 1) {
                    System.out.println("Código de monitora inválido. Digite um código válido.");
                    System.out.println("---------------------------------");
                }
            } while (monitoraIndex < 1 || monitoraIndex > monitoras.size() + 1);

            if (monitoraIndex == monitoras.size() + 1) {
                crianca.setMonitora("Sem Atendimento");
            } else {
                crianca.setMonitora(monitoras.get(monitoraIndex - 1).getNome());
            }
        }

        if (opcao == 2 || opcao == 3) {
            System.out.println("---------------------------------");
            System.out.println("Selecione o novo tipo de atendimento para " + crianca.getNome() + ":");
            System.out.println("1. INDIVIDUAL");
            System.out.println("2. COMPARTILHADO");
            System.out.println("3. CAIS");
            System.out.println("4. CER-IV");
            System.out.println("5. Não Definido");
            int atendimentoIndex;
            do {
                System.out.print("Digite o número do tipo de atendimento: ");
                atendimentoIndex = scanner.nextInt();
                if (atendimentoIndex < 1 || atendimentoIndex > 5) {
                    System.out.println("Código de atendimento inválido. Digite um código válido.");
                    System.out.println("---------------------------------");
                }
            } while (atendimentoIndex < 1 || atendimentoIndex > 5);

            switch (atendimentoIndex) {
                case 1 -> crianca.setAtendimento("INDIVIDUAL");
                case 2 -> crianca.setAtendimento("COMPARTILHADO");
                case 3 -> crianca.setAtendimento("CAIS");
                case 4 -> crianca.setAtendimento("CER-IV");
                default -> crianca.setAtendimento("NÃO DEFINIDO");
            }
        }
        System.out.println("-----------------------------------------");
    }

    private static void atualizarPlanilhaOriginal(List<Crianca> criancas, String excelFilePath) throws IOException {
        try (FileInputStream inputStream = new FileInputStream(excelFilePath);
                Workbook workbook = WorkbookFactory.create(inputStream)) {
            Sheet sheet = workbook.getSheetAt(0);

            for (Crianca crianca : criancas) {
                for (Row row : sheet) {
                    if (row.getRowNum() == 0) {
                        continue; // Ignorar a linha de cabeçalho
                    }
                    Cell nomeCell = row.getCell(8);
                    if (nomeCell != null && nomeCell.getStringCellValue().equalsIgnoreCase(crianca.getNome())) {
                        row.createCell(73).setCellValue(crianca.getMonitora());
                        row.createCell(74).setCellValue(crianca.getAtendimento());
                        break;
                    }
                }
            }

            try (FileOutputStream outputStream = new FileOutputStream(excelFilePath)) {
                workbook.write(outputStream);
            }

        }
    }

    private static void gerarNovaTabela(List<Crianca> criancas, String outputFilePath) throws IOException {
        try (Workbook novoWorkbook = new XSSFWorkbook()) {
            Sheet sheetNova = novoWorkbook.createSheet("Crianças com Deficiência");

            int rowNum = 0;
            criarCabecalho(sheetNova.createRow(rowNum++));
            for (Crianca crianca : criancas) {
                preencherLinha(sheetNova.createRow(rowNum++), crianca, formulaEvaluator);
            }

            try (FileOutputStream outputStream = new FileOutputStream(outputFilePath)) {
                novoWorkbook.write(outputStream);
            }
        }
    }

    private static String getStringValue(Cell cell) {
        if (cell == null) {
            return "";
        }
        switch (cell.getCellType()) {
            case STRING:
                return cell.getStringCellValue();
            case NUMERIC:
                if (DateUtil.isCellDateFormatted(cell)) {
                    return cell.getDateCellValue().toString();
                } else {
                    return String.valueOf(cell.getNumericCellValue());
                }
            case BOOLEAN:
                return String.valueOf(cell.getBooleanCellValue());
            case FORMULA:
                FormulaEvaluator evaluator = cell.getSheet().getWorkbook().getCreationHelper().createFormulaEvaluator();
                CellValue cellValue = evaluator.evaluate(cell);
                switch (cellValue.getCellType()) {
                    case STRING:
                        return cellValue.getStringValue();
                    case NUMERIC:
                        return String.valueOf(cellValue.getNumberValue());
                    case BOOLEAN:
                        return String.valueOf(cellValue.getBooleanValue());
                    default:
                        return "";
                }
            default:
                return "";
        }
    }

    private static void criarCabecalho(Row row) {
        String[] headers = { "Nome", "Data Nascimento", "Turno (Descricao)", "Turma (Codigo)", "Ano Escolaridade",
                "Referencia (Prof)", "Possui Deficiencia", "Descricao Deficiencia", "Cid Deficiencia",
                "Entregou Laudo", "Monitora", "Atendimento" };
        for (int i = 0; i < headers.length; i++) {
            row.createCell(i).setCellValue(headers[i]);
        }
    }

    private static void preencherLinha(Row row, Crianca crianca, FormulaEvaluator formulaEvaluator) {
        row.createCell(0).setCellValue(crianca.getNome());
        row.createCell(1).setCellValue(crianca.getDataNascimento());
        row.createCell(2).setCellValue(crianca.getTurno());
        row.createCell(3).setCellValue(crianca.getTurmaCodigo());
        row.createCell(4).setCellValue(crianca.getAnoEscolaridade());
        row.createCell(5).setCellValue(crianca.getReferenciaProf());
        row.createCell(6).setCellValue(crianca.getPossuiDeficiencia());
        row.createCell(7).setCellValue(crianca.getDescricaoDeficiencia());
        row.createCell(8).setCellValue(crianca.getCidDeficiencia());
        row.createCell(9).setCellValue(crianca.getEntregouLaudo());
        row.createCell(10).setCellValue(crianca.getMonitora());
        row.createCell(11).setCellValue(crianca.getAtendimento());
    }

    private static boolean isFileInUse(String filePath) {
        java.io.File file = new java.io.File(filePath);
        return file.exists() && !file.renameTo(file);
    }
}
