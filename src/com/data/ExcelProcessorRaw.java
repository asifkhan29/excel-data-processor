package com.data;

import java.io.*;
import java.nio.file.*;
import java.util.*;
import java.util.zip.*;
import javax.xml.parsers.*;
import org.w3c.dom.*;

public class ExcelProcessorRaw {
    private static final int[] COLUMNS_TO_KEEP = {0,1,2,7,8,9,23,24,25};

    public static void main(String[] args) {
        String inputFile = "Data.xlsx";
        String outputFile = "OutputData.xlsx";

        try {
            Path tempDir = Files.createTempDirectory("xlsx_unzip");
            
            unzipXlsx(inputFile, tempDir.toFile());

            List<String> sharedStrings = parseSharedStrings(
                tempDir.resolve("xl/sharedStrings.xml").toFile()
            );

            List<List<String>> filteredRows = parseAndFilterSheet(
                tempDir.resolve("xl/worksheets/sheet1.xml").toFile(),
                sharedStrings
            );

            buildNewXlsx(filteredRows, outputFile);

            System.out.println("Processing completed successfully!");
        } catch (Exception e) {
            e.printStackTrace();
        }
    }

    private static void unzipXlsx(String zipFilePath, File destDir) throws IOException {
        try (ZipInputStream zis = new ZipInputStream(new FileInputStream(zipFilePath))) {
            ZipEntry entry;
            while ((entry = zis.getNextEntry()) != null) {
                File newFile = new File(destDir, entry.getName());
                if (entry.isDirectory()) {
                    newFile.mkdirs();
                } else {
                    new File(newFile.getParent()).mkdirs();
                    try (FileOutputStream fos = new FileOutputStream(newFile)) {
                        zis.transferTo(fos);
                    }
                }
            }
        }
    }

    private static List<String> parseSharedStrings(File file) throws Exception {
        List<String> strings = new ArrayList<>();
        if (!file.exists()) return strings;

        Document doc = DocumentBuilderFactory.newInstance().newDocumentBuilder().parse(file);
        NodeList siNodes = doc.getElementsByTagName("si");
        for (int i = 0; i < siNodes.getLength(); i++) {
            Node si = siNodes.item(i);
            NodeList tNodes = ((Element) si).getElementsByTagName("t");
            StringBuilder sb = new StringBuilder();
            for (int j = 0; j < tNodes.getLength(); j++) {
                sb.append(tNodes.item(j).getTextContent());
            }
            strings.add(sb.toString());
        }
        return strings;
    }

    private static List<List<String>> parseAndFilterSheet(File file, List<String> sharedStrings) throws Exception {
        List<List<String>> outputRows = new ArrayList<>();
        Document doc = DocumentBuilderFactory.newInstance().newDocumentBuilder().parse(file);
        NodeList rowNodes = doc.getElementsByTagName("row");

        for (int i = 0; i < rowNodes.getLength(); i++) {
            Node row = rowNodes.item(i);
            NodeList cells = ((Element) row).getElementsByTagName("c");

            Map<Integer, String> rowMap = new HashMap<>();
            for (int j = 0; j < cells.getLength(); j++) {
                Element c = (Element) cells.item(j);
                String r = c.getAttribute("r");
                int colIndex = getColumnIndex(r);

                Node vNode = c.getElementsByTagName("v").item(0);
                if (vNode == null) continue;
                String value = vNode.getTextContent();

                if ("s".equals(c.getAttribute("t"))) {
                    int idx = Integer.parseInt(value);
                    value = sharedStrings.get(idx);
                }

                if (colIndex == 19 && value != null) {
                    value = value.replaceAll("[^\\d.]", "");
                }

                rowMap.put(colIndex, value);
            }

            if (i > 0) {
                String colB = rowMap.get(1);
                if (colB == null || colB.trim().isEmpty()) continue;

                String colC = rowMap.get(2);
                if (colC != null && !colC.matches("\\d+")) continue;
            }

            List<String> filtered = new ArrayList<>();
            for (int keep : COLUMNS_TO_KEEP) {
                filtered.add(rowMap.getOrDefault(keep, ""));
            }
            outputRows.add(filtered);
        }

        return outputRows;
    }

    private static int getColumnIndex(String cellRef) {
        String colRef = cellRef.replaceAll("[0-9]", "");
        int col = 0;
        for (int i = 0; i < colRef.length(); i++) {
            col = col * 26 + (colRef.charAt(i) - 'A' + 1);
        }
        return col - 1;
    }

    private static void buildNewXlsx(List<List<String>> rows, String outputFile) throws IOException {
        try (BufferedWriter writer = new BufferedWriter(new FileWriter(outputFile.replace(".xlsx", ".csv")))) {
            for (List<String> row : rows) {
                writer.write(String.join(",", row));
                writer.newLine();
            }
        }
        System.out.println("There is no data in column X (name: NA). The column will appear in the output file but remain empty.\r\n"
        		+ "");
    }
}
