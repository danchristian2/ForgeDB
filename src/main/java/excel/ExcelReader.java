package excel;
import org.apache.poi.ss.usermodel.*;
import org.apache.poi.xssf.usermodel.XSSFWorkbook;

import java.io.FileOutputStream;
import java.util.ArrayList;
import java.util.Scanner;

public class ExcelReader {
    public  static int column_num;
    static ArrayList data = new ArrayList();

    public static void readConsole() {
        Scanner scanner = new Scanner(System.in);

        System.out.println("Enter the number of columns: ");
        column_num = scanner.nextInt();
        scanner.nextLine();
        for (int i = 0;i < column_num;i++) {
            System.out.printf("Column name %d: ",i + 1);
            String console_column_input = scanner.nextLine();
            data.add(console_column_input);
        }
    }

    public static void createFIle(String sheetname,String filepath) throws Exception{
        try (Workbook workbook = new XSSFWorkbook();
             FileOutputStream fileOut = new FileOutputStream(filepath)
        ) {
            Sheet sheet = workbook.createSheet(sheetname);

            Row headerRow = sheet.createRow(0);

            for (int i = 0;i < column_num;i++) {
                Cell cellHeader = headerRow.createCell(i);
                cellHeader.setCellValue((String) data.get(i));
            }
            workbook.write(fileOut);
        }
    }
}
