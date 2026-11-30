package excel;
import org.apache.poi.ss.usermodel.*;
import org.apache.poi.xssf.usermodel.XSSFWorkbook;

import java.io.FileOutputStream;
import java.util.ArrayList;
import java.util.Scanner;

public class ExcelReader {
    public  static int column_num;
    static ArrayList data = new ArrayList();
    static ArrayList data2 = new ArrayList();
    static String sheet_name;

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
            sheet_name = sheetname;
        }
    }//This function creates the file with header row only no data
    public static void insertData(String sheetname,String filepath) throws Exception{
        try (Workbook wookbook = new XSSFWorkbook();
        FileOutputStream fileOut = new FileOutputStream(filepath);
        ) {
            Sheet sheet = wookbook.getSheet(sheetname);
            Row bodyRow = sheet.createRow(1);

            for (int i = 0;i < column_num;i++) {
                Cell cellBody = bodyRow.createCell(i);
                cellBody.setCellValue((String) data2.get(i));
            }
        }
    }
    public static void readConsole2() {
        Scanner scanner = new Scanner(System.in);
        System.out.println("Enter th data for your sheet " + sheet_name);
        for (int i = 0;i < column_num;i++) {
            System.out.println("Enter " + data.get(i));
            String console2_input = scanner.nextLine();
            data.add(console2_input);
        }
    }
}
