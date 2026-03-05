package RishabhProject.DataDrivenProject;

import java.io.FileOutputStream;
import java.io.IOException;
import java.util.Scanner;

import org.apache.poi.xssf.usermodel.XSSFCell;
import org.apache.poi.xssf.usermodel.XSSFRow;
import org.apache.poi.xssf.usermodel.XSSFSheet;
import org.apache.poi.xssf.usermodel.XSSFWorkbook;

public class WriteDynamicDataIntoExcel {

	public static void main(String[] args) throws IOException {
		// TODO Auto-generated method stub
		FileOutputStream CreateNewFile = new FileOutputStream(System.getProperty("user.dir")+"\\TestData\\MyFile_Dynamic.xlsx");
		XSSFWorkbook WriteWB = new XSSFWorkbook();
		XSSFSheet DataSheet = WriteWB.createSheet("DynamicData");
		
		Scanner sc = new Scanner(System.in); //Scanner class to read user input
		
		System.out.println("Enter the number of rows you want to write:");
		int numRows = sc.nextInt(); // Consume the newline character after reading the integer
		
		System.out.println("Enter the number of rows you want to write:");
		int numCell = sc.nextInt(); // Consume the newline character after reading the integer
		
		for(int r=0; r<=numRows; r++)
		{
			XSSFRow CurrentRow = DataSheet.createRow(r); // Create a new row in the sheet
			for(int c=0; c<numCell; c++)
			{
				XSSFCell cell = CurrentRow.createCell(c); // Create a new cell in the current row
				cell.setCellValue(sc.next()); // Read user input and set it as the cell value
			}
		}
		WriteWB.write(CreateNewFile); // Write the workbook to the file
		WriteWB.close(); // Close the workbook
		sc.close(); // Close the scanner
		System.out.println("Dynamic data written successfully into Excel file.");
	}

}
