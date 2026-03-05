package RishabhProject.DataDrivenProject;

import java.io.FileOutputStream;
import java.io.IOException;

import org.apache.poi.xssf.usermodel.XSSFRow;
import org.apache.poi.xssf.usermodel.XSSFSheet;
import org.apache.poi.xssf.usermodel.XSSFWorkbook;

public class WriteDataIntoExcel {

	public static void main(String[] args) throws IOException {
		// Create a new Excel file:
		FileOutputStream CreateNewFile = new FileOutputStream(System.getProperty("user.dir")+"\\TestData\\MyFile.xlsx");
		// Create a workbook and sheet
		XSSFWorkbook WriteWB = new XSSFWorkbook();
		XSSFSheet DataSheet = WriteWB.createSheet("Data");
		// Create rows and cells to write data
		XSSFRow row1 = DataSheet.createRow(0);
			row1.createCell(0).setCellValue("ID");
			row1.createCell(1).setCellValue("Name");
			row1.createCell(2).setCellValue("City");
		// Write data into the cells
		XSSFRow row2 = DataSheet.createRow(1);
			row2.createCell(0).setCellValue(101);
			row2.createCell(1).setCellValue("Rishabh");
			row2.createCell(2).setCellValue("Pune");
		// Write another row of data
		XSSFRow row3 = DataSheet.createRow(2);
			row3.createCell(0).setCellValue(102);
			row3.createCell(1).setCellValue("Rahul");
			row3.createCell(2).setCellValue("Mumbai");
			// Save the workbook to the file
			WriteWB.write(CreateNewFile);
			// Close the workbook and file stream
			WriteWB.close();
			System.out.println("Data written successfully into Excel file.");
	}

}
