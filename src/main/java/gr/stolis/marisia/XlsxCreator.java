package gr.stolis.marisia;

import java.io.ByteArrayOutputStream;
import java.io.FileOutputStream;
import java.io.IOException;
import java.util.Arrays;
import java.util.LinkedHashMap;
import java.util.List;
import java.util.Map;

import org.apache.poi.ss.usermodel.*;
import org.apache.poi.ss.usermodel.DataValidationConstraint.OperatorType;
import org.apache.poi.ss.util.CellRangeAddressList;
import org.apache.poi.xssf.usermodel.XSSFDataValidationHelper;
import org.apache.poi.xssf.usermodel.XSSFSheet;
import org.apache.poi.xssf.usermodel.XSSFWorkbook;

public class XlsxCreator {

	//TODO add the index for all columns
	private static final int COLUMN_INDEX_FOR_DATE = 0;
	private static final int COLUMN_INDEX_FOR_MICROCHIP = 3;
	
	private static final String[] COLUMN_LETTERS = {"A", "B", "C", "D", "E", "F", "G", "H", "I", "J", "K", "L", "M", "N", "O", "P", "Q", "R", "S", "T", "U", "V", "W"};
	
	private static final String LBL_DOG_MALE = "Σκύλος Αρσενικός Στείρωση";
	private static final String LBL_DOG_FEMALE = "Σκύλος Θηλυκός Στείρωση";
	private static final String LBL_CAT = "Γάτα Στείρωση";
	private static final String LBL_VACCINATION = "Εμβολιασμός";
	private static final String LBL_LEISMANIA = "Λεισμάνια";
	private static final String LBL_INJURY = "Τραυματισμός";
	// Σειρά ετικετών κόστους. Αυτή η σειρά χρησιμοποιείται για να διασφαλιστεί ότι οι τιμές κόστους τοποθετούνται σωστά στα κελιά Q3 έως Q8 του excel
	private static final String[] COST_LABELS_ORDER = { LBL_DOG_MALE, LBL_DOG_FEMALE, LBL_CAT, LBL_VACCINATION, LBL_LEISMANIA, LBL_INJURY };

	public static byte[] createXlsx(float priceForDogMale, float priceForDogFemale, float priceForCat,
			float priceForVaccination, float priceForLeismania, float priceForInjury) {
		// Ονόματα των 12 φύλλων (μήνες στα ελληνικά)
        List<String> months = Arrays.asList(
                "Ιανουάριος", "Φεβρουάριος", "Μάρτιος", "Απρίλιος",
                "Μάιος", "Ιούνιος", "Ιούλιος", "Αύγουστος",
                "Σεπτέμβριος", "Οκτώβριος", "Νοέμβριος", "Δεκέμβριος"
        );

        // Επικεφαλίδες στηλών 
        List<String> headers = Arrays.asList(
                "Ημερομηνία", "Είδος", "Φύλο", "Αριθμός μικροτσιπ",
                "Τόπος περισυλλογής", "Εμβολιασμός", "Έλεγχος λεϊσμάνια",
                "Στείρωση", "Αποπαρασίτωση", "Τραυματισμός", "Τιμή"
        );

        // Δημιουργία workbook
        Workbook workbook = new XSSFWorkbook();
        
        // Δημιουργία λίστας τιμών για "Είδος"
        String[] species = {"γάτα", "σκύλος"};
        String[] gender = {"θηλυκό", "αρσενικό"};
        String[] vaccines = {"Felivac PCHR", "Nobivac trio rabies", "Vanguard 7 rabies"};
        String[] leismaniaCheck = {"θετικό", "αρνητικό"};
        String[] yesNo = {"ναι", "όχι"};

        // Στυλ για επικεφαλίδες
        CellStyle headerStyle = workbook.createCellStyle();
        Font headerFont = workbook.createFont();
        headerFont.setBold(true);
        headerStyle.setFont(headerFont);
        headerStyle.setFillForegroundColor(IndexedColors.GREY_25_PERCENT.getIndex());
        headerStyle.setFillPattern(FillPatternType.SOLID_FOREGROUND);
        headerStyle.setAlignment(HorizontalAlignment.CENTER);
        
        // Δημιουργία cell style τύπου "Text"
        CellStyle textStyle = workbook.createCellStyle();
        DataFormat format = workbook.createDataFormat();
        textStyle.setDataFormat(format.getFormat("@"));

        // Δημιουργία 12 φύλλων (ένα για κάθε μήνα)
        for (String month : months) {
            Sheet sheet = workbook.createSheet(month);
            
            // Εμβέλεια κελιών (π.χ. στήλη B από γραμμή 2 έως 20)
            CellRangeAddressList speciesRange = new CellRangeAddressList(1, 99, 1, 1);
            CellRangeAddressList genderRange = new CellRangeAddressList(1, 99, 2, 2);
            CellRangeAddressList microchipRange = new CellRangeAddressList(1, 99, COLUMN_INDEX_FOR_MICROCHIP, COLUMN_INDEX_FOR_MICROCHIP);
            CellRangeAddressList vaccinesRange = new CellRangeAddressList(1, 99, 5, 5);
            CellRangeAddressList leismaniaRange = new CellRangeAddressList(1, 99, 6, 6);
            CellRangeAddressList yesNoRangeForSterilization = new CellRangeAddressList(1, 99, 7, 7);
            CellRangeAddressList yesNoRangeForInjury = new CellRangeAddressList(1, 99, 9, 9);

            DataValidationHelper helper = new XSSFDataValidationHelper((XSSFSheet) sheet);
            
            // Δημιουργία περιορισμών
            DataValidationConstraint speciesConstraint = helper.createExplicitListConstraint(species);
            DataValidationConstraint genderConstraint = helper.createExplicitListConstraint(gender);
            //Επειδή αλλάξαμε τον τυπο του πεδίου σε κείμενο το παρακάτω δεν θα λειτουργησει.
//            DataValidationConstraint microchipConstraint = helper.createNumericConstraint(
//                    DataValidationConstraint.ValidationType.INTEGER,
//                    OperatorType.BETWEEN,
//                    "900000000000000", "999999999999999" // min, max inclusive
//            );
            DataValidationConstraint microchipConstraint = helper.createCustomConstraint("AND(ISNUMBER(VALUE(" + COLUMN_LETTERS[COLUMN_INDEX_FOR_MICROCHIP] + "2)),VALUE(" + COLUMN_LETTERS[COLUMN_INDEX_FOR_MICROCHIP] + "2)>900000000000000,VALUE(" + COLUMN_LETTERS[COLUMN_INDEX_FOR_MICROCHIP] + "2)<999999999999999)");
            DataValidationConstraint vaccinesConstraint = helper.createExplicitListConstraint(vaccines);
            DataValidationConstraint leismaniaConstraint = helper.createExplicitListConstraint(leismaniaCheck);
            DataValidationConstraint yesNoConstraint = helper.createExplicitListConstraint(yesNo);

            // Δημιουργία data validation objects
            DataValidation speciesValidation = helper.createValidation(speciesConstraint, speciesRange);
            DataValidation genderValidation = helper.createValidation(genderConstraint, genderRange);
            DataValidation microchipValidation = helper.createValidation(microchipConstraint, microchipRange);
            DataValidation vaccinesValidation = helper.createValidation(vaccinesConstraint, vaccinesRange);
            DataValidation leismaniaValidation = helper.createValidation(leismaniaConstraint, leismaniaRange);
            DataValidation sterilizationValidation = helper.createValidation(yesNoConstraint, yesNoRangeForSterilization);
            DataValidation injuryValidation = helper.createValidation(yesNoConstraint, yesNoRangeForInjury);

            // Επιλογές εμφάνισης
            speciesValidation.setShowErrorBox(true);
            genderValidation.setShowErrorBox(true);
            microchipValidation.createErrorBox("Invalid Input", "o αριθμός μικροτσίπ πρέπει να αρχίζει με 9 και συνολικά να περιέχει 15 ψηφία.");
            microchipValidation.setShowErrorBox(true);
            vaccinesValidation.setShowErrorBox(false); // δε θα δείξει error αν γράψει κάτι άλλο
            leismaniaValidation.setShowErrorBox(true);
            sterilizationValidation.setShowErrorBox(true);
            injuryValidation.setShowErrorBox(true);

            // Προσθήκη στο φύλλο
            sheet.addValidationData(speciesValidation);
            sheet.addValidationData(genderValidation);
            sheet.addValidationData(microchipValidation);
            sheet.addValidationData(vaccinesValidation);
            sheet.addValidationData(leismaniaValidation);
            sheet.addValidationData(sterilizationValidation);
            sheet.addValidationData(injuryValidation);
            
            // Δημιουργία γραμμής επικεφαλίδων
            Row headerRow = sheet.createRow(0);
            for (int i = 0; i < headers.size(); i++) {
                Cell cell = headerRow.createCell(i);
                cell.setCellValue(headers.get(i));
                cell.setCellStyle(headerStyle);
                sheet.autoSizeColumn(i);
            }



        	// Usage after creating headers
        	setColumnWidth(sheet, 1, headers.get(1), species);
        	setColumnWidth(sheet, 2, headers.get(2), gender);
        	setColumnWidth(sheet, 5, headers.get(5), vaccines);
        	setColumnWidth(sheet, 6, headers.get(6), leismaniaCheck);
        	setColumnWidth(sheet, 7, headers.get(7), yesNo);
        	setColumnWidth(sheet, 9, headers.get(9), yesNo);

        	// For date (10 characters)
        	sheet.setColumnWidth(0, (10 + 2) * 256);
        	
        	// For microchip (15 digits)
        	sheet.setColumnWidth(3, (15 + 2) * 256);

            
            // Μπορείς να προσθέσεις εδώ demo δεδομένα αν θέλεις:
            // Row dataRow = sheet.createRow(1);
            // dataRow.createCell(0).setCellValue("10/06/2025");
            // dataRow.createCell(1).setCellValue("γάτα");
            // ...
            
            // Δημιουργούμε 99 γραμμές για δεδομένα (γραμμές 1 έως 99)
            for (int i = 1; i <= 99; i++) {
                Row row = sheet.createRow(i);

                //στήλη Α ημερομηνίας, της δίνουμε μορφοποίηση κειμένου
                //στήλη D Αριθμός μικροτσίπ της δίνουμε επίσης μορφοποίση κειμένου γιατί 
                // το excel όταν ανοιγει το αρχείο έχει την τάση να του αλλάζει την μορφή βάζοντας στο τέλος Ε+14
                //επειδή το μικροτσίπ είναι πολύ μεγαλος αριθμός
                int[] textFormatedColumns = {COLUMN_INDEX_FOR_DATE, COLUMN_INDEX_FOR_MICROCHIP};// στήλη A = index 0, στήλη D = index 3
                for (int j = 0; j < textFormatedColumns.length; j++) {
                    Cell cell = row.createCell(textFormatedColumns[j]); 
                    cell.setCellStyle(textStyle);
                    System.out.println("set cells at row %d, column %d as text.".formatted(i, textFormatedColumns[j]));
                    cell.setCellValue(""); // αρχικοποιούμε το κελί (προαιρετικά)					
				}                
            }
            
            setCostFormula(sheet);            
            createSumirizedCells(sheet);
            Map<String,Float> costMap = new LinkedHashMap<String, Float>();
            costMap.put(LBL_DOG_MALE, priceForDogMale);
            costMap.put(LBL_DOG_FEMALE, priceForDogFemale);
            costMap.put(LBL_CAT, priceForCat);
            costMap.put(LBL_VACCINATION, priceForVaccination);
            costMap.put(LBL_LEISMANIA, priceForLeismania);
            costMap.put(LBL_INJURY, priceForInjury);
            createCostCells(sheet, costMap);
            
        }

        // Αποθήκευση αρχείου
//        try (FileOutputStream fileOut = new FileOutputStream("c:\\Users\\Apostolos\\Desktop\\Ζώα_2025.xlsx")) {
//            workbook.write(fileOut);
//            System.out.println("✅ Το αρχείο 'Ζώα_2025.xlsx' δημιουργήθηκε επιτυχώς!");
//        } catch (IOException e) {
//            e.printStackTrace();
//        }
        
        // Επιστροφή ως byte array
        byte[] xlsxBytes = null;
        try (ByteArrayOutputStream byteOut = new ByteArrayOutputStream()) {
            workbook.write(byteOut);
            xlsxBytes = byteOut.toByteArray();
        } catch (IOException e) {
            e.printStackTrace();
        }

        // Κλείσιμο workbook
        try {
            workbook.close();
        } catch (IOException e) {
            e.printStackTrace();
        }
        return xlsxBytes;
    }
	

	// Utility to set column width based on header and options
	private static void setColumnWidth(Sheet sheet, int colIndex, String header, String[] options) {
	    int maxLen = header.length();
	    for (String opt : options) {
	        if (opt.length() > maxLen) maxLen = opt.length();
	    }
	    sheet.setColumnWidth(colIndex, (maxLen + 2) * 256); // +2 for padding
	}
	
	private static void createSumirizedCells(Sheet sheet) {
		String cellsLabels[] = { "Σύνολο €", "Σκύλοι Αρσενικοί", "Σκύλοι Θηλυκοί", "Γάτες", "Σύνολο Ζώων", "Έλεγχος λεισμάνια", "Τραυματισμός" };
		int startRow = 2; // Ξεκινάμε από τη γραμμή 3 (index 2)
		int startCol = 12; // Στήλη M (index 12)
		for (int i = startRow; i < cellsLabels.length + startRow; i++) {
			Row row = sheet.getRow(i);
			if (row == null) {
				row = sheet.createRow(i);
			}
			Cell labelCell = row.createCell(startCol); 
			labelCell.setCellValue(cellsLabels[i - startRow]);

			Cell valueCell = row.createCell(startCol + 1); // Στήλη N (index 13)
			String formula = "";

			int offset = i - startRow;
			if (offset == 0) {
			    formula = "SUM(K2:K100)"; // Σύνολο €
			} else if (offset == 1) {
			    formula = "COUNTIFS(B2:B100,\"σκύλος\",C2:C100,\"αρσενικό\")"; // Σκύλοι αρσ
			} else if (offset == 2) {
			    formula = "COUNTIFS(B2:B100,\"σκύλος\",C2:C100,\"θηλυκό\")"; // Σκύλοι Θηλ
			} else if (offset == 3) {
			    formula = "COUNTIF(B2:B100,\"γάτα\")"; // Γάτες
			} else if (offset == 4) {
			    formula = "COUNTA(B2:B100)"; // Σύνολο Ζώων
			} else if (offset == 5) {
			    formula = "COUNTA(G:G)-1"; // Έλεγχος λεισμάνια
			} else if (offset == 6) {
			    formula = "COUNTIF(J2:J100,\"ναι\")"; // Τραυματισμός
			}

			valueCell.setCellFormula(formula);
		}
		setColumnWidth(sheet, startCol, "", cellsLabels);
	}
	

	// Add cost labels and values starting from P3
	private static void createCostCells(Sheet sheet, Map<String, Float> costMap) {
		int startRow = 2; // Ξεκινάμε από τη γραμμή 3 (index 2)
		int startCol = 15; // Στήλη P (index 15);
	    for (int i = 0; i < COST_LABELS_ORDER.length; i++) {
	        Row row = sheet.getRow(i + 2);
	        if (row == null) row = sheet.createRow(i + startRow);
	        row.createCell(startCol).setCellValue(COST_LABELS_ORDER[i]); // P column (index 15)
	        row.createCell(startCol+1).setCellValue(costMap.get(COST_LABELS_ORDER[i])); // Q column (index 16)
	    }
	    setColumnWidth(sheet, startCol, "", COST_LABELS_ORDER);
	}

	// Set cost formula in column K using the values from Q3:Q8
	private static void setCostFormula(Sheet sheet) {
	    for (int i = 1; i <= 99; i++) {
	        Row row = sheet.getRow(i);
	        if (row == null) row = sheet.createRow(i);
	        Cell cellK = row.createCell(10); // Column K

	        // Formula references Q3:Q8 for cost values
	        int excelRow = i + 1;
	        String formula = String.format(
	            "IF(AND(B%d=\"σκύλος\",C%d=\"αρσενικό\",H%d=\"ναι\"),Q3," +
	            "IF(AND(B%d=\"σκύλος\",C%d=\"θηλυκό\",H%d=\"ναι\"),Q4," +
	            "IF(AND(B%d=\"γάτα\",H%d=\"ναι\"),Q5,0)))+" +
	            "IF(F%d<>\"\",Q6,0)+IF(G%d<>\"\",Q7,0)+IF(J%d=\"ναι\",Q8,0)",
	            excelRow, excelRow, excelRow, 
	            excelRow, excelRow, excelRow,
	            excelRow, excelRow,
	            excelRow, excelRow, excelRow
	        );
	        cellK.setCellFormula(formula);
	    }
	}

}
