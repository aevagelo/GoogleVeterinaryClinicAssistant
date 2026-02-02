package gr.stolis.marisia.servlet;
import jakarta.servlet.ServletException;
import jakarta.servlet.annotation.WebServlet;
import jakarta.servlet.http.HttpServlet;
import jakarta.servlet.http.HttpServletRequest;
import jakarta.servlet.http.HttpServletResponse;

import java.io.ByteArrayOutputStream;
import java.io.FileNotFoundException;
import java.io.IOException;
import java.io.InputStream;
import java.net.URLEncoder;
import java.nio.charset.StandardCharsets;
import java.util.Properties;

import org.apache.poi.xwpf.usermodel.XWPFDocument;

import gr.stolis.marisia.VeterinaryClinicAssistantApp;
import gr.stolis.marisia.exporters.doc.DimosAdespotaDocExporter;

@WebServlet("/export-docx")
public class ExportDocxServlet extends HttpServlet {

    @Override
    protected void doPost(HttpServletRequest request, HttpServletResponse response) throws ServletException, IOException {
        String year = request.getParameter("year");
        String month = request.getParameter("month");
        String docxTableStyle = request.getParameter("docxTableStyle");

        // ΟΡΙΣΜΟΣ ΚΩΔΙΚΟΠΟΙΗΣΗΣ UTF-8
        request.setCharacterEncoding("UTF-8");
        response.setContentType("text/html;charset=UTF-8");

        String filename = "report_" + month + "_" + year + ".docx";
        System.out.println("Exporting document for " + month + " " + year + " with filename: " + filename);
        
        // Encode the filename for UTF-8 compatibility, especially for non-ASCII characters like Greek
        String encodedFileName = URLEncoder.encode(filename, StandardCharsets.UTF_8.toString()).replace("+", "%20");
        response.setHeader("Content-Disposition", "attachment; filename*=UTF-8''" + encodedFileName);
        response.setContentType("application/vnd.openxmlformats-officedocument.wordprocessingml.document");
        
        byte[] docBytes = null;
        
        // Καλέστε την υπάρχουσα λογική για τη δημιουργία του Word
        // Χρησιμοποιήστε τον κώδικα που ήδη έχετε, για παράδειγμα:

        VeterinaryClinicAssistantApp reader = new VeterinaryClinicAssistantApp();
		String xlsxFilename = getXlsxFilename(year);
		try {
			byte[] fileContent = reader.readFromGDriveBytes(xlsxFilename);//"adespota_2025_avegelo_copia.xlsx");
			if (fileContent != null) {
				// Εδώ μπορείτε να χρησιμοποιήσετε μια βιβλιοθήκη όπως η Apache POI για να
				// διαβάσετε το περιεχόμενο
				try (java.io.InputStream inputStream = new java.io.ByteArrayInputStream(fileContent)) {
					org.apache.poi.xssf.usermodel.XSSFWorkbook workbook = new org.apache.poi.xssf.usermodel.XSSFWorkbook(
							inputStream);
					System.out.println("Workbook opened successfully from byte array! Number of sheets: "
							+ workbook.getNumberOfSheets());
					DimosAdespotaDocExporter exporter = new DimosAdespotaDocExporter();
					XWPFDocument exportedDoc = exporter.export(workbook, month,
							Integer.parseInt(year), null, Integer.parseInt(docxTableStyle));
					
					docBytes = convertXWPFDocumentToBytes(exportedDoc);
					exportedDoc.close();
					workbook.close();
				} catch (NumberFormatException e) {
					// TODO Auto-generated catch block
					e.printStackTrace();
				} catch (Exception e) {
					// TODO Auto-generated catch block
					e.printStackTrace();
				}
			}
		} catch (Exception  e) {
			e.printStackTrace();
			System.out.println("my sweet birbilo there is not such file(" + xlsxFilename + ") in google drive");
			response.sendError(HttpServletResponse.SC_INTERNAL_SERVER_ERROR,
					"my sweet birbilo there is not such file(" + xlsxFilename + ") in google drive");
		}
        // 3. Ρύθμιση της απάντησης (response) για download
//        response.setContentType("application/vnd.openxmlformats-officedocument.wordprocessingml.document");
//        response.setHeader("Content-Disposition", "attachment; filename=\"report.docx\"");
        response.setContentLength(docBytes.length);

        // 4. Επιστροφή των bytes στον χρήστη
        response.getOutputStream().write(docBytes);
        response.getOutputStream().flush();
    }
    
    private byte[] convertXWPFDocumentToBytes(XWPFDocument document) throws IOException {
        try (ByteArrayOutputStream out = new ByteArrayOutputStream()) {
            document.write(out);
            return out.toByteArray();
        }
    }
    
	private String getXlsxFilename(String year) {
		Properties props = new Properties();
		try (InputStream input = getServletContext().getResourceAsStream("/WEB-INF/classes/config.properties")) {
		    props.load(input);
		    String filenameInProps = props.getProperty("remote-xlsx-filename");
		    return filenameInProps.replace("YEAR", year);
		} catch (IOException e) {
		    e.printStackTrace();
		    throw new RuntimeException("Failed to load configuration properties.");
		}
	}
}