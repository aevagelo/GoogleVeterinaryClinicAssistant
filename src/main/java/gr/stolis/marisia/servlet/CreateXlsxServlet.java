package gr.stolis.marisia.servlet;

import java.io.IOException;
import java.net.URLEncoder;
import java.nio.charset.StandardCharsets;

import gr.stolis.marisia.XlsxCreator;
import jakarta.servlet.ServletException;
import jakarta.servlet.annotation.WebServlet;
import jakarta.servlet.http.HttpServlet;
import jakarta.servlet.http.HttpServletRequest;
import jakarta.servlet.http.HttpServletResponse;

@WebServlet("/create-xlsx")
public class CreateXlsxServlet extends HttpServlet {

	@Override
    protected void doPost(HttpServletRequest request, HttpServletResponse response) throws ServletException, IOException {
        String year = request.getParameter("year-for-xlsx");
        System.out.println("Creating XLSX for year: " + year);
        
        // ΟΡΙΣΜΟΣ ΚΩΔΙΚΟΠΟΙΗΣΗΣ UTF-8
        request.setCharacterEncoding("UTF-8");
        response.setContentType("text/html;charset=UTF-8");

        String filename = "adespota_" + year + ".xlsx";
        System.out.println("Creating excel for " + year + " with filename: " + filename);
        
        // Encode the filename for UTF-8 compatibility, especially for non-ASCII characters like Greek
        String encodedFileName = URLEncoder.encode(filename, StandardCharsets.UTF_8.toString()).replace("+", "%20");
        response.setHeader("Content-Disposition", "attachment; filename*=UTF-8''" + encodedFileName);
        response.setContentType("application/vnd.openxmlformats-officedocument.spreadsheetml.sheet");

        float priceForMaledog = Float.parseFloat(request.getParameter("price-for-male-dog"));
        float priceForFemaledog = Float.parseFloat(request.getParameter("price-for-female-dog"));
        float priceForCat = Float.parseFloat(request.getParameter("price-for-cat"));
        float priceForVaccination = Float.parseFloat(request.getParameter("price-for-vaccination"));
        float priceForLismania = Float.parseFloat(request.getParameter("price-for-lismania"));
        float priceForInjury = Float.parseFloat(request.getParameter("price-for-injury"));
        
        byte[] xlsxBytes = XlsxCreator.createXlsx(priceForMaledog, priceForFemaledog, priceForCat, priceForVaccination, priceForLismania, priceForInjury);
        		
        
        // Ρύθμιση της απάντησης (response) για download
        response.setContentLength(xlsxBytes.length);
        
        response.getOutputStream().write(xlsxBytes);
        response.getOutputStream().flush();
	}
}
