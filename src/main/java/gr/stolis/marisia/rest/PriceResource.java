package gr.stolis.marisia.rest;

import java.io.IOException;
import java.io.InputStream;
import java.util.Map;
import java.util.Properties;
import java.util.TreeMap;
import java.util.stream.Collectors;

import jakarta.ws.rs.ApplicationPath;
import jakarta.ws.rs.GET;
import jakarta.ws.rs.Path;
import jakarta.ws.rs.Produces;
import jakarta.ws.rs.core.Application;
import jakarta.ws.rs.core.MediaType;

@Path("/get-default-prices")
public class PriceResource{

    @GET
    @Produces(MediaType.APPLICATION_JSON)
    public Map<String, Float> getDefaultPrices() {
    	
		Properties props = new Properties();
		try (InputStream input = getClass().getClassLoader().getResourceAsStream("config.properties")) {
		    props.load(input);
			Map<String, Float> prices =  props.entrySet()
						    	.stream()
						    	.filter((e) -> ((String)e.getKey()).startsWith("price-for"))
						    	.collect(Collectors.toMap(
						    	        e -> (String) e.getKey(),
						    	        e -> Float.parseFloat((String) e.getValue())
						    	    ));
			return prices;
		} catch (IOException e) {
		    e.printStackTrace();
		    throw new RuntimeException("Failed to load configuration properties.");
		}
    }
}