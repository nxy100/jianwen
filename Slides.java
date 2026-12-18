import java.awt.*;
import java.awt.image.BufferedImage;
import java.io.*;
import javax.imageio.ImageIO;
import org.apache.poi.sl.usermodel.*;
import org.apache.poi.hwpf.extractor.Word6Extractor;
import org.apache.poi.hwpf.extractor.WordExtractor;
import org.apache.poi.hwpf.OldWordFileFormatException;

public class Slides {
    public static void main(String[] args) throws Exception {
        PrintStream output = System.out;
        System.setOut(System.err);
        if (args.length == 1) {
            String text;
            try (InputStream source = new FileInputStream(args[0]);
                 WordExtractor reader = new WordExtractor(source)) {
                text = reader.getText();
            } catch (OldWordFileFormatException oldVersion) {
                try (InputStream source = new FileInputStream(args[0]);
                     Word6Extractor reader = new Word6Extractor(source)) {
                    text = reader.getText();
                }
            }
            output.write(text.getBytes("UTF-8"));
            output.flush();
            return;
        }
        try (InputStream source = new BufferedInputStream(new FileInputStream(args[0]));
             SlideShow<?, ?> deck = SlideShowFactory.create(source);
             BufferedReader commands = new BufferedReader(new InputStreamReader(System.in, "UTF-8"))) {
            Dimension size = deck.getPageSize();
            output.println("SIZE " + deck.getSlides().size() + " " + size.width + " " + size.height);
            String line;
            while ((line = commands.readLine()) != null) {
                String[] parts = line.split(" ");
                int index = Integer.parseInt(parts[0]);
                double scale = Double.parseDouble(parts[1]);
                BufferedImage image = new BufferedImage((int)Math.ceil(size.width * scale),
                        (int)Math.ceil(size.height * scale), BufferedImage.TYPE_INT_RGB);
                Graphics2D canvas = image.createGraphics();
                try {
                    canvas.setColor(Color.WHITE);
                    canvas.fillRect(0, 0, image.getWidth(), image.getHeight());
                    canvas.setRenderingHint(RenderingHints.KEY_ANTIALIASING, RenderingHints.VALUE_ANTIALIAS_ON);
                    canvas.setRenderingHint(RenderingHints.KEY_TEXT_ANTIALIASING, RenderingHints.VALUE_TEXT_ANTIALIAS_ON);
                    canvas.scale(scale, scale);
                    deck.getSlides().get(index).draw(canvas);
                    ImageIO.write(image, "bmp", new File(args[1]));
                    output.println("DONE");
                } catch (Exception failure) {
                    output.println("ERROR");
                } finally {
                    canvas.dispose();
                }
            }
        }
    }
}
