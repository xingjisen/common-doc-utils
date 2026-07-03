package vip.smartxing.utils;

import org.junit.Test;

import java.io.ByteArrayOutputStream;

public class PdfUtilsTest {

    @Test(expected = NullPointerException.class)
    public void wordToPdfByLibreOfficeRequiresInputPath() throws Exception {
        PdfUtils.wordToPdfByLibreOffice(null, "target/output.pdf");
    }

    @Test(expected = NullPointerException.class)
    public void wordToPdfByLibreOfficeRequiresOutputPath() throws Exception {
        PdfUtils.wordToPdfByLibreOffice("target/input.docx", null);
    }

    @Test(expected = NullPointerException.class)
    public void wordToPdfByLibreOfficeRequiresSofficeCommand() throws Exception {
        PdfUtils.wordToPdfByLibreOffice(null, "target/input.docx", "target/output.pdf", java.time.Duration.ofSeconds(1));
    }

    @Test(expected = NullPointerException.class)
    public void wordToPdfByLibreOfficeRequiresTimeout() throws Exception {
        PdfUtils.wordToPdfByLibreOffice("soffice", "target/input.docx", "target/output.pdf", null);
    }
}
