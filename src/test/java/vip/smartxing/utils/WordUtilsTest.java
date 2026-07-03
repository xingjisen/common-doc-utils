package vip.smartxing.utils;

import org.junit.Test;

import java.io.ByteArrayInputStream;
import java.io.ByteArrayOutputStream;
import java.io.InputStream;
import java.util.Map;

import static org.junit.Assert.assertTrue;

public class WordUtilsTest {

    @Test
    public void renderPoiTlTemplateToBytesSupportsInputStreamTemplate() throws Exception {
        byte[] templateBytes = readTemplateBytes();

        byte[] result = WordUtils.renderPoiTlTemplateToBytes(
                new ByteArrayInputStream(templateBytes),
                Map.of("name", "张三")
        );

        assertTrue(result.length > 0);
    }

    @Test
    public void renderPoiTlTemplateSupportsPathTemplateAndOutputStream() throws Exception {
        ByteArrayOutputStream outputStream = new ByteArrayOutputStream();

        WordUtils.renderPoiTlTemplate(
                "src/main/resources/template.docx",
                Map.of("name", "张1三"),
                outputStream
        );

        assertTrue(outputStream.size() > 0);
    }

    @Test
    public void renderPoiTlTemplateFromClasspathSupportsClasspathTemplateAndOutputStream() throws Exception {
        ByteArrayOutputStream outputStream = new ByteArrayOutputStream();

        WordUtils.renderPoiTlTemplateFromClasspath(
                "template.docx",
                Map.of("name", "张三"),
                outputStream
        );

        assertTrue(outputStream.size() > 0);
    }

    private byte[] readTemplateBytes() throws Exception {
        try (InputStream inputStream = getClass().getClassLoader().getResourceAsStream("template.docx")) {
            if (inputStream == null) {
                throw new IllegalStateException("template.docx not found");
            }
            return inputStream.readAllBytes();
        }
    }
}
