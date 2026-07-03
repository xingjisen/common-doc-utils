package vip.smartxing.utils;

import org.junit.Test;

import java.io.ByteArrayInputStream;
import java.io.ByteArrayOutputStream;
import java.io.InputStream;
import java.nio.file.Files;
import java.nio.file.Path;
import java.util.Map;

import org.apache.poi.xwpf.usermodel.XWPFDocument;

import static org.junit.Assert.assertEquals;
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

    @Test
    public void writeTextToWordFileWritesSimpleWordDocument() throws Exception {
        Path output = Files.createTempFile("word-utils-", ".docx");

        WordUtils.writeTextToWordFile("测试内容", output.toString());

        try (InputStream inputStream = Files.newInputStream(output);
             XWPFDocument document = new XWPFDocument(inputStream)) {
            assertEquals("测试内容", document.getParagraphs().get(0).getText());
        }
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
