package com.modocs.feature.pdf

import org.junit.Assert.assertEquals
import org.junit.Assert.assertTrue
import org.junit.Test

class PdfLoadingTest {
    @Test fun portraitPageFitsBitmapBudgetWithoutChangingProportions() {
        val budget = 16 * 1024 * 1024
        for (request in listOf(2064, 3000)) {
            val (width, height) = pdfPageSize(810, 1440, request, budget)
            assertTrue(width * height * 4L <= budget)
            assertEquals(16.0 / 9, height.toDouble() / width, 0.001)
        }
    }

    @Test fun normalPagesKeepRequestedWidthAndLongPagesFitTextureLimit() {
        assertEquals(900 to 1200, pdfPageSize(600, 800, 900, 8 * 1024 * 1024))
        assertEquals(1 to 4096, pdfPageSize(1, Int.MAX_VALUE, 3000, 8 * 1024 * 1024))
    }

    @Test fun pageDictionariesBeforeStreamsDoNotPullUnrelatedDataIntoLastPage() {
        val content = """
            1 0 obj
            << /Type /Page /Resources << /Font 4 0 R >> /Contents [3 0 R] >>
            endobj
            2 0 obj
            << /Type /Page >>
            endobj
            3 0 obj
            << >>
            stream
            BT
            /F1 12 Tf
            <0001> Tj
            ET
            endstream
            endobj
            4 0 obj
            << /F1 5 0 R >>
            endobj
            5 0 obj
            << /ToUnicode 6 0 R >>
            endobj
            6 0 obj
            << >>
            stream
            1 beginbfchar
            <0001> <0041>
            endbfchar
            endstream
            endobj
        """.trimIndent()
        val pages = PdfTextExtractor.extractTextFromBytes(content.toByteArray())
        assertEquals(listOf("A", ""), pages.map { it.text })
    }
}
