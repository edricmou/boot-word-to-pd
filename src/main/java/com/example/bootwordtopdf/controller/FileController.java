package com.example.bootwordtopdf.controller;

import com.example.bootwordtopdf.service.FileService;
import jakarta.servlet.http.HttpServletResponse;
import lombok.AllArgsConstructor;
import org.springframework.web.bind.annotation.GetMapping;
import org.springframework.web.bind.annotation.RestController;

@RestController
@AllArgsConstructor
public class FileController {

    private FileService fileService;

    @GetMapping("download")
    public void downloadPdf(HttpServletResponse response) {
        fileService.downloadPdf(response);
    }
}
