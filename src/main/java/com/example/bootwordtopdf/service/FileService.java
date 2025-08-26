package com.example.bootwordtopdf.service;


import jakarta.servlet.http.HttpServletResponse;

public interface FileService {

    void downloadPdf(HttpServletResponse response);
}
