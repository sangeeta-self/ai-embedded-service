package com.org.embed.dto.request;

import lombok.Data;

@Data
public class EstimationRequest {

    private String methodology;
    private String backend;
    private String frontend;
    private String database;
    private String applicationType;
    private boolean history;
    private String filename;
}