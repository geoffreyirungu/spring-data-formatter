package com.formatter;


import lombok.AllArgsConstructor;
import lombok.Getter;
import lombok.Setter;

@Getter
@Setter
@AllArgsConstructor
public class SkippedRow {
    
    private final int rowNumber;
    private final String rowData;

}
