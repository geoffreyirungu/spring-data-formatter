package com.formatter;

import lombok.AllArgsConstructor;
import lombok.Getter;
import lombok.Setter;

@Getter
@Setter
@AllArgsConstructor
public class ForeignKeyFailure {
    private final String sheetName;
	private final int rowIndex;
	private final String columnName;
	private final String value;
	private final String parentSheet;

    @Override
	public String toString() {
		return String.join(",",
			sheetName,
			String.valueOf(rowIndex),
			columnName,
			value,
			parentSheet
		);
	}
}
