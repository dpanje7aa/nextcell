/**
 * Value / number-format pairs with the text Excel (en-US) displays, used to test the
 * cell formatter. Where a format contains a fill (`*x`), whose cell rendering depends on
 * column width, the expected text is what Excel's TEXT() function returns (fill dropped).
 * `date1904` marks serials in the 1904 date system.
 */
export interface FormatCase { value: number | string | boolean; format: string; excel: string; date1904?: boolean; note?: string }

export const EXCEL_FORMAT_TABLE: FormatCase[] = [
  // percent and decimal rounding at .5 (Excel rounds the decimal representation half away from zero)
  { value: 0.125, format: '0%', excel: '13%' },
  { value: 0.005, format: '0%', excel: '1%' },
  { value: 0.0525, format: '0.0%', excel: '5.3%' },
  { value: 1, format: '0%', excel: '100%' },
  { value: 0.0001, format: '0.00%', excel: '0.01%' },
  { value: -0.125, format: '0%', excel: '-13%' },
  { value: 1.005, format: '0.00', excel: '1.01' },
  { value: 2.675, format: '0.00', excel: '2.68' },
  { value: 0.285, format: '0.00', excel: '0.29' },
  { value: 0.15, format: '0.0', excel: '0.2' },
  { value: 1.255, format: '0.00', excel: '1.26' },
  { value: 2.5, format: '0', excel: '3' },
  { value: -2.5, format: '0', excel: '-3' },
  { value: 0.5, format: '0', excel: '1' },
  { value: 1234.565, format: '#,##0.00', excel: '1,234.57' },
  // thousands and scaling
  { value: 1234567, format: '#,##0', excel: '1,234,567' },
  { value: 1234567, format: '#,##0,', excel: '1,235' },
  { value: 1234567, format: '#,##0,,"M"', excel: '1M' },
  { value: 98765432100, format: '0.00,,"bn"', excel: '98765.43bn' },
  { value: 1234.5, format: '#,##0.00', excel: '1,234.50' },
  { value: 0, format: '#,##0', excel: '0' },
  { value: 999.5, format: '#,##0', excel: '1,000' },
  { value: 1234567.891, format: '#,##0.000', excel: '1,234,567.891' },
  { value: -1234567, format: '#,##0', excel: '-1,234,567' },
  // negatives in parentheses, sections
  { value: -1234.5, format: '#,##0.00_);(#,##0.00)', excel: '(1,234.50)' },
  { value: 1234.5, format: '#,##0.00_);(#,##0.00)', excel: '1,234.50 ' },
  { value: -1500, format: '$#,##0;[Red]($#,##0)', excel: '($1,500)' },
  { value: 1500, format: '$#,##0;[Red]($#,##0)', excel: '$1,500' },
  { value: 0, format: '#,##0;(#,##0);"-"', excel: '-' },
  { value: -5, format: '0;-0;0', excel: '-5' },
  // colours and conditions
  { value: 2500000, format: '[>=1000000]0.0,,"M";0', excel: '2.5M' },
  { value: 500, format: '[>=1000000]0.0,,"M";0', excel: '500' },
  { value: -5, format: '[Red]0;[Blue]-0', excel: '-5' },
  { value: 5, format: '[Green]0.0', excel: '5.0' },
  { value: 50, format: '[<100]"low";"high"', excel: 'low' },
  { value: 150, format: '[<100]"low";"high"', excel: 'high' },
  // accounting (fill dropped, as TEXT() does)
  { value: 1234567, format: '_($* #,##0_);_($* (#,##0);_($* "-"??_);_(@_)', excel: ' $1,234,567 ' },
  { value: -1234567, format: '_($* #,##0_);_($* (#,##0);_($* "-"??_);_(@_)', excel: ' $(1,234,567)' },
  { value: 0, format: '_($* #,##0_);_($* (#,##0);_($* "-"??_);_(@_)', excel: ' $-   ' },
  { value: 1234.5, format: '_(* #,##0.00_);_(* (#,##0.00);_(* "-"??_);_(@_)', excel: ' 1,234.50 ' },
  { value: 'abc', format: '_($* #,##0_);_($* (#,##0);_($* "-"??_);_(@_)', excel: ' abc ' },
  // fractions
  { value: 0.75, format: '# ?/?', excel: '3/4', note: 'zero integer part is suppressed together with the space' },
  { value: 1.5, format: '# ?/?', excel: '1 1/2' },
  { value: 99.5, format: '# ??/32', excel: '99 16/32' },
  { value: 100.4, format: '# ??/32', excel: '100 13/32' },
  { value: 1.3125, format: '# ??/64', excel: '1 20/64' },
  { value: 2.25, format: '# ?/4', excel: '2 1/4' },
  { value: 5.333333333, format: '# ?/?', excel: '5 1/3' },
  { value: 1.0625, format: '# ??/16', excel: '1  1/16' },
  { value: 2.75, format: '?/?', excel: '11/4' },
  // scientific
  { value: 0.000123, format: '0.00E+00', excel: '1.23E-04' },
  { value: 123456, format: '0.00E+00', excel: '1.23E+05' },
  { value: 12345, format: '0.0E+0', excel: '1.2E+4' },
  { value: -0.00456, format: '0.00E+00', excel: '-4.56E-03' },
  { value: 1234567, format: '##0.0E+0', excel: '1.2E+6' },
  // dates and times, 1900 system
  { value: 45000, format: 'yyyy-mm-dd', excel: '2023-03-15' },
  { value: 45000, format: 'd-mmm-yy', excel: '15-Mar-23' },
  { value: 45000, format: 'dddd, mmmm d, yyyy', excel: 'Wednesday, March 15, 2023' },
  { value: 45000.75, format: 'm/d/yyyy h:mm', excel: '3/15/2023 18:00' },
  { value: 45000.5, format: 'h:mm AM/PM', excel: '12:00 PM' },
  { value: 0.999988426, format: 'h:mm:ss', excel: '23:59:59' },
  { value: 60, format: 'yyyy-mm-dd', excel: '1900-02-29' },
  { value: 1, format: 'd mmm yyyy', excel: '1 Jan 1900' },
  { value: 44927, format: 'mmm yyyy', excel: 'Jan 2023' },
  { value: 45000.25, format: 'mm/dd/yy hh:mm:ss', excel: '03/15/23 06:00:00' },
  // dates and times, 1904 system
  { value: 43538, format: 'yyyy-mm-dd', excel: '2023-03-15', date1904: true },
  { value: 0, format: 'yyyy-mm-dd', excel: '1904-01-01', date1904: true },
  { value: 43538.25, format: 'd-mmm-yy h:mm', excel: '15-Mar-23 6:00', date1904: true },
  { value: 1.5, format: '[h]:mm', excel: '36:00', date1904: true },
  { value: 0.75, format: 'h:mm AM/PM', excel: '6:00 PM', date1904: true },
  // elapsed time
  { value: 1.5, format: '[h]:mm', excel: '36:00' },
  { value: 0.0625, format: '[mm]:ss', excel: '90:00' },
  { value: 2.000694444, format: '[h]:mm:ss', excel: '48:01:00' },
  { value: 0.5, format: '[ss]', excel: '43200' },
  // text sections and literals
  { value: 'abc', format: '"Name: "@', excel: 'Name: abc' },
  { value: 'abc', format: '0.00;-0.00;0;"T:"@', excel: 'T:abc' },
  { value: 12.345, format: '0.00"x"', excel: '12.35x' },
  { value: 'hello', format: '0.00', excel: 'hello' },
  { value: 5, format: ';;;', excel: '' },
  { value: true, format: '0.00', excel: 'TRUE' },
  { value: 42, format: '@', excel: '42' },
  // currency symbols
  { value: 1234.5, format: '[$$-409]#,##0.00', excel: '$1,234.50' },
  { value: 1234.5, format: '"£"#,##0.00', excel: '£1,234.50' },
  { value: 1234.5, format: '[$€-x-euro2] #,##0.00', excel: '€ 1,234.50' },
  { value: -1234.5, format: '[$¥-411]#,##0', excel: '-¥1,235' },
  { value: 1234.5, format: '#,##0.00 [$EUR]', excel: '1,234.50 EUR' },
  // General
  { value: 1234567.891, format: 'General', excel: '1234567.891' },
  { value: 0.1 + 0.2, format: 'General', excel: '0.3' },
  { value: 1 / 3, format: 'General', excel: '0.333333333' },
  { value: -0.5, format: 'General', excel: '-0.5' },
  { value: 1e21, format: 'General', excel: '1E+21' },
];
