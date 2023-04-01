ミニ四駆基板専用サンプルコード

ピン配置（20230320基板）
<html xmlns:o="urn:schemas-microsoft-com:office:office"
xmlns:x="urn:schemas-microsoft-com:office:excel"
xmlns="http://www.w3.org/TR/REC-html40">

<head>

<meta name=ProgId content=Excel.Sheet>
<meta name=Generator content="Microsoft Excel 15">
<link id=Main-File rel=Main-File
href="file:///C:/Users/atuat/AppData/Local/Temp/msohtmlclip1/01/clip.htm">
<link rel=File-List
href="file:///C:/Users/atuat/AppData/Local/Temp/msohtmlclip1/01/clip_filelist.xml">
<style>
<!--table
	{mso-displayed-decimal-separator:"\.";
	mso-displayed-thousand-separator:"\,";}
@page
	{margin:.75in .7in .75in .7in;
	mso-header-margin:.3in;
	mso-footer-margin:.3in;}
.font5
	{color:windowtext;
	font-size:6.0pt;
	font-weight:400;
	font-style:normal;
	text-decoration:none;
	font-family:"Yu Gothic", monospace;
	mso-font-charset:128;}
tr
	{mso-height-source:auto;
	mso-ruby-visibility:none;}
col
	{mso-width-source:auto;
	mso-ruby-visibility:none;}
br
	{mso-data-placement:same-cell;}
td
	{padding-top:1px;
	padding-right:1px;
	padding-left:1px;
	mso-ignore:padding;
	color:black;
	font-size:11.0pt;
	font-weight:400;
	font-style:normal;
	text-decoration:none;
	font-family:"Yu Gothic", monospace;
	mso-font-charset:128;
	mso-number-format:General;
	text-align:general;
	vertical-align:bottom;
	border:none;
	mso-background-source:auto;
	mso-pattern:auto;
	mso-protection:locked visible;
	white-space:nowrap;
	mso-rotate:0;}
.xl65
	{text-align:center;}
.xl66
	{text-align:center;
	border:.5pt solid windowtext;}
.xl67
	{text-align:center;
	border-top:1.0pt solid windowtext;
	border-right:.5pt solid windowtext;
	border-bottom:1.0pt solid windowtext;
	border-left:.5pt solid windowtext;}
.xl68
	{text-align:center;
	border-top:1.0pt solid windowtext;
	border-right:.5pt solid windowtext;
	border-bottom:1.0pt solid windowtext;
	border-left:none;}
.xl69
	{text-align:center;
	border-top:.5pt solid windowtext;
	border-right:.5pt solid windowtext;
	border-bottom:.5pt solid windowtext;
	border-left:none;}
.xl70
	{text-align:center;
	border:1.0pt solid windowtext;}
.xl71
	{text-align:center;
	border-top:.5pt solid windowtext;
	border-right:1.0pt solid windowtext;
	border-bottom:.5pt solid windowtext;
	border-left:1.0pt solid windowtext;}
.xl72
	{text-align:center;
	border-top:1.0pt solid windowtext;
	border-right:none;
	border-bottom:1.0pt solid windowtext;
	border-left:.5pt solid windowtext;}
.xl73
	{text-align:center;
	border-top:.5pt solid windowtext;
	border-right:none;
	border-bottom:.5pt solid windowtext;
	border-left:.5pt solid windowtext;}
.xl74
	{color:#0070C0;
	text-align:center;
	border-top:.5pt solid windowtext;
	border-right:1.0pt solid windowtext;
	border-bottom:.5pt solid windowtext;
	border-left:1.0pt solid windowtext;}
.xl75
	{color:#0070C0;
	text-align:center;
	border-top:.5pt solid windowtext;
	border-right:.5pt solid windowtext;
	border-bottom:.5pt solid windowtext;
	border-left:none;}
.xl76
	{color:#0070C0;
	text-align:center;
	border:.5pt solid windowtext;}
.xl77
	{color:#0070C0;
	text-align:center;
	border-top:.5pt solid windowtext;
	border-right:none;
	border-bottom:.5pt solid windowtext;
	border-left:.5pt solid windowtext;}
.xl78
	{color:#0070C0;
	text-align:center;
	border-top:.5pt solid windowtext;
	border-right:1.0pt solid windowtext;
	border-bottom:1.0pt solid windowtext;
	border-left:1.0pt solid windowtext;}
.xl79
	{color:#0070C0;
	text-align:center;
	border-top:.5pt solid windowtext;
	border-right:.5pt solid windowtext;
	border-bottom:1.0pt solid windowtext;
	border-left:none;}
.xl80
	{color:#0070C0;
	text-align:center;
	border-top:.5pt solid windowtext;
	border-right:.5pt solid windowtext;
	border-bottom:1.0pt solid windowtext;
	border-left:.5pt solid windowtext;}
.xl81
	{color:#0070C0;
	text-align:center;
	border-top:.5pt solid windowtext;
	border-right:none;
	border-bottom:1.0pt solid windowtext;
	border-left:.5pt solid windowtext;}
.xl82
	{color:#00B050;
	text-align:center;
	border-top:.5pt solid windowtext;
	border-right:1.0pt solid windowtext;
	border-bottom:.5pt solid windowtext;
	border-left:1.0pt solid windowtext;}
.xl83
	{color:#00B050;
	text-align:center;
	border-top:.5pt solid windowtext;
	border-right:.5pt solid windowtext;
	border-bottom:.5pt solid windowtext;
	border-left:none;}
.xl84
	{color:#00B050;
	text-align:center;
	border:.5pt solid windowtext;}
.xl85
	{color:#00B050;
	text-align:center;
	border-top:.5pt solid windowtext;
	border-right:none;
	border-bottom:.5pt solid windowtext;
	border-left:.5pt solid windowtext;}
.xl86
	{color:#00B050;
	text-align:center;
	border-top:none;
	border-right:1.0pt solid windowtext;
	border-bottom:.5pt solid windowtext;
	border-left:1.0pt solid windowtext;}
.xl87
	{color:#00B050;
	text-align:center;
	border-top:none;
	border-right:.5pt solid windowtext;
	border-bottom:.5pt solid windowtext;
	border-left:none;}
.xl88
	{color:#00B050;
	text-align:center;
	border-top:none;
	border-right:.5pt solid windowtext;
	border-bottom:.5pt solid windowtext;
	border-left:.5pt solid windowtext;}
.xl89
	{color:#00B050;
	text-align:center;
	border-top:none;
	border-right:none;
	border-bottom:.5pt solid windowtext;
	border-left:.5pt solid windowtext;}
.xl90
	{color:#00B050;
	text-align:center;
	border:.5pt solid windowtext;
	background:#DDEBF7;
	mso-pattern:black none;}
.xl91
	{text-align:center;
	border:.5pt solid windowtext;
	background:#DDEBF7;
	mso-pattern:black none;}
.xl92
	{color:#00B050;
	text-align:center;
	border:.5pt solid windowtext;
	background:#E2EFDA;
	mso-pattern:black none;}
.xl93
	{text-align:center;
	border:.5pt solid windowtext;
	background:#E2EFDA;
	mso-pattern:black none;}
.xl94
	{color:#00B050;
	text-align:center;
	border:.5pt solid windowtext;
	background:#FF5BF7;
	mso-pattern:black none;}
.xl95
	{color:#00B050;
	text-align:center;
	border:.5pt solid windowtext;
	background:#00B0F0;
	mso-pattern:black none;}
.xl96
	{text-align:center;
	border:.5pt solid windowtext;
	background:#00B0F0;
	mso-pattern:black none;}
.xl97
	{text-align:center;
	border:.5pt solid windowtext;
	background:#FF5BF7;
	mso-pattern:black none;}
.xl98
	{text-align:center;
	border-top:.5pt solid windowtext;
	border-right:none;
	border-bottom:.5pt solid windowtext;
	border-left:.5pt solid windowtext;
	background:aqua;
	mso-pattern:black none;}
.xl99
	{color:#00B050;
	text-align:center;
	border-top:none;
	border-right:none;
	border-bottom:.5pt solid windowtext;
	border-left:.5pt solid windowtext;
	background:#FFCCFF;
	mso-pattern:black none;}
.xl100
	{color:#00B050;
	text-align:center;
	border-top:.5pt solid windowtext;
	border-right:none;
	border-bottom:.5pt solid windowtext;
	border-left:.5pt solid windowtext;
	background:#FFCCFF;
	mso-pattern:black none;}
.xl101
	{text-align:center;
	border-top:.5pt solid windowtext;
	border-right:none;
	border-bottom:.5pt solid windowtext;
	border-left:.5pt solid windowtext;
	background:#FFCCFF;
	mso-pattern:black none;}
.xl102
	{text-align:center;
	border-top:.5pt solid windowtext;
	border-right:1.0pt solid windowtext;
	border-bottom:.5pt solid windowtext;
	border-left:1.0pt solid windowtext;
	background:#92D050;
	mso-pattern:black none;}
.xl103
	{text-align:center;
	border-top:none;
	border-right:1.0pt solid windowtext;
	border-bottom:.5pt solid windowtext;
	border-left:1.0pt solid windowtext;
	background:#92D050;
	mso-pattern:black none;}
.xl104
	{text-align:center;
	border-top:.5pt solid windowtext;
	border-right:1.0pt solid windowtext;
	border-bottom:.5pt solid windowtext;
	border-left:1.0pt solid windowtext;
	background:#DDEBF7;
	mso-pattern:black none;}
.xl105
	{text-align:center;
	border-top:.5pt solid windowtext;
	border-right:1.0pt solid windowtext;
	border-bottom:1.0pt solid windowtext;
	border-left:1.0pt solid windowtext;
	background:#DDEBF7;
	mso-pattern:black none;}
.xl106
	{text-align:center;
	border-top:.5pt solid windowtext;
	border-right:1.0pt solid windowtext;
	border-bottom:.5pt solid windowtext;
	border-left:1.0pt solid windowtext;
	background:yellow;
	mso-pattern:black none;}
ruby
	{ruby-align:left;}
rt
	{color:windowtext;
	font-size:6.0pt;
	font-weight:400;
	font-style:normal;
	text-decoration:none;
	font-family:"Yu Gothic", monospace;
	mso-font-charset:128;
	mso-char-type:katakana;
	display:none;}
-->
</style>
</head>

<body link="#0563C1" vlink="#954F72">



IO | A | SPI | HS | I2C | DAC | Touch | ピン
-- | -- | -- | -- | -- | -- | -- | --
0 | A11 |   |   |   |   | T1 | IO0
1 |   |   |   |   |   |   | TXD
2 | A12 | HSPIWP | HS2_D0 |   |   | T2 |  
3 |   |   |   |   |   |   | RXD
4 | A10 | HSPIHD | HS2_D1 |   |   | T0 | CS2
5 |   | VSPICS0 | HS1_D6 |   |   |   | CS1
12 | A15 | HSPIQ | HS2_D2 |   |   | T5 |  
13 | A14 | HSPID | HS2_D3 |   |   | T4 | LED1
14 | A16 | HSPICLK | HS2_D2 |   |   | T6 | LED2
15 | A13 | HSPICS0 | HS2_CMD |   |   | T3 |  
16 |   |   | HS1_D4 |   |   |   | UART
17 |   |   | HS1_D5 |   |   |   | UART
18 |   | VSPICLK | HS1_D7 |   |   |   | SCK
19 |   | VSPIQ |   |   |   |   | MISO
21 |   | VSPIHD |   | SDA |   |   | TOF_SDA
22 |   | VSPIWP |   | SCL |   |   | TOF_SCL
23 |   | VSPID | HS1_STR |   |   |   | MOSI
25 | A18 | VSPIWP |   |   | DAC1 |   | SWITCH
26 | A19 |   |   |   | DAC2 |   | M1_DIR
27 | A17 |   |   |   |   | T7 | M1_PWM
32 | A4 |   |   |   |   | T9 | M2_DIR
33 | A5 |   |   |   |   | T8 | M2_PWM
34 | A6 |   |   |   |   |   | AD
35 | A7 |   |   |   |   |   | AD
36 | SVP |   |   |   |   |   | AD
39 | SVN |   |   |   |   |   | AD



</body>

</html>
