# Overview
This is a small Excel tool to decode KHQR Code string using only Excel Formula. The tool works with older versions of Excel as we apply only basic formula such as `MID` and `SEARCH`. We also include a small VBA code on the `Paste` button to make the tool user-friendly.

# What is KHQR?
KHQR is the standardized QR code for payment in Cambodia. The KHQR allows interchangeability among financial institutes of Bakong members. Almost of banks and financial institutes in Cambodia are members of Bakong.

KHQR and Bakong are the initiatives of National Bank of Cambodia (NBC) aiming for digital payment and modernization in Cambodia. You can find KHQR everywhere in Cambodia.

The KHQR adopts the specification from EMVCo QR Code Specification for Payment System - Merchant Presented Mode.

# KHQR Specifications
With the adoption of EMVCo QR Code Specification, KHQR string is arranged in terms of this format: `Tag-Length-Value`. Tag represents certain pieces of information that banks and financial institutes use to settle transactions.

The following table show the KHQR specifications:

| Tag | Meaning                                  | Data Length | Remark                   |
|-----|------------------------------------------|-------------|--------------------------|
| 00  | Payload Fomat Indicator                  | 2           | Value is always 01       |
| 01  | Point of Initiation Method               | 2           | Value can be 11 or 12    |
| 15  | Union Pay Account Information            | Up to 31    |                          |
| 29  | KHQR for Individual (Retail User)        | Up to 99    | Contain Subtag           |
| 30  | KHQR for Merchant                        | Up to 99    | Contain Subtag           |
| 52  | Merchant Category Code                   | 4           | Default value: 5999      |
| 53  | Transaction Currency                     | 3           | Default value: 116 (KHR) |
| 54  | Transaction Amount                       | Up to 13    |                          |
| 58  | Country Code                             | 2           | Default value: KH        |
| 59  | Merchant Name                            | Up to 25    |                          |
| 60  | Merchant City                            | Up to 15    |                          |
| 62  | Additional Data Template                 | Up to 99    | Contain Subtag           |
| 64  | Merchant Information - Language Template | Up to 99    | Contain Subtag           |
| 99  | Timestamps                               | Up to 99    | Contain Subtag           |
| 63  | Checksum                                 | 4           |                          |

## Subtags
The following table shows the subtags available within the KHQR Code.

| Tag | Subtag | Meaning                            | Data Length | Remark                     |
|-----|--------|------------------------------------|-------------|----------------------------|
| 29  | 00     | Settlement Account                 | Up to 32    | Bakong settlement account  |
|     | 01     | Account / Merchant ID              | Up to 32    |                            |
|     | 02     | Acquiring Bank                     | Up to 32    |                            |
| 30  | 00     | Settlement Account                 | Up to 32    |                            |
|     | 01     | Account / Merchant ID              | Up to 32    |                            |
|     | 02     | Acquiring Bank                     | Up to 32    |                            |
| 62  | 01     | Bill Number                        | Up to 25    |                            |
|     | 02     | Mobile Number                      | Up to 25    |                            |
|     | 03     | Store Label                        | Up to 25    |                            |
|     | 07     | Terminal Label                     | Up to 25    |                            |
|     | 08     | Purpose of Transaction             | Up to 25    |                            |
| 64  | 00     | Language Preference                | 2           |                            |
|     | 01     | Merchant Name - Alternate Language | Up to 25    | Support Unicode Characters |
|     | 02     | Merchant City - Alternate Language | Up to 15    | Support Unicode Characters |
| 99  | 00     | Creation Date Time                 | Up to 32    | Unix Epoch (GMT)           |
|     | 01     | Expired Date Time                  | Varied      | Unix Epoch (GMT)           |

## Example KHQR String
We will use this example to show the `Tag-Length-Value` format of KHQR.

> The example KHQR is not a valid. We altered the content of the KHQR for explanation purpose.

KHQR Code String:
`00020101021130550014bank_khqr@bank0111123456789010218Sample Name ABCDEF5204599953031165802KH5925Sample Merchant Name ABCD6010Phnom Penh622802090921888280711021120890006304C281`

We can break the code down for easy reading as below:

```
000201
010211
3055
	0014bank_khqr@bank
	011112345678901
	0218Sample Name ABCDEF
52045999
5303116
5802KH
5925Sample Merchant Name ABCD
6010Phnom Penh
6304C281
```

Tag `010211` can be read as Tag `01` with data length of `2` chars with the value `11`. Value `11` represents that the QR code does not contain any amount. The transaction amount will be prompted on the user application (mobile app or internet banking).

Tag `52045999` can be read as Tag `52` with data length of `4` chars with the value `5999`.

Tag `5303116` can be read as Tag `53` with data length of `3` chars with value `116` representing currency KHR.

Tag `30550014bank_khqr@bank0111123456789010218Sample Name ABCDEF` can be read as Tag `30` with data length of `55`. The content includes other subtags:
* Sub Tag `00`: value `bank_khqr@bank`
* Sub Tag `01`: value `12345678901`
* Sub Tag `02`: Value `Sample Name ABCDEF`

Example 02: 
`00020101021230510016bank_khqr_a@bank01152200428581402040208bankname520458145303116540815600.005802KH5916Merchant Name AB6010PHNOM PENH9934001317789809647390113177898126473963045194`

Let's break down the QR string as below

```
000201
010212
3051
	0016bank_khqr_a@bank
	011522004285814
	02040208bankname
52045814
5303116
540815600.00
5802KH
5916Merchant Name AB
6010PHNOM PENH
9934
	00131778980964739
	01131778981264739
63045194
```
Tag `010212` can be read as Tag `01` with data length of `2` chars with the value `12`. Value `12` represents that the QR code contains the transaction amount as specified in Tag `54`. Therefore, user application (mobile app or internet banking) should not prompt user to input the amount.

Tag `540815600.00` can be read as Tag `54` with data length of `8` chars with the value `15600.00` representing the transaction amount.

With transaction amount tag, KHQR will include Tag `99` to show the expired date time of this KHQR code. 

Tag `99340013177898096473901131778981264739`:
* Sub Tag `00`: 1778980964739 (Unix Epoch in GMT)
* Sub Tag `01`: 1778981264739 (Unix Epoch in GMT)

# KHQR Excel Reader UI
The UI is simple with one text box for KHQR string. You can paste the data manually or click on the button `Paste` from the clipboard.

Normally, you would see the KHQR code as image. You will need to use QR Code Reader to scan the image to get the QR string for our tool.

![UI](./img/UI.png)

Once you paste the KHQR string, the information within the KHQR string will be displayed accordingly.

# How we decode the KHQR String?

In our reader tool, we put the working formula on a sheet: `WORKING_FORMULA`. We arrange the table as in the screen below.

![working formula](./img/working_formula.png)

* `Search Tag` Column: the search string within the KHQR string.
* `Index` Column: the found index of `Search Tag` within the KHQR string. We use `SEARCH(...)` formula to find the index.
* `Length` Column: the data length of the search tag.
* `Value` Column: the data value of the found search tag.
* `Display` Column: the displayed value on our UI (Sheet `READER`)
* `Sub String` Column: the sub string of the original KHQR string. It is used to remove the tag string that we already found. Then it can be used for other search tag accordingly.

Cell `C9` (`Index` Column): `=IF(ISERROR(SEARCH(A8, Reader_QR)), SEARCH(A9, Reader_QR), SEARCH(A8, Reader_QR))`
* We search for Tag 29. If not found, we search for Tag 30. Tag 29 or Tag 30 must be presented in the KHQR string. Otherwise, the QR string is not KHQR.

Cell `D9` (`Length` Column): `=IFERROR(MID(Reader_QR, C9+2, 2), Err_NotFound)`
* We used the found index plus `2`. Every tag is **two digit string**. Data length is also **two digit string**.

Cell G9 (`Sub String` Column): `=MID(Reader_QR, C9+4, D9)`
* With `Index` and `Length`, we can split the QR string using the above formula. We plus `4` on top of the found index because tag is **two digit string** and data length is **two digit string**.

For Tag 99 with Created Date and Expired Date, the value is Unix Epoch. We need to convert the Unix Epoch value to Excel Date Time value. We use this formula:

`=IFERROR((E24/86400000)+DATE(1970,1,1)+TIME(7,0,0), Err_NA)`

You may notice that we plus `TIME(7,0,0)`. This is the Unix Epoch is the GMT Time. Cambodia Time is GMT+7.

# Example KHQR String

You can use the following KHQR String for testing purposes:

>The following KHQR Strings are based on the real KHQR. We remove all sensitive information for testing.

`00020101021202164000088880023395041650000088800212981531200000162974011622004285814020430510016somebank123@bank01151234567890000090208BANKNAME520459995303116540815600.005802KH5916MERCHANT_NAME_AB6010PHNOM PENH9934001317789809647390113177898126473963045194`

`00020101021130550014somebank1@bank0111021112345678901LONG BANK NAME_ABC5204599953031165802KH5925SOME_RANDOM_NAME_ABCDEFGH6010Phnom Penh622802090921888280711021120890006304C281`

`00020101021229560014somebank1@bank010712345670223LONG BANK NAME_ABCDEFGH52045999530384054032585802KH5918SOME_RANDOM_NAME_A6010Phnom Penh993400131779012400632011324097324006326304A1FE`

# References
* [EMV® QR Code Specification for Payment Systems (EMV® QRCPS) Merchant-Presented Mode | EMVCo][1]
* [KHQR Content Guideline v.1.3.pdf][2]
* [KHQR SDK Document.pdf][3]


  [1]: https://www.emvco.com/specifications/emv-qr-code-specification-for-payment-systems-emv-qrcps-merchant-presented-mode/
  [2]: https://bakong.nbc.gov.kh/download/KHQR/integration/KHQR%20Content%20Guideline%20v.1.3.pdf
  [3]: https://bakong.nbc.gov.kh/download/KHQR/integration/KHQR%20SDK%20Document.pdf
