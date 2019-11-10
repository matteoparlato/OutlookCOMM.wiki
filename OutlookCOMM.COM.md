<p align="center">
  <img src="https://github.com/matteoparlato/OutlookCOMM/blob/working/Assets/COMDGML.png"/>
</p>

<table>
<tbody>
<tr>
<td><a href="#mailutilities">MailUtilities</a></td>
<td><a href="#helpers">Helpers</a></td>
</tr>
<tr>
<td><a href="#imailutilities">IMailUtilities</a></td>
<td><a href="#mailutilitiesbase">MailUtilitiesBase</a></td>
</tr>
</tbody>
</table>


## MailUtilities

MailUtilities class

### Constructor

Constructor with no parameters required for COM initialization. <a href="#outlookcomm.core.mailutilitiesbase.#ctor">OutlookCOMM.Core.MailUtilitiesBase.#ctor</a>

### Constructor(System.String,System.String,System.String,System.String,System.String,System.String)

Constructor which initializes a MailUtilities object with passed information. <a href="#outlookcomm.core.mailutilitiesbase.#ctor(system.string,system.string,system.string,system.string,system.string,system.string)">OutlookCOMM.Core.MailUtilitiesBase.#ctor(System.String,System.String,System.String,System.String,System.String,System.String)</a>

### CreateInstance(System.String,System.String,System.String,System.String,System.String,System.String)

Method which allows to create an instance of MailUtilities class. <a href="#mailutilities.#ctor(system.string,system.string,system.string,system.string,system.string,system.string)">MailUtilities.#ctor(System.String,System.String,System.String,System.String,System.String,System.String)</a>

#### Returns

An instance of MailUtilities

### SaveEML

Method which creates an EML file. <a href="#outlookcomm.core.mailutilitiesbase.saveeml">OutlookCOMM.Core.MailUtilitiesBase.SaveEML</a>


## Helpers

Helpers class

### SplitAddressesByDelimiter(addresses, delimiter)

Method which separates a string containing multiple addresses using the given delimiter.

| Name | Description |
| ---- | ----------- |
| addresses | *System.String*<br>The string containing the addresses |
| delimiter | *System.Char*<br>The delimiter used to separate the addresses |

#### Returns

A collection of addresses


## IMailUtilities

IMailUtilities interface


## MailUtilitiesBase

MailUtilitiesBase abstract class

### Constructor

Constructor with no parameters required for COM initialization.

### Constructor(from, to, cc, bcc, subject, body)

Constructor which initializes a MailUtilitiesBase object with passed information.

| Name | Description |
| ---- | ----------- |
| from | *System.String*<br>The sender address of the mail |
| to | *System.String*<br>The receiver address (or addresses) of the mail |
| cc | *System.String*<br>The CC address (or addresses) of the mail |
| bcc | *System.String*<br>The BCC address (or addresses) of the mail |
| subject | *System.String*<br>The subject of the mail to send |
| body | *System.String*<br>The body of the mail to send |

### AddAttachment(filePath, fileName)

Method which allows to add a file to the Attachments collection.

| Name | Description |
| ---- | ----------- |
| filePath | *System.String*<br>The path of the file to add |
| fileName | *System.String*<br>The name of the attachment to use instead of the name of the file |

### FinalizeEML

Method which finalizes the created EML file.

### PrepareAttachments(message)

Method which adds an attachment to passed MailMessage.

| Name | Description |
| ---- | ----------- |
| message | *System.Net.Mail.MailMessage@*<br>The MailMessage where to add the attachment |

### PrepareMessage(message)

Method which initializes passed MailMessage object.

| Name | Description |
| ---- | ----------- |
| message | *System.Net.Mail.MailMessage@*<br>The MailMessage to initialize |

### PrepareTempFolder

Method which prepares the temp folder where the EML file will be stored.

### SaveEML

Method which creates an EML file.

#### Returns

The result of the operation