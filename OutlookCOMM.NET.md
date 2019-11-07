<p align="center">
  <img src="https://github.com/matteoparlato/OutlookCOMM/blob/working/Assets/NETDGML.png"/>
</p>

### OutlookCOMM.Core.Helpers.SplitAddressesByDelimiter(addresses, delimiter)

Method which separates a string containing multiple addresses using the given delimiter.

| Name | Description |
| ---- | ----------- |
| addresses | *System.String*<br>The string containing the addresses |
| delimiter | *System.Char*<br>The delimiter used to separate the addresses |

#### Returns

A collection of addresses

### OutlookCOMM.Core.MailUtilitiesBase.Constructor(from, to, cc, bcc, subject, body)

Constructor which initializes a MailUtilitiesBase object with passed information.

| Name | Description |
| ---- | ----------- |
| from | *System.String*<br>The sender address of the mail |
| to | *System.String*<br>The receiver address (or addresses) of the mail |
| cc | *System.String*<br>The CC address (or addresses) of the mail |
| bcc | *System.String*<br>The BCC address (or addresses) of the mail |
| subject | *System.String*<br>The subject of the mail to send |
| body | *System.String*<br>The body of the mail to send |

### OutlookCOMM.Core.MailUtilitiesBase.AddAttachment(filePath, fileName)

Method which allows to add a file to the Attachments collection.

| Name | Description |
| ---- | ----------- |
| filePath | *System.String*<br>The path of the file to add |
| fileName | *System.String*<br>The name of the attachment to use instead of the name of the file |

### OutlookCOMM.Core.MailUtilitiesBase.FinalizeEML

Method which finalizes the created EML file.

### OutlookCOMM.Core.MailUtilitiesBase.PrepareAttachments(message)

Method which adds an attachment to passed MailMessage.

| Name | Description |
| ---- | ----------- |
| message | *System.Net.Mail.MailMessage@*<br>The MailMessage where to add the attachment |

### OutlookCOMM.Core.MailUtilitiesBase.PrepareMessage(message)

Method which initializes passed MailMessage object.

| Name | Description |
| ---- | ----------- |
| message | *System.Net.Mail.MailMessage@*<br>The MailMessage to initialize |

### OutlookCOMM.Core.MailUtilitiesBase.PrepareTempFolder

Method which prepares the temp folder where the EML file will be stored.

### OutlookCOMM.Core.MailUtilitiesBase.SaveEML

Method which creates an EML file.

#### Returns

The result of the operation

### OutlookCOMM.NET.MailUtilities.Constructor(System.String,System.String,System.String,System.String,System.String,System.String)

Constructor which initializes a MailUtilities object with passed information. <a href="#mailutilitiesbase(string, string, string, string, string, string, string)">MailUtilitiesBase(string, string, string, string, string, string, string)</a>

### OutlookCOMM.NET.MailUtilities.SaveEML

Method which creates an EML file. <a href="#outlookcomm.core.mailutilitiesbase.saveeml">OutlookCOMM.Core.MailUtilitiesBase.SaveEML</a>