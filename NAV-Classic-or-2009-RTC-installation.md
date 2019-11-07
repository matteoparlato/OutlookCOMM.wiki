Here are described the changes you need to make in order to integrate OutlookCOMM in NAV Classic / NAV 2009 RTC.

## Preparing the environment

If you're configuring NAV Classic then:
  1. Run RegisterOCOMMInterface.ps1 with PowerShell on every installed client.

If you're configuring NAV RTC then:
  1. Copy the OutlookCOMM.COM.dll into the Add-in folder placed inside both NAV service and RTC installation folders (the dll should be copied in every installed RTC).
  2. Restart NAV service(s).

## Applying changes to NAV objects

Here are the changes you need to apply to NAV objects in order to use OutlookCOMM:

Codeunit 397 - Mail
```perl
PROCEDURE NewMessage@2(ToName@1001 : Text[80];CCName@1002 : Text[80];Subject@1003 : Text[260];Body@1004 : Text[260];AttachFileName@1005 : Text[260];OpenDialog@1006 : Boolean) MailSent : Boolean;
VAR
    UserSetup@1101318000 : Record 91;
    OCOMM@1101318001 : DotNet "'OutlookCOMM.COM, Version=1.0.0.0, Culture=neutral, PublicKeyToken=null'.OutlookCOMM.COM.MailUtilities" RUNONCLIENT;
    IOCOMM@1101318002 : Automation "{9E148013-D6D2-4290-B0CE-AB7D0940E26C} 1.0:{C79C6ABA-10F6-4DEA-B9AE-69DDB62C5881}:'OutlookCOMM_COM'.MailUtilities";
BEGIN
    // Start OutlookCOMM/mpar
    IF UserSetup.GET(USERID) AND UserSetup."Use alternative E-Mail sending" AND OpenDialog THEN BEGIN
        IF ISSERVICETIER THEN BEGIN
            OCOMM := OCOMM.MailUtilities(UserSetup."E-Mail", ToName, CCName, '', Subject, Body);
            OCOMM.UseOutlookAccount := UserSetup."Use Outlook Account sender";
            OCOMM.AddAttachment(AttachFileName, '');
            EXIT(OCOMM.SaveEML);
        END ELSE BEGIN
            CREATE(IOCOMM, FALSE, TRUE);
            OCOMM := OCOMM.MailUtilities(UserSetup."E-Mail", ToName, CCName, '', Subject, Body);
            OCOMM.UseOutlookAccount := UserSetup."Use Outlook Account sender";
            OCOMM.AddAttachment(AttachFileName, '');
            EXIT(OCOMM.SaveEML);
        END;
    END;
    // Stop OutlookCOMM/mpar

    IF ISCLEAR(OApplication) THEN
    CREATE(OApplication,TRUE,TRUE);
    .
    .
    .
END;
```

Table 91 - User Setup
```perl
{ 50000;  ;Use alternative E-Mail sending;Boolean;
                                                CaptionML=[ENU=Use alternative E-Mail sending;
                                                          ITA=Usa metodo invio E-Mail alternativo];
                                                Description=OutlookCOMM, enables or disables the usage of the alternative E-Mail sending method for the user }
{ 50001;  ;Use Outlook Account sender;Boolean ;InitValue=Yes;
                                                CaptionML=[ENU=Use Outlook account as sender address;
                                                          ITA=Usa indirizzo mittente dell'account di Outlook];
                                                Description=OutlookCOMM, if enabled use Outlook E-Mail account as sender address otherwise use the value in the E-Mail field }
```

Page 119 - User Setup
```perl
ActionList=ACTIONS
{
  { 1101318005;  ;ActionContainer;
                  ActionContainerType=ActionItems }
  { 1101318004;1 ;Action    ;
                  Name=Test Alternative Sending Method;
                  CaptionML=[ENU=Test alternative E-Mail sending method;
                              ITA=Esegui test invio E-Mail alternativo];
                  Promoted=Yes;
                  PromotedIsBig=Yes;
                  Image=MailSetup;
                  PromotedCategory=Process;
                  OnAction=VAR
                              OCOMM@1101318000 : DotNet "'OutlookCOMM.NET, Version=1.0.0.0, Culture=neutral, PublicKeyToken=null'.OutlookCOMM.NET.MailUtilities" RUNONCLIENT;
                              OCOMMErrorText@1101318001 : TextConst 'ENU=An error occurred while using OutlookCOMM component;ITA=Si Š verificato un errore nell''uso del componente OutlookCOMM';
                            BEGIN
                              IF NOT Rec."Use Outlook Account sender" THEN
                                TESTFIELD(Rec."E-Mail");

                              OCOMM := OCOMM.MailUtilities(Rec."E-Mail", 'to@example.com', 'cc@example.com', 'bcc@example.com', 'Subject', 'Body');
                              OCOMM.UseOutlookAccount := Rec."Use Outlook Account sender";
                              OCOMM.AddAttachment('C:\fin.flf', 'Secret.bck');
                              IF NOT OCOMM.SaveEML THEN
                                MESSAGE(OCOMMErrorText);
                            END;
                            }
}
.
.
.
{ 1101318002;2;Field  ;
            SourceExpr="Use alternative E-Mail sending" }

{ 1101318003;2;Field  ;
            SourceExpr="Use Outlook Account sender" }
.
.
.
```


## Test and setup OutlookCOMM in NAV

To enable the alternative e-mail sending method you need to enable the "Use alternative E-Mail sending" flag:

<p align="center">
  <img src="https://github.com/matteoparlato/OutlookCOMM/blob/working/Assets/UserSetupCard2009RTC.png"/>
</p>

If you want to use the e-mail defined in the "User setup" instead of the one configured in Outlook you need to fill the field "E-Mail" with a valid e-mail address.

When enabled, you can test the alternative e-mail sending method just by pressing the "Test alternative E-Mail sending method" button in the "Process" group of the ribbon.

Any exception fired by OutlookCOMM will be registed inside Windows "Applications" event log so take a look at Windows Event Viewer logs when debugging in NAV.