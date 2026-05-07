pageextension 50106 GeneralJournalExt extends "General Journal"
{
    actions
    {
        addafter(IncomingDocAttachFile)
        {
            action(SyncIncomingDoc)
            {
                ApplicationArea = All;
                Caption = 'Synchronize Incoming Document';
                Image = OutlookSyncSubFields;
                trigger OnAction()
                var
                    GenJournalLine: Record "Gen. Journal Line";
                    i: Integer;
                begin
                    if Rec."Incoming Document Entry No." = 0 then begin
                        Message(IncomingDocumentBlankLbl);
                        exit
                    end;
                    i := 0;
                    GenJournalLine.Reset();
                    GenJournalLine.SetRange("Journal Template Name", Rec."Journal Template Name");
                    GenJournalLine.SetRange("Journal Batch Name", Rec."Journal Batch Name");
                    GenJournalLine.SetFilter("Incoming Document Entry No.", '<>%1', Rec."Incoming Document Entry No.");
                    i := GenJournalLine.Count;

                    if GenJournalLine.FindSet() then begin
                        GenJournalLine.ModifyAll("Incoming Document Entry No.", Rec."Incoming Document Entry No.");
                        Message(IncomingDocumentSynchronizedLbl, i);
                    end;
                end;
            }
        }
        addbefore(RemoveIncomingDoc_Promoted)
        {
            actionref(SyncIncomingDoc_Promoted; SyncIncomingDoc)
            {
            }
        }

    }
    var
        IncomingDocumentSynchronizedLbl: Label 'Incoming Document have been synchronized for %1 Gen. Journal Lines.';
        IncomingDocumentBlankLbl: Label 'Please set an Incoming Document for selected Gen. Journal Line.';
}
