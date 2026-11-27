-- Usage: osascript scripts/作業完了通知.applescript "作業完了：件名" "完了内容"
-- Mail.app must have a configured sending account and Automation permission.
on run argv
    set recipientAddress to "atsuhiro.ogai@gmail.com"
    if (count of argv) is greater than or equal to 1 then
        set mailSubject to item 1 of argv
    else
        set mailSubject to "作業完了のお知らせ"
    end if
    if (count of argv) is greater than or equal to 2 then
        set mailBody to item 2 of argv
    else
        set mailBody to "依頼された作業が完了しました。詳細はCodexの作業報告をご確認ください。"
    end if

    tell application "Mail"
        set outgoingMessage to make new outgoing message with properties {subject:mailSubject, content:mailBody, visible:false}
        tell outgoingMessage
            make new to recipient at end of to recipients with properties {address:recipientAddress}
        end tell
        send outgoingMessage
    end tell

    display notification "作業完了メールを送信しました。" with title "作業完了"
end run
