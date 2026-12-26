import subprocess
import ctypes
import time
import webbrowser

ps_find = r'''       #ps_find is variable	
$outlook = New-Object -ComObject Outlook.Application
$namespace = $outlook.GetNamespace("MAPI")
$inbox = $namespace.GetDefaultFolder(6)
$items = $inbox.Items

$unread = $items.Restrict("[Unread] = True")
$unread.Sort("[ReceivedTime]", $true)

foreach ($mail in $unread) {

    if ($mail.Class -eq 43 -and
        $mail.SenderEmailAddress -eq "servicenow-email" -and
        $mail.Subject -like "*filter subject*") {

        Write-Output "FOUND"
        Write-Output "SUBJECT=$($mail.Subject)"
        Write-Output "ENTRYID=$($mail.EntryID)"

        $html = $mail.HTMLBody

        if ($html -match 'href="([^"]+)"') {
            Write-Output "LINK=$($matches[1])"
        }

        break
    }
}
'''

print("Monitoring started ....")

while True:

    result = subprocess.run(
        ["powershell.exe", "-NoProfile", "-Command", ps_find],
        capture_output=True,
        text=True
    )

    output = result.stdout
    print(output)
    if "FOUND" in output:
	
        subject = ""
        entry_id = ""
        link = ""

        for line in output.splitlines():

            if line.startswith("SUBJECT="):
                subject = line[8:]
            elif line.startswith("ENTRYID="):
                entry_id = line[8:]
            elif line.startswith("LINK="):
                link = line[5:]

        answer = ctypes.windll.user32.MessageBoxW(
            0,
            f"NEW SERVICENOW INC\n\n{subject}",
            "ServiceNow Alert",
            1 | 0x40
        )
        if answer == 1 and link:
            webbrowser.open(link)
        ps_mark_read = f'''
    	    $outlook = New-Object -ComObject Outlook.Application
            $namespace = $outlook.GetNamespace("MAPI")
            $mail = $namespace.GetItemFromID('{entry_id}')
            $mail.Unread = $false
            $mail.Save()
            '''

        subprocess.run(
                ["powershell.exe", "-NoProfile", "-Command", ps_mark_read],
                capture_output=True,
                text=True
            )

    time.sleep(30)