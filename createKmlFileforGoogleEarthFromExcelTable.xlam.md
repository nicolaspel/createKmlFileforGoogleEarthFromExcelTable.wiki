Sub creerKML()

Dim theData As Variant
Dim theKMLArray As Variant
Dim Rng As Range


intResult = Application.FileDialog(msoFileDialogFolderPicker).Show

'checks if user has cancled the dialog
If intResult = 0 Then
    Exit Sub
End If

varResult = Application.FileDialog(msoFileDialogFolderPicker).SelectedItems(1)

If varResult = False Then
    Exit Sub
End If

Application.ScreenUpdating = False

Set Rng = ActiveSheet.Range("A1").CurrentRegion
ActiveSheet.ListObjects.Add(xlSrcRange, Rng, , xlYes).Name = "Tableau1"

theData = ActiveSheet.ListObjects("Tableau1").DataBodyRange.Value


'<Folder id="2014-07-14"><name>2014-07-14</name><visibility>0</visibility>
'   <Folder id="97"><name>Chauffeur 97</name><visibility>0</visibility>
'       <Placemark><name>06:23:00   2014-07-14  (97)</name><styleUrl>#gv_waypoint</styleUrl><TimeStamp><when>2014-07-14T06:23:00</when></TimeStamp><Point><altitudeMode>clampToGround</altitudeMode><coordinates>-73.46263,45.45897</coordinates></Point></Placemark>


laDateDuJour = Year(theData(1, 1)) & "-" & Right("0" & Month(theData(1, 1)), 2) & "-" & Right("0" & Day(theData(1, 1)), 2)

Open varResult & "\AlloTaxiGoogleEarth_" & laDateDuJour & ".kml" For Output As #1

Print #1, "<?xml version=""1.0"" standalone=""yes""?>"
Print #1, "<kml xmlns=""http://earth.google.com/kml/2.2"">"
Print #1, "    <Document>"
Print #1, "        <name><![CDATA[Transport Adapte - RTL - Allo Taxi]]></name>"
Print #1, "        <visibility>0</visibility>"
Print #1, "        <open>0</open>"
Print #1, "        <Style id=""gv_waypoint"">"
Print #1, "            <IconStyle>"
Print #1, "                <color>ffffffff</color>"
Print #1, "                <scale>1</scale><Icon><href>http://maps.google.ca/mapfiles/kml/pal4/icon56.png</href></Icon>"
Print #1, "            </IconStyle>"
Print #1, "            <LabelStyle>"
Print #1, "                <scale>0</scale>"
Print #1, "            </LabelStyle>"
Print #1, "            <BalloonStyle>"
Print #1, "                <text><![CDATA[<p>$[name]</p>]]></text>"
Print #1, "            </BalloonStyle>"
Print #1, "        </Style>"


u = LBound(theData)
nbData = UBound(theData)

While u <= nbData

    laDate = Year(theData(u, 1)) & "-" & Right("0" & Month(theData(u, 1)), 2) & "-" & Right("0" & Day(theData(u, 1)), 2)
    laLigne = "        <Folder id=" & """" & laDate & """" & "><name>" & laDate & "</name><visibility>0</visibility>"
    Print #1, laLigne
    While Year(theData(u + 1, 1)) & "-" & Right("0" & Month(theData(u + 1, 1)), 2) & "-" & Right("0" & Day(theData(u + 1, 1)), 2) = laDate
        leID = theData(u, 2)
        laRoute = "          <Folder id=" & """" & leID & """" & "><name>Chauffeur " & leID & "</name><visibility>0</visibility>"
        Print #1, laRoute
        Application.StatusBar = "Progress: " & u & " of " & nbData & ": " & Format(u / nbData, "0%") & " - Ligne: " & leID
        While leID = theData(u + 1, 2)
            laCoordLongLat = theData(u, 4) & "," & theData(u, 3)
            lHeure = Right("0" & Hour(theData(u, 1)), 2) & ":" & Right("0" & Minute(theData(u, 1)), 2) & ":" & Right("0" & Second(theData(u, 1)), 2)
            lEtiquette = lHeure & "   " & laDate & "  (" & leID & ")"
            laCoord = "            <Placemark><name>" & lEtiquette & "</name><styleUrl>#gv_waypoint</styleUrl><TimeStamp><when>" & laDate & "T" & lHeure & "</when></TimeStamp><Point><altitudeMode>clampToGround</altitudeMode><coordinates>" & laCoordLongLat & "</coordinates></Point></Placemark>"
            Print #1, laCoord
            u = u + 1
            
            If u + 1 > nbData Then
                Print #1, "          </Folder>"
                GoTo fin
            End If
        Wend
        Print #1, "          </Folder>"
        u = u + 1
    Wend
fin:
    Print #1, "        </Folder>"
    u = u + 1
Wend

Print #1, "    </Document>"
Print #1, "</kml>"


Close #1 'close the file

Application.StatusBar = ""
Application.ScreenUpdating = True


End Sub

