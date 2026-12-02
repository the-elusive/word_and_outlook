Attribute VB_Name = "AlignWatermarkToPageEdges_"
Sub AlignWatermarkToPageEdges()
    Dim sec As Section
    Dim hdr As HeaderFooter
    Dim shp As Shape
    Dim pageWidth As Single, pageHeight As Single
    Dim leftMargin As Single, topMargin As Single, rightMargin As Single, bottomMargin As Single
    
    ' Get page dimensions
    With ActiveDocument.PageSetup
        pageWidth = .pageWidth
        pageHeight = .pageHeight
        leftMargin = .leftMargin
        rightMargin = .rightMargin
        topMargin = .topMargin
        bottomMargin = .bottomMargin
    End With

    ' Loop through all sections and header types
    For Each sec In ActiveDocument.Sections
        For Each hdr In sec.Headers
            For Each shp In hdr.Shapes
                If shp.Type = msoPicture Or shp.Type = msoLinkedPicture Then
                    With shp
                        ' Reset positioning relative to page
                        .RelativeHorizontalPosition = wdRelativeHorizontalPositionPage
                        .RelativeVerticalPosition = wdRelativeVerticalPositionPage
                        ' Place at top-left corner
                        .Left = 0
                        .Top = 0
                        ' Resize to full page
                        .LockAspectRatio = msoFalse
                        .Width = pageWidth
                        .Height = pageHeight
                    End With
                End If
            Next shp
        Next hdr
    Next sec

    MsgBox "Watermark aligned to page edges.", vbInformation
End Sub

