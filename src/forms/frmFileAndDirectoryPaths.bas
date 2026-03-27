Version =20
VersionRequired =20
Begin Form
    RecordSelectors = NotDefault
    NavigationButtons = NotDefault
    DividingLines = NotDefault
    AllowDesignChanges = NotDefault
    DefaultView =0
    ScrollBars =0
    PictureAlignment =2
    DatasheetGridlinesBehavior =3
    GridX =24
    GridY =24
    Width =11115
    DatasheetFontHeight =11
    ItemSuffix =4
    Right =25320
    Bottom =13365
    RecSrcDt = Begin
        0x7e15cc087130e540
    End
    Caption ="Map lab columns to NPS columns"
    OnOpen ="[Event Procedure]"
    DatasheetFontName ="Calibri"
    AllowDatasheetView =0
    FilterOnLoad =0
    ShowPageMargins =0
    DisplayOnSharePointSite =1
    DatasheetAlternateBackColor =15921906
    DatasheetGridlinesColor12 =0
    FitToScreen =1
    DatasheetBackThemeColorIndex =1
    BorderThemeColorIndex =3
    ThemeFontIndex =1
    ForeThemeColorIndex =0
    AlternateBackThemeColorIndex =1
    AlternateBackShade =95.0
    Begin
        Begin Label
            BackStyle =0
            FontSize =11
            FontName ="Calibri"
            ThemeFontIndex =1
            BackThemeColorIndex =1
            BorderThemeColorIndex =0
            BorderTint =50.0
            ForeThemeColorIndex =0
            ForeTint =50.0
            GridlineThemeColorIndex =1
            GridlineShade =65.0
        End
        Begin CommandButton
            FontSize =11
            FontWeight =400
            FontName ="Calibri"
            ForeThemeColorIndex =0
            ForeTint =75.0
            GridlineThemeColorIndex =1
            GridlineShade =65.0
            UseTheme =1
            Shape =1
            Gradient =12
            BackThemeColorIndex =4
            BackTint =60.0
            BorderLineStyle =0
            BorderThemeColorIndex =4
            BorderTint =60.0
            ThemeFontIndex =1
            HoverThemeColorIndex =4
            HoverTint =40.0
            PressedThemeColorIndex =4
            PressedShade =75.0
            HoverForeThemeColorIndex =0
            HoverForeTint =75.0
            PressedForeThemeColorIndex =0
            PressedForeTint =75.0
        End
        Begin Subform
            BorderLineStyle =0
            BorderThemeColorIndex =1
            GridlineThemeColorIndex =1
            GridlineShade =65.0
            BorderShade =65.0
            ShowPageHeaderAndPageFooter =1
        End
        Begin Section
            CanGrow = NotDefault
            Height =5400
            Name ="Detail"
            AlternateBackThemeColorIndex =1
            AlternateBackShade =95.0
            BackThemeColorIndex =1
            Begin
                Begin Subform
                    OverlapFlags =85
                    OldBorderStyle =0
                    Left =240
                    Top =300
                    Width =10695
                    Height =1920
                    Name ="sfrmSource"
                    SourceObject ="Form.sfrmFilePath"
                    HorizontalAnchor =2

                    LayoutCachedLeft =240
                    LayoutCachedTop =300
                    LayoutCachedWidth =10935
                    LayoutCachedHeight =2220
                End
                Begin Subform
                    OverlapFlags =85
                    OldBorderStyle =0
                    Left =240
                    Top =2520
                    Width =10695
                    Height =2340
                    TabIndex =1
                    Name ="sfrmTargetDirectory"
                    SourceObject ="Form.sfrmDirectory"
                    HorizontalAnchor =2

                    LayoutCachedLeft =240
                    LayoutCachedTop =2520
                    LayoutCachedWidth =10935
                    LayoutCachedHeight =4860
                End
                Begin CommandButton
                    OverlapFlags =85
                    Left =360
                    Top =4920
                    Width =3360
                    TabIndex =2
                    Name ="cmdMapLabColumnsToNPSColumns"
                    Caption ="Map lab columns to NPS columns"
                    OnClick ="[Event Procedure]"

                    LayoutCachedLeft =360
                    LayoutCachedTop =4920
                    LayoutCachedWidth =3720
                    LayoutCachedHeight =5280
                End
            End
        End
    End
End
CodeBehindForm
' See "frmFileAndDirectoryPaths.cls"
