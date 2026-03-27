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
    Width =10680
    DatasheetFontHeight =11
    ItemSuffix =4
    Left =780
    Top =4935
    Right =11220
    Bottom =7020
    RecSrcDt = Begin
        0x364ad3471321e540
    End
    Caption ="Text file controller"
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
        Begin Rectangle
            SpecialEffect =3
            BackStyle =0
            BorderLineStyle =0
            BackThemeColorIndex =1
            BorderThemeColorIndex =1
            BorderShade =65.0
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
        Begin TextBox
            AddColon = NotDefault
            FELineBreak = NotDefault
            BorderLineStyle =0
            LabelX =-1800
            FontSize =11
            FontName ="Calibri"
            AsianLineBreak =1
            BackThemeColorIndex =1
            BorderThemeColorIndex =1
            BorderShade =65.0
            ThemeFontIndex =1
            ForeThemeColorIndex =0
            ForeTint =75.0
            GridlineThemeColorIndex =1
            GridlineShade =65.0
        End
        Begin Section
            Height =2280
            Name ="Detail"
            AlternateBackThemeColorIndex =1
            AlternateBackShade =95.0
            BackThemeColorIndex =1
            Begin
                Begin CommandButton
                    OverlapFlags =93
                    Left =300
                    Top =540
                    Width =3510
                    Height =405
                    ForeColor =0
                    Name ="cmdSelectOutputDirectory"
                    Caption ="Select directory path for output"
                    OnClick ="[Event Procedure]"

                    LayoutCachedLeft =300
                    LayoutCachedTop =540
                    LayoutCachedWidth =3810
                    LayoutCachedHeight =945
                    ForeTint =100.0
                    Gradient =0
                    Overlaps =1
                End
                Begin TextBox
                    Locked = NotDefault
                    OverlapFlags =93
                    IMESentenceMode =3
                    Left =330
                    Top =1740
                    Width =10080
                    Height =315
                    TabIndex =1
                    Name ="txtDirectoryPath"
                    HorizontalAnchor =2

                    LayoutCachedLeft =330
                    LayoutCachedTop =1740
                    LayoutCachedWidth =10410
                    LayoutCachedHeight =2055
                    Begin
                        Begin Label
                            OverlapFlags =93
                            Left =330
                            Top =1020
                            Width =5820
                            Height =660
                            ForeColor =0
                            Name ="lblDirectoryPath"
                            Caption ="Directory path:"
                            LayoutCachedLeft =330
                            LayoutCachedTop =1020
                            LayoutCachedWidth =6150
                            LayoutCachedHeight =1680
                            ForeTint =100.0
                        End
                    End
                End
                Begin CommandButton
                    OverlapFlags =93
                    Left =8355
                    Top =900
                    Width =1995
                    Height =405
                    TabIndex =2
                    Name ="cmdClearDirectoryPath"
                    Caption ="Clear directory path"
                    OnClick ="[Event Procedure]"
                    HorizontalAnchor =1

                    LayoutCachedLeft =8355
                    LayoutCachedTop =900
                    LayoutCachedWidth =10350
                    LayoutCachedHeight =1305
                    ForeThemeColorIndex =1
                    ForeTint =100.0
                    Gradient =0
                    BackThemeColorIndex =5
                    BackTint =100.0
                    Overlaps =1
                End
                Begin Rectangle
                    OverlapFlags =255
                    Left =120
                    Top =360
                    Width =10440
                    Height =1800
                    Name ="boxSourceFiles"
                    HorizontalAnchor =2
                    LayoutCachedLeft =120
                    LayoutCachedTop =360
                    LayoutCachedWidth =10560
                    LayoutCachedHeight =2160
                End
                Begin Label
                    BackStyle =1
                    OverlapFlags =247
                    Left =300
                    Top =180
                    Width =660
                    Height =285
                    ForeColor =0
                    Name ="lblDirectoryType"
                    Caption ="Directory path:"
                    LayoutCachedLeft =300
                    LayoutCachedTop =180
                    LayoutCachedWidth =960
                    LayoutCachedHeight =465
                    ForeTint =100.0
                End
            End
        End
    End
End
CodeBehindForm
' See "sfrmDirectory.cls"
