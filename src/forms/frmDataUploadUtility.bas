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
    Width =8820
    DatasheetFontHeight =11
    ItemSuffix =11
    Top =1065
    Right =8820
    Bottom =4890
    RecSrcDt = Begin
        0x0143a4ab127ce540
    End
    Caption ="Data upload utility"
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
        Begin ComboBox
            AddColon = NotDefault
            BorderLineStyle =0
            LabelX =-1800
            FontSize =11
            FontName ="Calibri"
            AllowValueListEdits =1
            InheritValueList =1
            ThemeFontIndex =1
            BackThemeColorIndex =1
            BorderThemeColorIndex =1
            BorderShade =65.0
            ForeThemeColorIndex =2
            ForeShade =50.0
            GridlineThemeColorIndex =1
            GridlineShade =65.0
        End
        Begin Section
            Height =3840
            Name ="Detail"
            AlternateBackThemeColorIndex =1
            AlternateBackShade =95.0
            BackThemeColorIndex =1
            Begin
                Begin Rectangle
                    OverlapFlags =93
                    Left =120
                    Top =420
                    Width =8580
                    Height =960
                    Name ="Box11"
                    HorizontalAnchor =2
                    LayoutCachedLeft =120
                    LayoutCachedTop =420
                    LayoutCachedWidth =8700
                    LayoutCachedHeight =1380
                End
                Begin TextBox
                    TabStop = NotDefault
                    OverlapFlags =215
                    IMESentenceMode =3
                    Left =1260
                    Top =960
                    Width =3480
                    Height =315
                    Name ="txtDatabaseName"
                    HorizontalAnchor =2

                    LayoutCachedLeft =1260
                    LayoutCachedTop =960
                    LayoutCachedWidth =4740
                    LayoutCachedHeight =1275
                    Begin
                        Begin Label
                            OverlapFlags =215
                            Left =240
                            Top =960
                            Width =990
                            Height =315
                            ForeColor =0
                            Name ="Label6"
                            Caption ="Database:"
                            LayoutCachedLeft =240
                            LayoutCachedTop =960
                            LayoutCachedWidth =1230
                            LayoutCachedHeight =1275
                            ForeTint =100.0
                        End
                    End
                End
                Begin TextBox
                    TabStop = NotDefault
                    OverlapFlags =215
                    IMESentenceMode =3
                    Left =1260
                    Top =540
                    Width =3480
                    Height =315
                    TabIndex =2
                    Name ="txtServerName"
                    HorizontalAnchor =2

                    LayoutCachedLeft =1260
                    LayoutCachedTop =540
                    LayoutCachedWidth =4740
                    LayoutCachedHeight =855
                    Begin
                        Begin Label
                            OverlapFlags =215
                            Left =480
                            Top =540
                            Width =735
                            Height =315
                            ForeColor =0
                            Name ="Label4"
                            Caption ="Server:"
                            LayoutCachedLeft =480
                            LayoutCachedTop =540
                            LayoutCachedWidth =1215
                            LayoutCachedHeight =855
                            ForeTint =100.0
                        End
                    End
                End
                Begin TextBox
                    Enabled = NotDefault
                    Locked = NotDefault
                    TabStop = NotDefault
                    SpecialEffect =4
                    BorderWidth =3
                    OverlapFlags =93
                    IMESentenceMode =3
                    Left =5040
                    Top =2400
                    Width =3540
                    Height =315
                    TabIndex =3
                    BackColor =62207
                    Name ="txtDestinationTableName"
                    HorizontalAnchor =2

                    LayoutCachedLeft =5040
                    LayoutCachedTop =2400
                    LayoutCachedWidth =8580
                    LayoutCachedHeight =2715
                    BackThemeColorIndex =-1
                    Begin
                        Begin Label
                            OverlapFlags =93
                            Left =240
                            Top =2400
                            Width =4725
                            Height =315
                            ForeColor =0
                            Name ="Label7"
                            Caption ="Destination table name ('AK_ShallowLakes' table):"
                            LayoutCachedLeft =240
                            LayoutCachedTop =2400
                            LayoutCachedWidth =4965
                            LayoutCachedHeight =2715
                            ForeThemeColorIndex =-1
                            ForeTint =100.0
                        End
                    End
                End
                Begin ComboBox
                    RowSourceTypeInt =1
                    OverlapFlags =93
                    IMESentenceMode =3
                    Left =3540
                    Top =1980
                    Width =3540
                    Height =315
                    TabIndex =1
                    Name ="cboSourceTableName"
                    RowSourceType ="Value List"
                    OnGotFocus ="[Event Procedure]"
                    HorizontalAnchor =2

                    LayoutCachedLeft =3540
                    LayoutCachedTop =1980
                    LayoutCachedWidth =7080
                    LayoutCachedHeight =2295
                    ForeThemeColorIndex =0
                    ForeTint =75.0
                    ForeShade =100.0
                    Begin
                        Begin Label
                            OverlapFlags =93
                            Left =240
                            Top =1980
                            Width =3255
                            Height =315
                            ForeColor =0
                            Name ="Label5"
                            Caption ="Source table name (from this file):"
                            LayoutCachedLeft =240
                            LayoutCachedTop =1980
                            LayoutCachedWidth =3495
                            LayoutCachedHeight =2295
                            ForeThemeColorIndex =-1
                            ForeTint =100.0
                        End
                    End
                End
                Begin Rectangle
                    OverlapFlags =255
                    Left =120
                    Top =1800
                    Width =8580
                    Height =1920
                    Name ="Box8"
                    HorizontalAnchor =2
                    LayoutCachedLeft =120
                    LayoutCachedTop =1800
                    LayoutCachedWidth =8700
                    LayoutCachedHeight =3720
                End
                Begin CommandButton
                    OverlapFlags =247
                    Left =4320
                    Top =2850
                    Width =4260
                    Height =720
                    TabIndex =4
                    Name ="cmdUploadSourceToDestination"
                    Caption ="Upload source table to server database table (destination table)"
                    OnClick ="[Event Procedure]"
                    HorizontalAnchor =1

                    LayoutCachedLeft =4320
                    LayoutCachedTop =2850
                    LayoutCachedWidth =8580
                    LayoutCachedHeight =3570
                    Overlaps =1
                End
                Begin Label
                    BackStyle =1
                    OverlapFlags =247
                    Left =300
                    Top =1560
                    Width =3600
                    Height =315
                    ForeColor =0
                    Name ="Label10"
                    Caption ="Upload table to server database table:"
                    LayoutCachedLeft =300
                    LayoutCachedTop =1560
                    LayoutCachedWidth =3900
                    LayoutCachedHeight =1875
                    ForeThemeColorIndex =-1
                    ForeTint =100.0
                End
                Begin Label
                    BackStyle =1
                    OverlapFlags =215
                    Left =300
                    Top =180
                    Width =990
                    Height =315
                    ForeColor =0
                    Name ="Label3"
                    Caption ="Database:"
                    LayoutCachedLeft =300
                    LayoutCachedTop =180
                    LayoutCachedWidth =1290
                    LayoutCachedHeight =495
                    ForeTint =100.0
                End
            End
        End
    End
End
CodeBehindForm
' See "frmDataUploadUtility.cls"
