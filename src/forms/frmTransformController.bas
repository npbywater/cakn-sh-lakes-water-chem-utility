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
    Width =10020
    DatasheetFontHeight =11
    ItemSuffix =77
    Left =1665
    Top =30
    Right =11430
    Bottom =11055
    RecSrcDt = Begin
        0xe5f7e8804a7be540
    End
    Caption ="Water chemistry data transform controller"
    DatasheetFontName ="Calibri"
    OnLoad ="[Event Procedure]"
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
        Begin Line
            BorderLineStyle =0
            BorderThemeColorIndex =0
            GridlineThemeColorIndex =1
            GridlineShade =65.0
        End
        Begin Image
            BackStyle =0
            OldBorderStyle =0
            BorderLineStyle =0
            SizeMode =3
            PictureAlignment =2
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
        Begin OptionButton
            BorderLineStyle =0
            LabelX =230
            LabelY =-30
            BorderThemeColorIndex =1
            BorderShade =65.0
            GridlineThemeColorIndex =1
            GridlineShade =65.0
        End
        Begin CheckBox
            BorderLineStyle =0
            LabelX =230
            LabelY =-30
            BorderThemeColorIndex =1
            BorderShade =65.0
            GridlineThemeColorIndex =1
            GridlineShade =65.0
        End
        Begin OptionGroup
            SpecialEffect =3
            BorderLineStyle =0
            BackThemeColorIndex =1
            BorderThemeColorIndex =1
            BorderShade =65.0
            GridlineThemeColorIndex =1
            GridlineShade =65.0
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
        Begin ListBox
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
        Begin Subform
            BorderLineStyle =0
            BorderThemeColorIndex =1
            GridlineThemeColorIndex =1
            GridlineShade =65.0
            BorderShade =65.0
            ShowPageHeaderAndPageFooter =1
        End
        Begin EmptyCell
            Height =240
            GridlineThemeColorIndex =1
            GridlineShade =65.0
        End
        Begin NavigationControl
            BorderWidth =1
            BorderLineStyle =0
            BackThemeColorIndex =1
            BorderThemeColorIndex =1
            GridlineThemeColorIndex =1
            GridlineShade =65.0
        End
        Begin NavigationButton
            GridlineThemeColorIndex =1
            GridlineShade =65.0
            HoverThemeColorIndex =2
            HoverTint =20.0
            PressedThemeColorIndex =2
            PressedTint =60.0
            HoverForeThemeColorIndex =0
            HoverForeTint =75.0
            PressedForeThemeColorIndex =0
            PressedForeTint =75.0
            BackThemeColorIndex =1
            OldBorderStyle =0
            BorderLineStyle =0
            BorderThemeColorIndex =3
            BorderShade =90.0
            ThemeFontIndex =1
            TextFontCharSet =177
            TextFontFamily =0
            FontName ="Calibri"
            FontWeight =400
            FontSize =11
            ForeThemeColorIndex =0
            ForeTint =75.0
        End
        Begin Section
            CanGrow = NotDefault
            Height =11899
            Name ="Detail"
            AlternateBackThemeColorIndex =1
            AlternateBackShade =95.0
            BackThemeColorIndex =1
            Begin
                Begin ComboBox
                    RowSourceTypeInt =1
                    OverlapFlags =93
                    IMESentenceMode =3
                    Left =2145
                    Top =4875
                    Width =2880
                    Height =315
                    TabIndex =1
                    Name ="cboSourceTableName"
                    RowSourceType ="Value List"
                    OnGotFocus ="[Event Procedure]"
                    HorizontalAnchor =2

                    LayoutCachedLeft =2145
                    LayoutCachedTop =4875
                    LayoutCachedWidth =5025
                    LayoutCachedHeight =5190
                    ForeThemeColorIndex =0
                    ForeTint =75.0
                    ForeShade =100.0
                    Begin
                        Begin Label
                            OverlapFlags =93
                            Left =225
                            Top =4875
                            Width =1860
                            Height =315
                            ForeColor =0
                            Name ="Label1"
                            Caption ="Source table name:"
                            LayoutCachedLeft =225
                            LayoutCachedTop =4875
                            LayoutCachedWidth =2085
                            LayoutCachedHeight =5190
                            ForeThemeColorIndex =-1
                            ForeTint =100.0
                        End
                    End
                End
                Begin CommandButton
                    OverlapFlags =93
                    Left =3868
                    Top =7207
                    TabIndex =4
                    Name ="cmdTransform"
                    Caption ="Transform"
                    OnClick ="[Event Procedure]"

                    LayoutCachedLeft =3868
                    LayoutCachedTop =7207
                    LayoutCachedWidth =5308
                    LayoutCachedHeight =7567
                    Overlaps =1
                End
                Begin ComboBox
                    RowSourceTypeInt =1
                    OverlapFlags =93
                    IMESentenceMode =3
                    Left =2156
                    Top =5695
                    Width =2880
                    Height =315
                    TabIndex =2
                    Name ="cboEventsTableName"
                    RowSourceType ="Value List"
                    OnGotFocus ="[Event Procedure]"
                    HorizontalAnchor =2

                    LayoutCachedLeft =2156
                    LayoutCachedTop =5695
                    LayoutCachedWidth =5036
                    LayoutCachedHeight =6010
                    ForeThemeColorIndex =0
                    ForeTint =75.0
                    ForeShade =100.0
                    Begin
                        Begin Label
                            OverlapFlags =93
                            Left =236
                            Top =5710
                            Width =1845
                            Height =315
                            ForeColor =0
                            Name ="Label4"
                            Caption ="Events table name:"
                            LayoutCachedLeft =236
                            LayoutCachedTop =5710
                            LayoutCachedWidth =2081
                            LayoutCachedHeight =6025
                            ForeThemeColorIndex =-1
                            ForeTint =100.0
                        End
                    End
                End
                Begin TextBox
                    OverlapFlags =93
                    IMESentenceMode =3
                    Left =2156
                    Top =6362
                    Width =2880
                    Height =315
                    TabIndex =3
                    Name ="txtTargetTableName"
                    HorizontalAnchor =2

                    LayoutCachedLeft =2156
                    LayoutCachedTop =6362
                    LayoutCachedWidth =5036
                    LayoutCachedHeight =6677
                    Begin
                        Begin Label
                            OverlapFlags =93
                            Left =236
                            Top =6362
                            Width =1815
                            Height =315
                            ForeColor =0
                            Name ="Label6"
                            Caption ="Target table name:"
                            LayoutCachedLeft =236
                            LayoutCachedTop =6362
                            LayoutCachedWidth =2051
                            LayoutCachedHeight =6677
                            ForeThemeColorIndex =-1
                            ForeTint =100.0
                        End
                    End
                End
                Begin OptionButton
                    TabStop = NotDefault
                    OverlapFlags =93
                    Left =5236
                    Top =5725
                    TabIndex =5
                    Name ="optListQueries"
                    HorizontalAnchor =1

                    LayoutCachedLeft =5236
                    LayoutCachedTop =5725
                    LayoutCachedWidth =5496
                    LayoutCachedHeight =5965
                    Begin
                        Begin Label
                            OverlapFlags =255
                            Left =5466
                            Top =5695
                            Width =4202
                            Height =314
                            ForeColor =0
                            Name ="Label12"
                            Caption ="List 'SELECT' queries in events drop-down list."
                            HorizontalAnchor =1
                            LayoutCachedLeft =5466
                            LayoutCachedTop =5695
                            LayoutCachedWidth =9668
                            LayoutCachedHeight =6009
                            ForeThemeColorIndex =-1
                            ForeTint =100.0
                        End
                    End
                End
                Begin TextBox
                    Locked = NotDefault
                    TabStop = NotDefault
                    ScrollBars =2
                    OverlapFlags =93
                    IMESentenceMode =3
                    Left =208
                    Top =8062
                    Width =7200
                    Height =3600
                    TabIndex =6
                    Name ="txtProcessingLog"
                    HorizontalAnchor =2
                    VerticalAnchor =2

                    LayoutCachedLeft =208
                    LayoutCachedTop =8062
                    LayoutCachedWidth =7408
                    LayoutCachedHeight =11662
                    Begin
                        Begin Label
                            OverlapFlags =93
                            Left =208
                            Top =7702
                            Width =1455
                            Height =315
                            ForeColor =0
                            Name ="Label33"
                            Caption ="Processing log:"
                            LayoutCachedLeft =208
                            LayoutCachedTop =7702
                            LayoutCachedWidth =1663
                            LayoutCachedHeight =8017
                            ForeThemeColorIndex =-1
                            ForeTint =100.0
                        End
                    End
                End
                Begin TextBox
                    TabStop = NotDefault
                    OverlapFlags =93
                    IMESentenceMode =3
                    Left =2160
                    Top =1515
                    Height =315
                    TabIndex =8
                    Name ="txtChemLab"
                    HorizontalAnchor =2

                    LayoutCachedLeft =2160
                    LayoutCachedTop =1515
                    LayoutCachedWidth =3600
                    LayoutCachedHeight =1830
                    Begin
                        Begin Label
                            OverlapFlags =93
                            Left =240
                            Top =1515
                            Width =1005
                            Height =315
                            ForeColor =0
                            Name ="Label36"
                            Caption ="Chem lab:"
                            LayoutCachedLeft =240
                            LayoutCachedTop =1515
                            LayoutCachedWidth =1245
                            LayoutCachedHeight =1830
                            ForeThemeColorIndex =-1
                            ForeTint =100.0
                        End
                    End
                End
                Begin TextBox
                    TabStop = NotDefault
                    OverlapFlags =93
                    IMESentenceMode =3
                    Left =2160
                    Top =1995
                    Height =315
                    TabIndex =7
                    Name ="txtChemMethod"
                    HorizontalAnchor =2

                    LayoutCachedLeft =2160
                    LayoutCachedTop =1995
                    LayoutCachedWidth =3600
                    LayoutCachedHeight =2310
                    Begin
                        Begin Label
                            OverlapFlags =93
                            Left =240
                            Top =1995
                            Width =1455
                            Height =315
                            ForeColor =0
                            Name ="Label38"
                            Caption ="Chem method:"
                            LayoutCachedLeft =240
                            LayoutCachedTop =1995
                            LayoutCachedWidth =1695
                            LayoutCachedHeight =2310
                            ForeThemeColorIndex =-1
                            ForeTint =100.0
                        End
                    End
                End
                Begin Label
                    OverlapFlags =93
                    Left =208
                    Top =7222
                    Width =3630
                    Height =315
                    ForeColor =0
                    Name ="Label39"
                    Caption ="Transform source table to target table:"
                    LayoutCachedLeft =208
                    LayoutCachedTop =7222
                    LayoutCachedWidth =3838
                    LayoutCachedHeight =7537
                    ForeThemeColorIndex =-1
                    ForeTint =100.0
                End
                Begin TextBox
                    EnterKeyBehavior = NotDefault
                    ScrollBars =2
                    OverlapFlags =93
                    IMESentenceMode =3
                    Left =240
                    Top =3075
                    Width =7200
                    Height =1260
                    Name ="txtLabComments"
                    HorizontalAnchor =2

                    LayoutCachedLeft =240
                    LayoutCachedTop =3075
                    LayoutCachedWidth =7440
                    LayoutCachedHeight =4335
                    Begin
                        Begin Label
                            OverlapFlags =93
                            Left =240
                            Top =2475
                            Width =7200
                            Height =540
                            ForeColor =0
                            Name ="Label54"
                            Caption ="Lab comments (from 'CALL Information' sheet). NOTE: Text in this text box are ap"
                                "pended to comments that already exist in the 'COMMENTS' column."
                            LayoutCachedLeft =240
                            LayoutCachedTop =2475
                            LayoutCachedWidth =7440
                            LayoutCachedHeight =3015
                            ForeThemeColorIndex =-1
                            ForeTint =100.0
                        End
                    End
                End
                Begin Rectangle
                    SpecialEffect =0
                    OverlapFlags =255
                    Left =120
                    Top =360
                    Width =7440
                    Height =4095
                    BorderColor =0
                    Name ="Box55"
                    HorizontalAnchor =2
                    LayoutCachedLeft =120
                    LayoutCachedTop =360
                    LayoutCachedWidth =7560
                    LayoutCachedHeight =4455
                    BorderThemeColorIndex =-1
                    BorderShade =100.0
                End
                Begin Rectangle
                    SpecialEffect =0
                    OverlapFlags =255
                    Left =120
                    Top =4695
                    Width =9771
                    Height =2083
                    BorderColor =0
                    Name ="Box56"
                    HorizontalAnchor =2
                    LayoutCachedLeft =120
                    LayoutCachedTop =4695
                    LayoutCachedWidth =9891
                    LayoutCachedHeight =6778
                    BorderThemeColorIndex =-1
                    BorderShade =100.0
                End
                Begin Rectangle
                    OverlapFlags =255
                    Left =118
                    Top =7027
                    Width =7440
                    Height =4755
                    Name ="Box57"
                    HorizontalAnchor =2
                    VerticalAnchor =2
                    LayoutCachedLeft =118
                    LayoutCachedTop =7027
                    LayoutCachedWidth =7558
                    LayoutCachedHeight =11782
                End
                Begin Label
                    BackStyle =1
                    OverlapFlags =247
                    Left =420
                    Top =120
                    Width =3165
                    Height =315
                    ForeColor =0
                    Name ="Label58"
                    Caption ="Extra values (not in source table):"
                    LayoutCachedLeft =420
                    LayoutCachedTop =120
                    LayoutCachedWidth =3585
                    LayoutCachedHeight =435
                    ForeThemeColorIndex =-1
                    ForeTint =100.0
                End
                Begin Label
                    BackStyle =1
                    OverlapFlags =247
                    Left =420
                    Top =4515
                    Width =735
                    Height =315
                    ForeColor =0
                    Name ="Label59"
                    Caption ="Tables:"
                    LayoutCachedLeft =420
                    LayoutCachedTop =4515
                    LayoutCachedWidth =1155
                    LayoutCachedHeight =4830
                    ForeThemeColorIndex =-1
                    ForeTint =100.0
                End
                Begin Label
                    BackStyle =1
                    OverlapFlags =247
                    Left =388
                    Top =6847
                    Width =1125
                    Height =315
                    ForeColor =0
                    Name ="Label60"
                    Caption ="Processing:"
                    LayoutCachedLeft =388
                    LayoutCachedTop =6847
                    LayoutCachedWidth =1513
                    LayoutCachedHeight =7162
                    ForeThemeColorIndex =-1
                    ForeTint =100.0
                End
                Begin CommandButton
                    TabStop = NotDefault
                    OverlapFlags =247
                    Left =5280
                    Top =4815
                    Width =2055
                    TabIndex =9
                    Name ="cmdRefreshDropDowns"
                    Caption ="Refresh drop-downs"
                    OnClick ="[Event Procedure]"
                    HorizontalAnchor =1

                    LayoutCachedLeft =5280
                    LayoutCachedTop =4815
                    LayoutCachedWidth =7335
                    LayoutCachedHeight =5175
                    Overlaps =1
                End
                Begin TextBox
                    OverlapFlags =247
                    IMESentenceMode =3
                    Left =2160
                    Top =1020
                    Height =315
                    TabIndex =10
                    Name ="txtThawDate"
                    Format ="Short Date"
                    InputMask ="99/99/0000;0;_"

                    LayoutCachedLeft =2160
                    LayoutCachedTop =1020
                    LayoutCachedWidth =3600
                    LayoutCachedHeight =1335
                    Begin
                        Begin Label
                            OverlapFlags =247
                            Left =240
                            Top =1020
                            Width =1095
                            Height =315
                            ForeColor =0
                            Name ="Label63"
                            Caption ="Thaw date:"
                            LayoutCachedLeft =240
                            LayoutCachedTop =1020
                            LayoutCachedWidth =1335
                            LayoutCachedHeight =1335
                            ForeThemeColorIndex =-1
                            ForeTint =100.0
                        End
                    End
                End
                Begin TextBox
                    OverlapFlags =247
                    IMESentenceMode =3
                    Left =2160
                    Top =540
                    Width =4752
                    Height =315
                    TabIndex =12
                    Name ="txtSourceFileName"

                    LayoutCachedLeft =2160
                    LayoutCachedTop =540
                    LayoutCachedWidth =6912
                    LayoutCachedHeight =855
                    Begin
                        Begin Label
                            OverlapFlags =247
                            Left =240
                            Top =540
                            Width =1695
                            Height =315
                            ForeColor =0
                            Name ="Label65"
                            Caption ="Source file name:"
                            LayoutCachedLeft =240
                            LayoutCachedTop =540
                            LayoutCachedWidth =1935
                            LayoutCachedHeight =855
                            ForeThemeColorIndex =-1
                            ForeTint =100.0
                        End
                    End
                End
                Begin ComboBox
                    LimitToList = NotDefault
                    RowSourceTypeInt =1
                    OverlapFlags =247
                    IMESentenceMode =3
                    Left =2923
                    Top =5276
                    Width =2880
                    Height =314
                    TabIndex =11
                    Name ="cboSourceSampleDateColumn"
                    RowSourceType ="Value List"
                    AfterUpdate ="[Event Procedure]"
                    OnGotFocus ="[Event Procedure]"
                    HorizontalAnchor =2

                    LayoutCachedLeft =2923
                    LayoutCachedTop =5276
                    LayoutCachedWidth =5803
                    LayoutCachedHeight =5590
                    ForeThemeColorIndex =0
                    ForeTint =75.0
                    ForeShade =100.0
                    Begin
                        Begin Label
                            OverlapFlags =247
                            Left =223
                            Top =5276
                            Width =2644
                            Height =314
                            ForeColor =0
                            Name ="Label67"
                            Caption ="Source sample date column:"
                            LayoutCachedLeft =223
                            LayoutCachedTop =5276
                            LayoutCachedWidth =2867
                            LayoutCachedHeight =5590
                            ForeTint =100.0
                        End
                    End
                End
                Begin OptionGroup
                    OverlapFlags =247
                    Left =5171
                    Top =6181
                    Width =3940
                    Height =590
                    TabIndex =13
                    Name ="frameSearchPrecedence"
                    DefaultValue ="1"
                    HorizontalAnchor =1

                    LayoutCachedLeft =5171
                    LayoutCachedTop =6181
                    LayoutCachedWidth =9111
                    LayoutCachedHeight =6771
                    Begin
                        Begin Label
                            BackStyle =1
                            OverlapFlags =247
                            Left =5291
                            Top =6061
                            Width =3613
                            Height =314
                            ForeColor =0
                            Name ="Label70"
                            Caption ="Search precedence for event duplicates"
                            HorizontalAnchor =1
                            LayoutCachedLeft =5291
                            LayoutCachedTop =6061
                            LayoutCachedWidth =8904
                            LayoutCachedHeight =6375
                            BackThemeColorIndex =-1
                            ForeTint =100.0
                        End
                        Begin OptionButton
                            SpecialEffect =2
                            OverlapFlags =247
                            Left =5238
                            Top =6451
                            OptionValue =1
                            Name ="Option72"
                            HorizontalAnchor =1

                            LayoutCachedLeft =5238
                            LayoutCachedTop =6451
                            LayoutCachedWidth =5498
                            LayoutCachedHeight =6691
                            Begin
                                Begin Label
                                    OverlapFlags =247
                                    Left =5468
                                    Top =6423
                                    Width =1649
                                    Height =314
                                    ForeColor =0
                                    Name ="Label73"
                                    Caption ="First pond name"
                                    HorizontalAnchor =1
                                    LayoutCachedLeft =5468
                                    LayoutCachedTop =6423
                                    LayoutCachedWidth =7117
                                    LayoutCachedHeight =6737
                                    ForeTint =100.0
                                End
                            End
                        End
                        Begin OptionButton
                            SpecialEffect =2
                            OverlapFlags =247
                            Left =7148
                            Top =6457
                            TabIndex =1
                            OptionValue =2
                            Name ="Option74"
                            HorizontalAnchor =1

                            LayoutCachedLeft =7148
                            LayoutCachedTop =6457
                            LayoutCachedWidth =7408
                            LayoutCachedHeight =6697
                            Begin
                                Begin Label
                                    OverlapFlags =247
                                    Left =7378
                                    Top =6429
                                    Width =1610
                                    Height =314
                                    ForeColor =0
                                    Name ="Label75"
                                    Caption ="Last pond name"
                                    HorizontalAnchor =1
                                    LayoutCachedLeft =7378
                                    LayoutCachedTop =6429
                                    LayoutCachedWidth =8988
                                    LayoutCachedHeight =6743
                                    ForeTint =100.0
                                End
                            End
                        End
                    End
                End
                Begin CommandButton
                    OverlapFlags =247
                    Left =7409
                    Top =4817
                    TabIndex =14
                    Name ="cmdClearFields"
                    Caption ="Clear fields"
                    OnClick ="[Event Procedure]"
                    HorizontalAnchor =1

                    LayoutCachedLeft =7409
                    LayoutCachedTop =4817
                    LayoutCachedWidth =8849
                    LayoutCachedHeight =5177
                    Overlaps =1
                End
            End
        End
    End
End
CodeBehindForm
' See "frmTransformController.cls"
