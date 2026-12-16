IIf
(
  [19] <> "Purchase",
  Nothing,
  IIf
  (
    [1401].StartsWith ( "J" )
    And
    (
      [1811] = "PrimaryResidence" Or
      [1811] = "SecondHome"
    )
    And
    [#353]>0 And
    [#353]<=75,
    9,
    IIf
    (
      [1401].StartsWith ( "J" )
      And
      (
        [1811] = "PrimaryResidence" Or
        [1811] = "SecondHome"
      )
      And
      [#353]>75,
      6,
      IIf
      (
        [1401].StartsWith ( "J" )
        And
        [1811] = "Investor",
        2,
        IIf
        (
          [1401].StartsWith ( "N" )
          And
          (
            [1811] = "PrimaryResidence" Or
            [1811] = "SecondHome"
          )
          And
          [#353]>0 And
          [#353]<=75,
          9,
          IIf
          (
            [1401].StartsWith ( "N" )
            And
            (
              [1811] = "PrimaryResidence" Or
              [1811] = "SecondHome"
            )
            And
            [#353]>75 And
            [#353]<=90,
            6,
            IIf
            (
              [1401].StartsWith ( "N" )
              And
              (
                [1811] = "PrimaryResidence" Or
                [1811] = "SecondHome"
              )
              And
              [#353]>90,
              Nothing,
              IIf
              (
                [1401].StartsWith ( "N" )
                And
                [1811] = "Investor",
                4,
                IIf
                (
                  [1172] = "Conventional" And
                  (
                    [1811] = "PrimaryResidence" Or
                    [1811] = "SecondHome"
                  )
                  And
                  [#353]>0 And
                  [#353]<=75,
                  9,
                  IIf
                  (
                    [1172] = "Conventional" And
                    (
                      [1811] = "PrimaryResidence" Or
                      [1811] = "SecondHome"
                    )
                    And
                    [#353]>75 And
                    [#353]<=90,
                    6,
                    IIf
                    (
                      [1172] = "Conventional" And
                      (
                        [1811] = "PrimaryResidence" Or
                        [1811] = "SecondHome"
                      )
                      And
                      [#353]>90,
                      3,
                      IIf
                      (
                        [1172] = "Conventional" And
                        [1811] = "Investor" And
                        [#353]>0,
                        2,
                        IIf
                        (
                          [1172] = "FHA" And
                          [#353]>0,
                          6,
                          IIf
                          (
                            [1172] = "VA" And
                            [#353]>0,
                            4,
                            IIf
                            (
                              [1172] = "FarmersHomeAdministration" And
                              [1811] = "PrimaryResidence" And
                              [#353]>0,
                              6,
                              Nothing
                            )
                          )
                        )
                      )
                    )
                  )
                )
              )
            )
          )
        )
      )
    )
  )
)