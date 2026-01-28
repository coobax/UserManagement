function Rename-SpecialCharacters {
    <#
  .Synopsis
    Function to translate special characters
  .DESCRIPTION
     
  .EXAMPLE
    Rename-SpecialCharacters -string "Möbel", "Hüll", 'Übel', 'Älterä', 'Straße' 
    Moebel
    Huell
    Uebel
    Aelterae
    Straße
  .EXAMPLE
    Rename-SpecialCharacters -string "Möbel", "Hüll", 'Übel', 'Älterä', 'Straße' -Additional ß
    Moebel
    Huell
    Uebel
    Aelterae
    Strasse
  .INPUTS
     [string[]]
  .OUTPUTS
     [string[]]
  #>
    [CmdletBinding()]
    [OutputType()]
    Param
    (
        [Parameter(Mandatory = $true, Position = 0)]
        [string[]]$string,
        [Parameter(Mandatory = $false, Position = 1)]
        #[ValidateSet('ß')]
        [string[]]$Additional
    )

    Begin {
        $OutObj = @()
    }
    Process {
        #region Ä
        if ($string -cmatch 'ä')
        { $string = $string.Replace('ä', 'ae') }
        if ($string -cmatch 'Ä')
        { $string = $string.Replace('Ä', 'Ae') }
        #endregion

        #region Ö
        if ($string -cmatch 'ö')
        { $string = $string.Replace('ö', 'oe') }
        if ($string -cmatch 'Ö')
        { $string = $string.Replace('Ö', 'Oe') }
        #endregion

        #region Ü
        if ($string -cmatch 'ü')
        { $string = $string.Replace('ü', 'ue') }
        if ($string -cmatch 'Ü')
        { $string = $string.Replace('Ü', 'Ue') }
        #endregion

        #region ß
        if ($string -cmatch 'ß')
        { $string = $string.Replace('ß', 'ss') }
        #endregion

        #region Ć
        if ($string -cmatch 'ć')
        { $string = $string.Replace('ć', 'c') }
        if ($string -cmatch 'Ć')
        { $string = $string.Replace('Ć', 'C') }
        #endregion

        #region Č
        if ($string -cmatch 'č')
        { $string = $string.Replace('č', 'c') }
        if ($string -cmatch 'Č')
        { $string = $string.Replace('Č', 'C') }
        #endregion

        #region Ž
        if ($string -cmatch 'ž')
        { $string = $string.Replace('ž', 'z') }
        if ($string -cmatch 'Ž')
        { $string = $string.Replace('Ž', 'Z') }
        #endregion

        #region Š
        if ($string -cmatch 'š')
        { $string = $string.Replace('š', 's') }
        if ($string -cmatch 'Š')
        { $string = $string.Replace('Š', 'S') }
        #endregion

        #region Đ
        if ($string -cmatch 'đ')
        { $string = $string.Replace('đ', 'dj') }
        if ($string -cmatch 'Đ')
        { $string = $string.Replace('Đ', 'DJ') }
        #endregion

        #region Á
        if ($string -cmatch 'á')
        { $string = $string.Replace('á', 'a') }
        if ($string -cmatch 'Á')
        { $string = $string.Replace('Á', 'A') }
        #endregion

        #region Å
        if ($string -cmatch 'å')
        { $string = $string.Replace('å', 'a') }
        if ($string -cmatch 'Å')
        { $string = $string.Replace('Å', 'A') }
        #endregion
      
        #region Æ
        if ($string -cmatch 'æ')
        { $string = $string.Replace('æ', 'a') }
        if ($string -cmatch 'Æ')
        { $string = $string.Replace('Æ', 'A') }
        #endregion    
      
        #region Ø
        if ($string -cmatch 'ø')
        { $string = $string.Replace('ø', 'oe') }
        if ($string -cmatch 'Ø')
        { $string = $string.Replace('Ø', 'Oe') }
        #endregion

        $OutObj += $string
    }
    End {
        Write-Output $OutObj
    }
}
