# Käyttäjien massaluonti CSV-tiedostosta

AD-käyttäjiä on helppo lisätä Excel-tiedostojen perusteella. Henkilötietoja sisältävään Excel-tiedostoon lisätään PowerShell:n vaatimat otsikot. Etunimi on GivenName ja  sukunimi on Surname skripteissä, First name ja Last Name graafisessa käyttöliittymässä. Taulukon sarakkeiden järjestyksellä ei ole väliä. Excel-taulukko tallennetaan CSV-muodossa. Suomalaisessa CSV-tiedostossa erotimerkkinä sarakkeiden välissä on puolipiste `;`.

>[!TIP]
> `Name`- ja `UserPrincipalName`-sarakkeiden arvot voi (ja kannattaakin, turhien virheiden välttämiseksi) generoida Excelin funktiolla.
>
> Esimerkkitaulussa `C2`-soluun on syötetty kaava `=A2 & " " & B2` ja kopioitu solu koko sarakkeen mitalle. `E2`-solussa taas olisi kaava `=D2 & "@net2.intra"`
>
> Myös `SamAccountName` voidaan luoda funktiolla tietyin varauksin. Esimerkiksi seuraava funktio muuttaisi nimen pienaakkosiksi ja poistaisi tarkkeet å-, ä- ja ö-merkeistä. Toki tosielämässä isosta joukosta nimiä löytyy usein muitakin tarkemerkkejä! Myöskään maksimipituuden yli meneviä nimiä funktio ei lyhennä. Näiden osalta voi käyttää esim. Excelin suodatustoimintoa virheellisten käyttäjätunnusten korostamiseen, jotta ne voi korjata käsin.
>
> `=SUBSTITUTE(SUBSTITUTE(SUBSTITUTE(LOWER(A2 & "." & B2);"ö";"o");"ä";"a");"å";"a")`

<img alt="image" src="https://github.com/user-attachments/assets/6fe6e7da-12ac-439f-95a5-a073275d16fd" />


```powershell
# Skripti, jolla luodaan käyttäjätilit CSV-tiedostosta

# Powershell vaatii salasanan salakirjoitetussa muodossa
$Password = ConvertTo-SecureString "Q2werty7" -AsPlainText -Force

# Luetaan CSV-tiedoston sisältö muuttujaan
$UserData = Import-Csv -Path "C:\Users\Administrator\Documents\NewUsers.csv" `
-Delimiter ";" -Encoding Default

# Näytetään käyttäjätiedot taulukkona
$UserData | Out-GridView

# Tehdään käyttäjän lisääminen ja aktivoidaan käyttäjätili
$UserData | New-ADUser -AccountPassword $Password -Enabled 1
```
# Käyttäjien lisääminen ryhmään CSV-tiedostosta
Käyttäjän lisääminen olemassa olevaan käyttäjäryhmään on helppo toteuttaa käyttäjän ns. Pre Windows 2000 -käyttäjätunnuksen (NetBIOS-tunnuksen) perusteella. Tunnukset tallennetaan yhden sarakkeen Excel-taulukkoon. Sarakkeen otsikoksi annetaan vastaava Powershell-termi `SamAccountName` (SAM = Security Account Manager). Taulukko tallennetaan CSV-muodossa.

<img alt="image" src="https://github.com/user-attachments/assets/19ff180d-bbee-4ec7-9a99-59ab5645b99f" />


```powershell
# Luodaan uusi ryhmä projektille

# Kysytään luotavan ryhmän nimi
$RyhmänNimi = Read-Host -Prompt "Mikä on ryhmän nimi?"
Write-Host "Ryhmän nimeksi tulee $RyhmänNimi"

# Kysytään CSV-tiedoston nimi ja polku, josta jäsenet löytyvät
$JäsenTiedosto = Read-Host "Anna tiedoston nimi ja polku, josta jäsenet löytyvät"
Write-Host "Luetaan jäsenten nimet tiedostostosta $JäsenTiedosto"

# Muodostetaan lista CSV-tiedoston perusteella
$JäsenLista = Import-Csv -Path $JäsenTiedosto -Delimiter ";" -Encoding Default

# Luodaan uusi ryhmä
New-ADGroup -Name $RyhmänNimi -DisplayName $RyhmänNimi -GroupScope Global
Write-Host "Luotiin ryhmä nimeltä $RyhmänNimi"

# Luetaan listaa silmukassa ja lisätään jäsen kerraallaan ryhmään
foreach($Jäsen in $JäsenLista)
{
    $Tunnus = $Jäsen.SamAccountName
    Add-ADGroupMember -Identity $RyhmänNimi -Members $Tunnus
    Write-Host "Lisättiin $Tunnus ryhmään $RyhmänNimi"
}

```

# Käyttäjien poistaminen CSV-tiedoston perusteella

Käyttäjiä voi massapoistaa Excel-tiedoston avulla. Siihen luodaan sarake `SamAccountName`, joka pitää sisällään käyttäjien NetBIOS-nimet eli pre Windows 2000 -käyttäjätunnukset. Taulukko tallennetaan CSV-muotoon.

<img alt="image" src="https://github.com/user-attachments/assets/1c965871-a695-4478-8598-3e4d8975df34" />


```powershell
# Poistetaan AD:n käyttäjätilejä CSV-tiedoston perusteella

$Polku = Read-Host "Tiedosto, josta poistettavat henkilöt löytyvät on"

$Henkilölista = Import-Csv -Encoding Default -Path $Polku

foreach($Henkilö in $Henkilölista)
{
    $Identity = $Henkilö.SamAccountName
    Remove-ADUser -Identity $Identity -Confirm:0
    Write-Warning "Poistettiin käyttäjä $Identity"
}

```

# Ryhmien ja niiden jäsenten dokumentointi
Ryhmien ja niiden jäsenten dokumentointi vaatii kaksi sisäkkäistä `forEach`-silmukkaa. Ulommassa silmukassa haetaan ryhmät AD:sta ja sisemmässä luetaan kunkin ryhmän jäsenen tiedot. Ryhmän ja jäsenen nimitiedot tallennetaan uuteen objektiin. Objekti lisätään vektoriin. Lopuksi vektori putkitetaan CSV-tiedoston luontikomennolle.


```powershell
# Skripti AD:n ryhmien ja niiden jäsenten dokumentointiin
# =======================================================

# Kysytään käyttäjältä, mihin tiedot tallennetaan
$CsvTiedosto = Read-Host "Anna tiedoston nimi ja polku"

# Tallennetaan ryhmät muuttujaan
$Ryhmät = Get-ADGroup -Filter *

# Luodaan tyhjä vektorimuuttuja, johon tulokset sijoitetaan
$Tulokset = @()

# Otetaan ryhmät yksitellen käsittelyyn silmukassa
forEach($Ryhmä in $Ryhmät)
{
    # Tallennetaan ryhmän jäsenet muuttujaan
    $Jäsenet = Get-ADGroupMember -Identity $Ryhmä.SamAccountName
    Write-Host "Haetaan jäsentiedot ryhmästä $Ryhmä"

    # Luodaan silmukka, jossa käsitellään jäsenet yksitellen
    forEach($Jäsen in $Jäsenet)
    {
        # Luodaan uusi PowerShell objekti tiedon tallentamiseksi
        $Tulos = New-Object -TypeName PSObject

        # Lisätään objektiin ominaisuuksina ryhmän ja jäsenen nimitiedot
        $Tulos | Add-Member -MemberType NoteProperty -Name Ryhmä -Value $Ryhmä.SamAccountName
        $Tulos | Add-Member -MemberType NoteProperty -Name Nimi -Value $Jäsen.name
        $Tulos | Add-Member -MemberType NoteProperty -Name Tunnus -Value $Jäsen.SamAccountName

        # Lisätään objekti vektoriin
        $Tulokset = $Tulokset + $Tulos 
    }
}

# Putkitetaan vektori CSV-tiedostoon ja ilmoitetaan, kun kaikki on valmista
$Tulokset | Export-Csv -Path $CsvTiedosto -Delimiter ";" -Encoding Unicode
Write-Host "Ryhmät ja niiden jäsenet tallennettu tiedostoon $CsvTiedosto"

```

Silloin, kun PowerShell versio on suurempi kuin 5, edellisen skriptin voi tehdä käyttämällä luokkia (class) ja olioita (object). Luokka on malli, jonka mukaan muodostetaan uusia objekteja. Objektilla on ominaisuuksia, joiden tietotyyppi määritellään luokassa. Esimerkin olioiden ominaisuudet ovat tekstiä eli ns. merkkijonoja (string).

```powershell
# Skripti AD:n ryhmien ja niiden jäsenten dokumentointiin parannettu versio
# =========================================================================

# Määritellään luokka ryhmiä ja niiden jäseniä varten
# ---------------------------------------------------

class GroupAndUserData
{
    [String]$GroupName
    [String]$UserName 
    [String]$UserSamAccountName 
}


# Kysytään käyttäjältä, mihin tiedot tallennetaan
$CsvTiedosto = "C:\Users\Administrator\Documents\ADGroupsAndMembers2.csv"

# Tallennetaan ryhmät muuttujaan
$Ryhmät = Get-ADGroup -Filter *

# Luodaan vektorimuuttuja, johon tulokset sijoitetaan
$Oliovektori = @()

# Otetaan ryhmät yksitellen käsittelyyn silmukassa
forEach($Ryhmä in $Ryhmät)
{
    # Tallennetaan ryhmän jäsenet muuttujaan
    $Jäsenet = Get-ADGroupMember -Identity $Ryhmä.SamAccountName
    
    # Luodaan silmukka, jossa käsitellään jäsenet yksitellen
    forEach($Jäsen in $Jäsenet)
    {
        # Luodaan luokasta GroupAndUserData uusi olio
        $Olio = [GroupAndUserData]::new()

        # Annetaan olion ominaisuuksille arvot
        $olio.GroupName = $Ryhmä.SamAccountName
        $olio.UserName = $Jäsen.name
        $olio.UserSamAccountName = $Jäsen.SamAccountName

        # Lisätään olio vektoriin
        $Oliovektori = $Oliovektori + $Olio 
    }
}

# Tallenetaan oliovektori CSV-tiedostoksi
$Oliovektori | Export-Csv -Path $CsvTiedosto -Delimiter ";" -Encoding Unicode

```