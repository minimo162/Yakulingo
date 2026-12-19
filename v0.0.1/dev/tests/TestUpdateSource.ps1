$productionRequest=(Get-Command New-YakuUpdateRequest -CommandType Function).ScriptBlock
function Get-YakuUpdateBaseUri {
    [uri]("http://127.0.0.1:"+$env:YAKU_TEST_PORT+'/')
}
function New-YakuUpdateRequest([uri]$Address){
    if($Address.GetLeftPart([UriPartial]::Authority) -cne (Get-YakuUpdateBaseUri).GetLeftPart([UriPartial]::Authority)){
        return & $productionRequest $Address
    }
    if(!$Address.Port){throw [Net.WebException]::new('no test server')}
    $request=[Net.HttpWebRequest]::Create($Address)
    $request.Proxy=$null
    $request.AllowAutoRedirect=$false
    $request.Timeout=5000
    $request
}
