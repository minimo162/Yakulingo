# TtsHelper.ps1 — 読み上げ。Windows に入っている音声で WAV を作り、メモリの上だけで返す。

function Read-YakuSpeechRequest($Body){
    # POST /api/tts の検査。
    if($Body -isnot [pscustomobject]){throw 'invalid_input'}
    $request=@{
        text=(Read-YakuField $Body text '' 4000).Trim()
        lang=(Read-YakuChoice $Body lang @('ja','en') '')
        rate=(Read-YakuChoice $Body rate @('slow','normal','fast') normal)
    }
    if(!$request.text){throw 'invalid_input'}
    $request
}
function Invoke-YakuSpeech($Request){
    # 読み上げの仕組みや、その言語の音声が無い PC では available を false にする（エラーにはしない）。
    $speaker=$null
    $sound=[IO.MemoryStream]::new()
    try{
        Add-Type -AssemblyName System.Speech
        $speaker=[Speech.Synthesis.SpeechSynthesizer]::new()
        $voice=@($speaker.GetInstalledVoices() | Where-Object {$_.Enabled -and $_.VoiceInfo.Culture.TwoLetterISOLanguageName -eq $Request.lang})[0]
        if(!$voice){return @{available=$false}}
        $speaker.SelectVoice($voice.VoiceInfo.Name)
        $speaker.Rate=@{slow=-3;normal=0;fast=3}[$Request.rate]
        $speaker.SetOutputToWaveStream($sound)
        $speaker.Speak($Request.text)
        # WAV の長さは、出力先を外したときに書き込まれる。
        $speaker.SetOutputToNull()
        if($sound.Length -le 44){return @{available=$false}}
        @{available=$true;audioBase64=[Convert]::ToBase64String($sound.ToArray())}
    }catch{@{available=$false}}
    finally{
        if($speaker){$speaker.Dispose()}
        $sound.Dispose()
    }
}
