# Only local synthetic Steam responses. Override transport before invoking the reader.
$ErrorActionPreference='Stop'
. "$PSScriptRoot\PzMarket.ps1"
function Refuse($text){throw $text}
function Read-PzSteam($Kind,$WorkshopIds){
    if($Kind -cne 'Metadata' -or ($WorkshopIds -join ',') -cne '100,101,102,103'){throw 'Unexpected batch'}
    $rows=@(foreach($id in '100','101','102','103','104','100'){
        @{publishedfileid=$id;result=1;consumer_app_id=$(if($id -eq '101'){99}else{108600})
          banned=($id -eq '102');visibility=$(if($id -eq '103'){1}else{0});title='Shared library'
          description=('x'*510);file_size=100;time_updated=123;subscriptions=500
          preview_url='https://images.steamusercontent.com/ugc/123/0123456789abcdef0123456789abcdef01234567/?test=1'
          tags=@(@{tag='Build 42'},@{tag='Vehicles'})}
    })
    @{response=@{publishedfiledetails=$rows}}|ConvertTo-Json -Depth 6
}
$items=@(Get-PzMetadata -WorkshopIds @('100','101','102','103'))
if($items.Count -ne 1 -or $items[0].workshopId -cne '100' -or $items[0].description.Length -ne 360 -or
    $items[0].artwork -notlike 'https://images.steamusercontent.com/ugc/*/' -or
    $items[0].tags -notcontains 'Vehicles' -or $items[0].subscriptions -ne '500'){throw 'Workshop metadata mismatch'}
'PASS metadata batch, visibility, application, duplicate, membership, bounded summary, tags, artwork'
