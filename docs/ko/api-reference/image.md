이미지
======

워크시트에 래스터 및 벡터 이미지를 삽입하고, 배치된 이미지를 조회하거나
삭제합니다.


지원 형식
---------

SheetKit은 11가지 이미지 형식을 지원합니다. 형식 문자열은 대소문자를 구분하지
않으므로 `"PNG"`, `"Svg"`, `"TIFF"`를 모두 사용할 수 있습니다.

| 형식 | 확장자        | MIME 타입       |
| ---- | ------------- | --------------- |
| PNG  | `png`         | `image/png`     |
| JPEG | `jpeg`, `jpg` | `image/jpeg`    |
| GIF  | `gif`         | `image/gif`     |
| BMP  | `bmp`         | `image/bmp`     |
| ICO  | `ico`         | `image/x-icon`  |
| TIFF | `tiff`, `tif` | `image/tiff`    |
| SVG  | `svg`         | `image/svg+xml` |
| EMF  | `emf`         | `image/x-emf`   |
| EMZ  | `emz`         | `image/x-emz`   |
| WMF  | `wmf`         | `image/x-wmf`   |
| WMZ  | `wmz`         | `image/x-wmz`   |


이미지 작업
-----------

### `add_image(sheet, config)` / `addImage(sheet, config)`

`from_cell`(TypeScript에서는 `fromCell`)을 왼쪽 위 모서리로 삼아 워크시트에
이미지를 추가합니다.

`add_image`와 `addImage`의 매개변수는 다음과 같습니다.

| 매개변수 (Rust / TS) | Rust 타입      | TS 타입         | 설명                                    |
| -------------------- | -------------- | --------------- | --------------------------------------- |
| `sheet`              | `&str`         | `string`        | 대상 워크시트 이름                      |
| `config`             | `&ImageConfig` | `JsImageConfig` | 이미지 바이트, 형식, 배치 셀, 크기 설정 |

Rust에서 `"B2"` 셀에 PNG 이미지를 추가하는 예제입니다.

~~~~ rust
use sheetkit::image::{ImageConfig, ImageFormat};
use sheetkit::Workbook;

let mut wb = Workbook::new();
let image_data = std::fs::read("logo.png")?;
let config = ImageConfig {
    data: image_data,
    format: ImageFormat::Png,
    from_cell: "B2".to_string(),
    width_px: 200,
    height_px: 100,
};
wb.add_image("Sheet1", &config)?;
~~~~

TypeScript에서 `"B2"` 셀에 같은 PNG 이미지를 추가하는 예제입니다.

~~~~ typescript
import { readFileSync } from "node:fs";
import { Workbook } from "@sheetkit/node";

const wb = new Workbook();
const imageData = readFileSync("logo.png");
wb.addImage("Sheet1", {
    data: imageData,
    format: "png",
    fromCell: "B2",
    widthPx: 200,
    heightPx: 100,
});
~~~~

`sheet`가 없으면 `SheetNotFound`를, `from_cell`이 잘못되었으면
`InvalidCellReference`를 반환합니다. 이미지 데이터가 비어 있거나 너비·높이가
`0`이면 오류를 반환하며, TypeScript(또는 Rust의
`ImageFormat::from_extension`)에 지원하지 않는 형식 문자열을 전달하면
`UnsupportedImageFormat` 오류를 반환합니다.

### `delete_picture(sheet, cell)` / `deletePicture(sheet, cell)`

`cell`에 배치된 이미지를 삭제합니다. 단일 셀 배치와 두 셀 배치를 모두 확인해
드로잉 배치와 관계 항목을 제거하고, 다른 드로잉이 같은 이미지를 참조하지 않으면
이미지 데이터와 콘텐츠 타입 재정의도 함께 삭제합니다. 외부 파일에 연결된 그림은
파일에 이미지 데이터가 없어 `get_pictures`에는 나오지 않지만 삭제할 수
있습니다. 그룹에 속한 그림은 그룹의 일부로 취급하므로 조회되지도 삭제되지도
않습니다.

`delete_picture`와 `deletePicture`의 매개변수는 다음과 같습니다.

| 매개변수 (Rust / TS) | Rust 타입 | TS 타입  | 설명                           |
| -------------------- | --------- | -------- | ------------------------------ |
| `sheet`              | `&str`    | `string` | 대상 워크시트 이름             |
| `cell`               | `&str`    | `string` | 이미지가 배치된 셀(예: `"B2"`) |

Rust에서 `"B2"`에 배치된 이미지를 삭제하는 예제입니다.

~~~~ rust
wb.delete_picture("Sheet1", "B2")?;
~~~~

TypeScript에서 같은 이미지를 삭제하는 예제입니다.

~~~~ typescript
wb.deletePicture("Sheet1", "B2");
~~~~

`sheet`가 없으면 `SheetNotFound`를, `cell`에 이미지가 없으면
`PictureNotFound`를 반환합니다.

### `get_pictures(sheet, cell)` / `getPictures(sheet, cell)`

`cell`에 배치된 모든 이미지를 가져옵니다. Rust에서는 `Vec<PictureInfo>`를,
TypeScript에서는 `JsPictureInfo[]`를 반환합니다.

반환되는 각 이미지 객체는 참조하는 이미지 파트의 바이트를 복사합니다. 신뢰할 수
없는(`untrusted`) 워크북에서는 같은 이미지 파트의 두 번째 복사본부터 호출당 256
MiB 출력 제한에 포함됩니다. `cell`의 이미지를 모두 복사할 때 이 한도를 초과하면
바이트를 복사하기 전에 `resource_limit_exceeded`(작업 `data_traverse`, 범주
`output`, 항목 `output_bytes`) 오류로 실패합니다.

`get_pictures`와 `getPictures`의 매개변수는 다음과 같습니다.

| 매개변수 (Rust / TS) | Rust 타입 | TS 타입  | 설명                       |
| -------------------- | --------- | -------- | -------------------------- |
| `sheet`              | `&str`    | `string` | 대상 워크시트 이름         |
| `cell`               | `&str`    | `string` | 조회할 배치 셀(예: `"B2"`) |

Rust에서 `"B2"`에 배치된 이미지를 조회하는 예제입니다.

~~~~ rust
let pictures = wb.get_pictures("Sheet1", "B2")?;
for pic in &pictures {
    println!(
        "Format: {}, Cell: {}, Size: {}x{}",
        pic.format.extension(),
        pic.cell,
        pic.width_px,
        pic.height_px
    );
    // pic.data에는 원본 이미지 바이트가 들어 있습니다.
}
~~~~

TypeScript에서 `"B2"`에 배치된 이미지를 조회하는 예제입니다.

~~~~ typescript
const pictures = wb.getPictures("Sheet1", "B2");
for (const pic of pictures) {
    console.log(`Format: ${pic.format}, Cell: ${pic.cell}, Size: ${pic.widthPx}x${pic.heightPx}`);
    // pic.data는 원본 이미지 바이트를 담은 Buffer입니다.
}
~~~~

`sheet`가 없으면 `SheetNotFound`를, `cell`이 잘못되었으면
`InvalidCellReference`를 반환합니다.

### `get_picture_cells(sheet)` / `getPictureCells(sheet)`

`sheet`에서 이미지가 배치된 모든 셀 참조 목록을 조회합니다. Rust에서는
`Vec<String>`을, TypeScript에서는 `string[]`을 반환합니다(예:
`["A1", "B2", "D5"]`).

`get_picture_cells`와 `getPictureCells`의 매개변수는 다음과 같습니다.

| 매개변수 (Rust / TS) | Rust 타입 | TS 타입  | 설명               |
| -------------------- | --------- | -------- | ------------------ |
| `sheet`              | `&str`    | `string` | 대상 워크시트 이름 |

Rust에서 `Sheet1`의 이미지 배치 셀을 조회하는 예제입니다.

~~~~ rust
let cells = wb.get_picture_cells("Sheet1")?;
for cell in &cells {
    println!("Picture at: {}", cell);
}
~~~~

TypeScript에서 `Sheet1`의 이미지 배치 셀을 조회하는 예제입니다.

~~~~ typescript
const cells = wb.getPictureCells("Sheet1");
for (const cell of cells) {
    console.log(`Picture at: ${cell}`);
}
~~~~

`sheet`가 없으면 `SheetNotFound`를 반환합니다.


설정 및 반환 타입
-----------------

### `ImageConfig`

`ImageConfig` 구조체(TypeScript에서는 `JsImageConfig`)는 워크시트에 삽입할
이미지의 설정을 정의합니다.

| 필드 (Rust / TS)         | Rust 타입     | TS 타입  | 설명                                      |
| ------------------------ | ------------- | -------- | ----------------------------------------- |
| `data`                   | `Vec<u8>`     | `Buffer` | 원본 이미지 바이트                        |
| `format`                 | `ImageFormat` | `string` | 이미지 형식([지원 형식](#지원-형식) 참고) |
| `from_cell` / `fromCell` | `String`      | `string` | 왼쪽 위 배치 셀(예: `"B2"`)               |
| `width_px` / `widthPx`   | `u32`         | `number` | 이미지 너비(픽셀 단위, `0`보다 커야 함)   |
| `height_px` / `heightPx` | `u32`         | `number` | 이미지 높이(픽셀 단위, `0`보다 커야 함)   |

### `PictureInfo`

`PictureInfo` 구조체(TypeScript에서는 `JsPictureInfo`)는 `get_pictures`나
`getPictures`가 반환하는 이미지 정보를 담습니다.

| 필드 (Rust / TS)         | Rust 타입     | TS 타입  | 설명                                                   |
| ------------------------ | ------------- | -------- | ------------------------------------------------------ |
| `data`                   | `Vec<u8>`     | `Buffer` | 원본 이미지 바이트                                     |
| `format`                 | `ImageFormat` | `string` | 이미지 형식(Rust 열거형 또는 TypeScript 확장자 문자열) |
| `cell`                   | `String`      | `string` | 배치 셀 참조(예: `"B2"`)                               |
| `width_px` / `widthPx`   | `u32`         | `number` | 이미지 너비(픽셀 단위)                                 |
| `height_px` / `heightPx` | `u32`         | `number` | 이미지 높이(픽셀 단위)                                 |
