// `import ExcelJS from` works with every option of the compiler. types.spec.js compiles this with
// each of them, and runs what comes out
import ExcelJS, {Workbook} from '../../index';

const workbook: ExcelJS.Workbook = new ExcelJS.Workbook();
const worksheet: ExcelJS.Worksheet = workbook.addWorksheet('a');
export const cell: ExcelJS.Cell = worksheet.getCell('A1');
export const type: ExcelJS.ValueType = ExcelJS.ValueType.Null;
export const writer: Partial<ExcelJS.stream.xlsx.WorkbookWriterOptions> = {};
export const isSame: boolean = workbook instanceof Workbook;
