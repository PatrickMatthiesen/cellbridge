import { createAuthoringController } from './slides/authoring.js';
import { createCellEditor } from './slides/cells.js';
import { createTextChanges } from './slides/changes.js';
import { createChartEditor } from './slides/charts.js';
import { createObjectClipboard } from './slides/clipboard.js';
import { bindCommands } from './slides/commands.js';
import { createControls } from './slides/controls.js';
import { createDialogs } from './slides/dialogs.js';
import { createFinder } from './slides/find.js';
import { createGestures } from './slides/gestures.js';
import { bindInsertion } from './slides/insert.js';
import { bindKeyboard } from './slides/keyboard.js';
import { bindSlidesMenubar } from './slides/menubar.js';
import { createNavigation } from './slides/navigation.js';
import { createSpeakerNotes } from './slides/notes.js';
import { createObjectCommands } from './slides/object-commands.js';
import { createObjectEditor } from './slides/objects.js';
import { createShapePaint } from './slides/paint.js';
import { createPictures } from './slides/pictures.js';
import { createSlideShow } from './slides/presentation.js';
import { recoveryReport } from './slides/recovery.js';
import { createRenderer } from './slides/render.js';
import { createRevisionInstaller } from './slides/revision.js';
import { createSaveController } from './slides/save.js';
import { startSession } from './slides/session.js';
import { createSlideCommands } from './slides/slide-commands.js';
import { createTableRenderer } from './slides/table-render.js';
import { createTableResize } from './slides/table-resize.js';
import { createTables } from './slides/tables.js';
import { createTextEditor } from './slides/text.js';
import { bindThemes } from './slides/themes.js';
import { createThumbnailRail } from './slides/thumbnails.js';
import { createUndo } from './slides/undo.js';

// Controllers register handlers here. These callbacks run after their targets are wired.
const runEdit = (command, replay, dragged) => authoringController.runEdit(command, replay, dragged);
const moveHistory = redo => undo.moveHistory(redo);
const selectSlide = (number, reveal, options) => navigation.selectSlide(number, reveal, options);
const selectObject = shape => objectEditor.selectObject(shape);
const notifyChange = () => controls.notifyChange();
const updateControls = () => controls.updateControls();
const updateAuthoringControls = () => controls.updateAuthoringControls();

startSession((automatic, attempt) => saveController.save(automatic, attempt), recoveryReport);

const finder = createFinder({ selectSlide });
const speakerNotes = createSpeakerNotes({ moveHistory, notifyChange });
const textEditor = createTextEditor({ moveHistory, notifyChange, runEdit, selectObject });
const gestures = createGestures({ runEdit, selectObject, textEditor });
const pictures = createPictures({ runEdit, selectObject, selectSlide, updateControls });
const objectEditor = createObjectEditor({ gestures, pictures, runEdit, textEditor, updateAuthoringControls });

const chartEditor = createChartEditor({ runEdit });
const tableResize = createTableResize({ runEdit, selectObject });
const tables = createTables({ runEdit, tableResize });
const cellEditor = createCellEditor({ runEdit, selectObject, tables });
const tableRenderer = createTableRenderer({ cellEditor, objectEditor, tables });
const dialogs = createDialogs({ runEdit });
const shapePaint = createShapePaint({ runEdit });

const renderer = createRenderer({ chartEditor, objectEditor, tableRenderer, tableResize, textEditor });
const thumbnailRail = createThumbnailRail({ renderer, runEdit, selectSlide });
const controls = createControls({ chartEditor, dialogs, finder, pictures, shapePaint, speakerNotes, tables });
const navigation = createNavigation({
    cellEditor, finder, gestures, renderer, selectObject, shapePaint, speakerNotes, textEditor, thumbnailRail,
    updateAuthoringControls,
});

const undo = createUndo({ notifyChange, runEdit, selectObject, selectSlide, textEditor });
const authoringController = createAuthoringController({ gestures, updateControls });
const revisions = createRevisionInstaller({
    finder, objectEditor, renderer, selectSlide, tables, textEditor, thumbnailRail, updateControls,
});
const textChanges = createTextChanges({ finder, objectEditor, renderer, textEditor });
const saveController = createSaveController({
    cellEditor, pictures, revisions, selectSlide, speakerNotes, textChanges, thumbnailRail, updateControls,
});

const slideShow = createSlideShow({ finder, selectSlide, thumbnailRail, updateControls, renderer });
const objectClipboard = createObjectClipboard({ pictures, runEdit });
const insertion = bindInsertion({ dialogs, runEdit });
bindThemes(runEdit);
const objectCommands = createObjectCommands({
    cellEditor, dialogs, gestures, objectClipboard, pictures, runEdit, selectObject, shapePaint, tables, textEditor,
    thumbnailRail,
});
const slideMenu = createSlideCommands({ objectCommands, runEdit, selectSlide, slideShow, thumbnailRail });
bindCommands({
    dialogs, gestures, objectClipboard, objectCommands, pictures, runEdit, selectSlide, shapePaint, slideMenu,
    thumbnailRail,
});
bindSlidesMenubar({
    dialogs, gestures, insertion, objectClipboard, objectCommands, pictures, runEdit, shapePaint, slideMenu, textEditor, thumbnailRail,
});
bindKeyboard({
    cellEditor, dialogs, finder, gestures, moveHistory, objectClipboard, objectCommands, objectEditor, pictures,
    selectSlide, slideMenu, slideShow, tables, textEditor, thumbnailRail,
});

void saveController.load();
