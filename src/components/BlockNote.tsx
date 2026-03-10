import { useCreateBlockNote } from "@blocknote/react";
import { BlockNoteView } from "@blocknote/mantine";
import "@blocknote/mantine/style.css";
import "@blocknote/core/fonts/inter.css";
import {ko} from "@blocknote/core/locales";
import "../App.css";

export default function BlockNote() {
  const editor = useCreateBlockNote({
    dictionary: ko,
  });

  return <BlockNoteView editor={editor} className="w-full h-full" />;
}