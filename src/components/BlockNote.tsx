import { useCreateBlockNote } from "@blocknote/react";
import { BlockNoteView } from "@blocknote/mantine";
import "@blocknote/mantine/style.css";
import "@blocknote/core/fonts/inter.css";
import {useEffect} from "react";

export default function BlockNote({ initialData, onSave }: {
  initialData: string,
  onSave: (json: string) => void
}) {
  const editor = useCreateBlockNote({
    initialContent: initialData ? JSON.parse(initialData) : undefined,
  });

  useEffect(() => {
    const handleContentChange = () => {
      const currentTimer = (window as any).blockNoteTimer;
      if (currentTimer) clearTimeout(currentTimer);

      (window as any).blockNoteTimer = setTimeout(() => {
        const currentContent = JSON.stringify(editor.document);

        if (currentContent !== initialData) {
          console.log("1.5초 지남: 저장 요청 보냄");
          onSave(currentContent);
        }
      }, 1500);
    };

    // 에디터의 변화를 감시하는 리스너 등록
    editor.onChange(handleContentChange);

    return () => {
      if ((window as any).blockNoteTimer) clearTimeout((window as any).blockNoteTimer);
    };
  }, [editor, initialData, onSave]);

  return (
      <BlockNoteView
          editor={editor}
          // onChange={() => onSave(JSON.stringify(editor.document))}
          className="h-full w-full"
      />
  );
}