import type {TTArrayInterface} from "../pages/Dashboard.tsx";

interface DropDownProps {
  onSelect: (id: number) => void;
  onClose: () => void;
  options: TTArrayInterface[];
  isOpen: boolean;
  leftOrRight: boolean;
}

function DropDown({ onSelect, onClose, options, isOpen, leftOrRight }: DropDownProps) {

  return (
      <>
        {isOpen && (
            <div className={`absolute ${leftOrRight ? "right-0" : "left-0"} z-10 mt-2 w-48 origin-top-right rounded-md bg-white shadow-lg ring-1 ring-black ring-opacity-5 focus:outline-none`}>
              <ul className="py-1 list-none p-0 m-0">
                {options.map(({id, label}) => {
                  return (
                      <li key={id} role="none" >
                        <button
                            onClick={() => {onSelect(id as number); onClose(); }}
                            className="block w-full px-4 py-2 text-left text-sm text-gray-700 hover:bg-gray-100 hover:text-gray-900 active:bg-gray-200"
                            role="menuitem"
                        >
                          {label}
                        </button>
                      </li>
                  )
                })}
              </ul>
            </div>
        )}
      </>
  )
}

export default DropDown;