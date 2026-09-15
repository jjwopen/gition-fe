import React, {useState, useEffect} from 'react';
import {useNavigate} from "react-router-dom";
import VerEx from 'verbal-expressions';


const Login: React.FC = () => {
  const navigate = useNavigate();
  const [email, setEmail] = useState<string>('');
  const [code, setCode] = useState<string>('');
  const [isCodeSent, setIsCodeSent] = useState<boolean>(false);
  const [tempCode, setTempCode] = useState<string>(''); // temp
  const isLogin = false; // temp

  useEffect(() => {
    if (isLogin) {
      navigate('/dashboard')
    }
  }, [navigate, isLogin])

  const handleSendCode = () => {
    if (!email) return alert("Write the address.");
    const emailRegex = VerEx()
        .startOfLine()
        .anythingBut(' ')
        .then('@')
        .maybe('gm.')
        .then('gist.ac.kr')
        .endOfLine()
    if (!emailRegex.test(email)) return alert("Write the correct address.")

    console.log(`${email}로 코드를 보냈습니다.`);
    /* temp */
    let temp = '';
    for (let i=0; i<=5; i++) {
      temp += String(Math.floor(Math.random() * 10));
    }
    console.log(temp);
    setTempCode(temp);
    /* temp */
    setIsCodeSent(true); // 입력창 전환
  };

  const handleVerifyCode = () => {
    console.log(`인증 시도: ${code}`);
    /* temp */
    if (code === tempCode) {
      console.log("success");
      navigate('/dashboard')
    } else {
      alert("The verification code is incorrect.");
      setCode("");
    }
    /* temp */
    // 인증 성공 시 Dashboard로 이동하는 로직이 들어갑니다.
  };

  return (
      <div id="topContainer" className="flex min-h-dvh w-full items-center justify-center bg-notion text-white">
        <div id="containerLeft" className="flex w-2/3 h-full p-5 gap-3">
          <img src="/src/assets/gition-logo.svg" alt="logo" className="w-1/3 h-auto" />
          <img src="/src/assets/gition-text.png" alt="text" className="w-2/3 h-auto" />
        </div>
        <div id="containerRight"
             className="flex flex-col items-center justify-center gap-3 mx-6 w-1/3 h-full text-2xl border-l-2">

          {!isCodeSent ? (
              <>
                <h1 className="text-3xl mb-4">Login or Register</h1>
                <input
                    type="email"
                    value={email}
                    onChange={(e) => setEmail(e.target.value)}
                    placeholder="Email Address"
                    className="text-center border-2 border-gray-500 rounded-xl w-80 p-2 bg-transparent focus:border-blue-500 outline-none"
                />
                <button onClick={handleSendCode}
                        className="border-2 border-blue-500 rounded-2xl w-80 py-2 hover:bg-blue-500 transition-colors">
                  Send Verification Code
                </button>
              </>
          ) : (
              <>
                <h1 className="text-3xl mb-4">Verify Code</h1>
                <p className="text-sm text-gray-400 mb-2">Write the verification code sent to {email}.</p>
                <input
                    type="text"
                    value={code}
                    onChange={(e) => setCode(e.target.value)}
                    placeholder="6-digit Code"
                    maxLength={6}
                    className="text-center border-2 border-green-500 rounded-xl w-80 p-2 bg-transparent focus:border-green-400 outline-none"
                />
                <button onClick={handleVerifyCode}
                        className="border-2 border-green-500 rounded-2xl w-80 py-2 hover:bg-green-500 transition-colors">
                  Verify and Login
                </button>
                {tempCode}
                <button
                    onClick={() => setIsCodeSent(false)}
                    className="text-sm text-gray-400 underline mt-2 hover:text-white"
                >
                  Edit Email Address
                </button>
              </>
          )}
        </div>
      </div>
  );
};

export default Login;