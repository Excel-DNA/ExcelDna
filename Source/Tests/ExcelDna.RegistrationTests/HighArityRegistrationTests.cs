using System;
using System.Linq;
using System.Reflection;
using System.Reflection.Emit;
using ExcelDna.Integration;
using NUnit.Framework;

namespace ExcelDna.Registration.Test
{
    [TestFixture]
    public class HighArityRegistrationTests
    {
        [TestCase(0, false)]
        [TestCase(16, false)]
        [TestCase(17, false)]
        [TestCase(255, false)]
        [TestCase(0, true)]
        [TestCase(16, true)]
        [TestCase(17, true)]
        [TestCase(255, true)]
        public void RegistersAndRewritesFunctionsAndCommands(int arity, bool command)
        {
            // Exercise real MethodInfo registration at the Func/Action boundary and
            // Excel's maximum arity, then rewrite the signature and execute it again.
            var assemblyName = new AssemblyName("HighArityTests" + Guid.NewGuid().ToString("N"));
#if NETFRAMEWORK
            var assembly = AppDomain.CurrentDomain.DefineDynamicAssembly(assemblyName, AssemblyBuilderAccess.Run);
#else
            var assembly = AssemblyBuilder.DefineDynamicAssembly(assemblyName, AssemblyBuilderAccess.Run);
#endif
            var type = assembly.DefineDynamicModule(assemblyName.Name).DefineType("Functions", TypeAttributes.Public);
            var resultField = type.DefineField("Result", typeof(int), FieldAttributes.Public | FieldAttributes.Static);
            var method = type.DefineMethod("Sum", MethodAttributes.Public | MethodAttributes.Static,
                command ? typeof(void) : typeof(int), Enumerable.Repeat(typeof(int), arity).ToArray());
            var il = method.GetILGenerator();
            il.Emit(OpCodes.Ldc_I4_0);
            for (int i = 0; i < arity; i++)
            {
                method.DefineParameter(i + 1, ParameterAttributes.None, "arg" + i);
                il.Emit(OpCodes.Ldarg, (short)i);
                il.Emit(OpCodes.Add);
            }
            if (command)
                il.Emit(OpCodes.Stsfld, resultField);
            il.Emit(OpCodes.Ret);
            var generatedType = type.CreateType();
            var registration = new ExcelFunctionRegistration(generatedType.GetMethod("Sum"));
            var result = registration.FunctionLambda.Compile().DynamicInvoke(Enumerable.Repeat((object)2, arity).ToArray());
            Assert.AreEqual(arity * 2, command ? generatedType.GetField("Result").GetValue(null) : result);

            var conversions = new ParameterConversionConfiguration()
                .AddParameterConversion((double value) => (int)value);
            if (!command)
                conversions.AddReturnConversion((int value) => value.ToString());
            var rewritten = ParameterConversionRegistration.ProcessParameterConversions(new[] { registration }, conversions).Single();
            result = rewritten.FunctionLambda.Compile().DynamicInvoke(Enumerable.Repeat((object)3.0, arity).ToArray());
            if (command)
                Assert.AreEqual(arity * 3, generatedType.GetField("Result").GetValue(null));
            else
                Assert.AreEqual((arity * 3).ToString(), result);
        }

        [Test]
        public void NormalRuntimeDoesNotShipNativeAotDelegateTable()
        {
            Assert.IsFalse(typeof(ExcelFunctionAttribute).Assembly.GetTypes()
                .Any(t => t.Name.StartsWith("ExtendedFunc", StringComparison.Ordinal)
                       || t.Name.StartsWith("ExtendedAction", StringComparison.Ordinal)));
        }
    }
}
